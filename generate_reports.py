"""Read-only LosPollos report generator, QA release (not for partner distribution).
Requires existing mongo_connection.py, report_inventory.py, report_rules.py,
report_source_preview.py (numeric helpers only), Domains.csv, xlsxwriter, pycountry.
"""
import argparse
import csv
import json
import re
import shutil
import tempfile
import time
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP
from html import escape
from pathlib import Path
from datetime import date

from report_inventory import COLLECTION, month_index
from report_rules import evaluate_source, EXCLUSIONS, rules_snapshot
from report_source_preview import COUNT_FIELDS, MONEY_FIELDS, PROJECTION, number, ratio, MAX_DOCUMENTS, MAX_TIME_MS

ROOT = Path(__file__).resolve().parent
ACCOUNT_NAMES = {'FJF': 'LosPollos API', 'LIA': 'LosPollos 35+', 'JZL': 'Social Media'}
INTERNAL = ['GEO', 'offer', 'Country / Active Source', 'API Calls', 'API Accepted', 'AR(API)', 'Unique Views', 'SOI', 'CR(Reg)', 'DOI', 'CR(DOI)', 'Unique Buyers', 'CR(UB)', 'Gross Unique Sales', 'Gross Tail Sales', 'Gross Total Sales', 'Net Total Sales', 'Ad Revenues', 'CPL (S) Commission', 'Total Commission', 'Total Commission Per Buyer', 'EPC(acc)', 'EPC(calls)', 'MARKETING ROI']
EXTERNAL = ['GEO', 'offer', 'Country / Active Source', 'API Calls', 'API Accepted', 'AR(API)', 'EPC(acc)', 'EPC(calls)', 'MARKETING ROI']
PERCENT = {'AR(API)', 'CR(Reg)', 'CR(DOI)', 'CR(UB)', 'MARKETING ROI'}
MONEY = set(MONEY_FIELDS) | {'CPL (S) Commission', 'Total Commission Per Buyer', 'EPC(acc)', 'EPC(calls)'}
COLOURS = {'GREEN': ('#DCFCE7','#166534'), 'ORANGE': ('#FFEDD5','#9A3412'), 'RED': ('#FEE2E2','#991B1B')}


def load_domains(path):
    result = {}
    with path.open(encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames or not {'Code','Domain'}.issubset(reader.fieldnames):
            raise ValueError('Domains.csv requires Code and Domain columns')
        for r in reader:
            code, domain = r['Code'].strip(), r['Domain'].strip()
            if not re.fullmatch(r'[A-Z0-9]+', code) or not re.fullmatch(r'[A-Za-z0-9.-]+\.[A-Za-z]{2,}', domain):
                raise ValueError(f'Invalid domain mapping: {code!r}, {domain!r}')
            if code in result or domain.lower() in {v.lower() for v in result.values()}:
                raise ValueError(f'Duplicate domain mapping: {code!r}')
            result[code] = domain
    if not result:
        raise ValueError('Empty domain mapping')
    return result


def calculate(doc, account, year, month):
    # Same numeric formulas as the validated preview, without its provisional filters.
    if doc.get('indirectAccountId') != account or doc.get('dayIndex') != month_index(year, month):
        raise ValueError('Unexpected account/date')
    if 'dayString' in doc and doc['dayString'] != f'{year:04d}{month:02d}':
        raise ValueError('Unexpected dayString')
    for field in ('country','siteId','trackingSourcePath'):
        v = doc.get(field)
        if not isinstance(v,str) or not v.strip() or v != v.strip():
            raise ValueError(f'Invalid dimension: {field}')
    for field in ('country','siteId'):
        if not re.fullmatch(r'[A-Z0-9]+', doc[field]):
            raise ValueError(f'Unexpected code in {field}')
    r = {'Account':account, 'GEO code':doc['country'], 'Site ID':doc['siteId'], 'Country / Active Source':doc['trackingSourcePath']}
    r.update({k:number(doc,f,count=True) for k,f in COUNT_FIELDS.items()})
    r.update({k:number(doc,f)/1000 for k,f in MONEY_FIELDS.items()})
    r['API Calls'] = r['API Accepted'] + r['API Rejected']
    for name,a,b in [('AR(API)','API Accepted','API Calls'),('CR(Reg)','SOI','Unique Views'),('CR(DOI)','DOI','SOI'),('CR(UB)','Unique Buyers','SOI'),('Total Commission Per Buyer','Total Commission','Unique Buyers'),('EPC(acc)','Total Commission','API Accepted'),('EPC(calls)','Total Commission','API Calls')]:
        r[name] = ratio(r[a],r[b])
    r['CPL (S) Commission'] = r['Total Commission']
    return r


def process(documents, account, year, month, domains, geo=None, site=None):
    import pycountry
    groups, seen, unknown, unknown_geo = defaultdict(list), set(), set(), set()
    stats = Counter()
    for i,doc in enumerate(documents,1):
        if i > MAX_DOCUMENTS:
            raise RuntimeError('Document safety limit exceeded; no output published')
        r = calculate(doc, account,year,month)
        g,s,source = r['GEO code'],r['Site ID'],r['Country / Active Source']
        if (geo and g!=geo) or (site and s!=site):
            raise ValueError('Unexpected GEO/site in extraction')
        key = (g,s,source)
        if key in seen:
            raise ValueError(f'Duplicate source key: {account}/{g}/{s}/{source}')
        seen.add(key)
        stats['documents'] += 1
        if s not in domains:
            unknown.add(s)
        d = evaluate_source(account,s,r['SOI'],r['Unique Buyers'],r['Total Commission'])
        stats[d.reason] += 1
        if not d.eligible:
            continue
        if s not in domains:
            raise ValueError(f'Eligible site {s} has no domain mapping; update Domains.csv')
        country = pycountry.countries.get(alpha_2=g)
        if country is None:
            unknown_geo.add(g)
        r.update({'GEO':country.name if country else g, 'offer':domains[s], 'MARKETING ROI':d.marketing_roi, 'Colour':d.colour, 'Rule':d.reason})
        groups[g,s].append(r)
        stats['eligible'] += 1
        stats[d.colour] += 1
    for rows in groups.values():
        rows.sort(key=lambda r:(r['Total Commission Per Buyer'] is not None, -(r['Total Commission Per Buyer'] or Decimal(0)), r['Country / Active Source']))
    return groups,dict(stats),sorted(unknown),sorted(unknown_geo)



def extract_account(collection, query, account, year, month, domains, geo=None, site=None):
    """Retry one server execution timeout, never publish partial account data."""
    from pymongo.errors import ExecutionTimeout

    attempts = 2
    cooldown_seconds = 20
    for attempt in range(1, attempts + 1):
        print(f'{account}: extracting {year:04d}-{month:02d} '
              f'(attempt {attempt}/{attempts}; maxTimeMS={MAX_TIME_MS}; batch=1000)', flush=True)
        started = time.monotonic()
        received = 0
        cursor = None
        try:
            cursor = (collection.find(query, PROJECTION).max_time_ms(MAX_TIME_MS)
                      .limit(MAX_DOCUMENTS + 1).batch_size(1000))

            def tracked_documents():
                nonlocal received
                for doc in cursor:
                    received += 1
                    if received % 5000 == 0:
                        print(f'{account}: received {received:,} documents '
                              f'({time.monotonic() - started:.1f}s elapsed)', flush=True)
                    yield doc

            result = process(tracked_documents(), account, year, month, domains, geo, site)
        except ExecutionTimeout as exc:
            print(f'{account}: MongoDB execution timeout after receiving {received:,} documents '
                  f'({time.monotonic() - started:.1f}s elapsed; code={exc.code}). '
                  'Partial account data discarded.', flush=True)
            if exc.code != 50 or attempt == attempts:
                print(f'{account}: extraction aborted. No reports will be published. '
                      'Review the query execution limit, indexes and database workload.', flush=True)
                raise
        else:
            print(f'{account}: extraction complete — {received:,} documents in '
                  f'{time.monotonic() - started:.1f}s.', flush=True)
            return result
        finally:
            if cursor is not None:
                cursor.close()
        print(f'{account}: retrying once in {cooldown_seconds}s with the same query and safety limits.', flush=True)
        time.sleep(cooldown_seconds)


def display(col,v):
    if v is None: return 'N/A'
    if col == 'MARKETING ROI': return f'{v*100:+.0f}%'
    if col in PERCENT: return f'{(v*100).quantize(Decimal(".01"),rounding=ROUND_HALF_UP):,.2f}%'
    if col in MONEY: return f'€{v.quantize(Decimal(".01"),rounding=ROUND_HALF_UP):,.2f}'
    if isinstance(v,int): return f'{v:,}'
    return str(v)


def write_excel(path, rows):
    columns = INTERNAL
    # xlsxwriter is a dependency of the user's standalone report application.
    import xlsxwriter
    with xlsxwriter.Workbook(str(path), {'strings_to_formulas':False,'strings_to_urls':False}) as w:
        s = w.add_worksheet('Quality report')
        header = w.add_format({'bold':True,'bg_color':'#91191A','font_color':'#FFFFFF','text_wrap':True,'valign':'vcenter','align':'center'})
        formats = {}
        for band in (0,1):
            for typ,numfmt in [('text','General'),('count','#,##0'),('pct','0.00%'),('money','"€"#,##0.00;[Red]-"€"#,##0.00')]:
                formats[band,typ] = w.add_format({'bg_color':'#F1F5F9' if band else '#FFFFFF','num_format':numfmt,'valign':'vcenter'})
        roi = {k:w.add_format({'bg_color':bg,'font_color':fg,'bold':True,'align':'center','num_format':'+0%;-0%;0%'}) for k,(bg,fg) in COLOURS.items()}
        for j,c in enumerate(columns):
            s.write_string(0,j,c,header)
            s.set_column(j,j, 27 if c == 'offer' else 22 if c in ('GEO','Country / Active Source') else max(14,min(25,len(c)+3)))
        s.set_row(0,32)
        for i,r in enumerate(rows,1):
            for j,c in enumerate(columns):
                v=r[c]; band=i%2
                if c=='MARKETING ROI': s.write_number(i,j,float(v),roi[r['Colour']])
                elif v is None: s.write_string(i,j,'N/A',formats[band,'text'])
                elif isinstance(v,str): s.write_string(i,j,v,formats[band,'text'])
                else: s.write_number(i,j,float(v),formats[band,'pct' if c in PERCENT else 'money' if c in MONEY else 'count'])
        s.freeze_panes(1,3)
        s.autofilter(0,0,len(rows),len(columns)-1)
        s.set_landscape(); s.fit_to_pages(1,0)


# External HTML presentation only. No financial or classification logic here.
CSS = '''\
:root{color-scheme:light;--accent:#91191A;--ink:#202124;--muted:#64666d;--line:rgba(78,62,68,.13);--glass:rgba(255,255,255,.80);font-family:-apple-system,BlinkMacSystemFont,"SF Pro Display","Segoe UI",system-ui,Arial,sans-serif;font-size:14px;color:var(--ink)}
*{box-sizing:border-box}body{margin:0;min-height:100vh;background:radial-gradient(ellipse at 9% 4%,#e8d6dc 0,transparent 48%),radial-gradient(ellipse at 95% 16%,#d9e0ed 0,transparent 50%),linear-gradient(135deg,#eae5e9,#eef0f4 60%,#e6e0e6);background-attachment:fixed}
main{max-width:1400px;margin:0 auto;padding:38px 32px 24px}
header{position:relative;overflow:hidden;padding:29px 32px 30px;border:1px solid rgba(255,255,255,.32);border-radius:24px;color:white;background:radial-gradient(ellipse at 92% 0%,#b94b50 0,transparent 65%),linear-gradient(125deg,#91191A,#79161d);box-shadow:0 12px 30px #64202b1c,inset 0 1px 0 #ffffff38}
header small{font-weight:550;font-size:13px;letter-spacing:.015em;color:#ffe8e8}h1{font-size:clamp(26px,3vw,38px);letter-spacing:-.045em;font-weight:650;line-height:1.16;margin:8px 0 10px}header div{font-size:15px;color:#fff4f4;font-weight:450}
.panel{margin-top:18px;background:var(--glass);border:1px solid #ffffffdc;border-radius:22px;padding:22px;box-shadow:0 12px 34px #322d4210,inset 0 1px 1px #ffffff;backdrop-filter:blur(20px);-webkit-backdrop-filter:blur(20px)}
.toolbar{display:flex;gap:16px;align-items:center;justify-content:space-between;flex-wrap:wrap;margin-bottom:20px}.toolbar strong{font-size:18px;font-weight:650;letter-spacing:-.03em}.toolbar-controls{display:flex;gap:12px;align-items:flex-end;flex-wrap:wrap}.field{display:flex;flex-direction:column;gap:6px;color:var(--muted);font-size:12px;font-weight:550}.field input,.field select{font:inherit;font-size:13px;font-weight:450;color:var(--ink);height:38px;border:1px solid #ffffffed;border-radius:12px;padding:0 13px;background:linear-gradient(160deg,#ffffffdd,#ffffff6b);box-shadow:inset 0 1px 2px #ffffff,0 1px 4px #38334412;outline:none}.field input{width:205px}.field select{min-width:205px;padding-right:32px;appearance:none;background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 12 12'%3E%3Cpath d='m3 4 3 3 3-3' fill='none' stroke='%2364666d' stroke-width='1.5' stroke-linecap='round' stroke-linejoin='round'/%3E%3C/svg%3E"),linear-gradient(160deg,#ffffffdd,#ffffff6b);background-position:right 12px center,0 0;background-repeat:no-repeat;cursor:pointer}.field input:focus-visible,.field select:focus-visible{outline:2px solid var(--accent);outline-offset:2px}.field input::placeholder{color:#85858c}
.scroll{overflow-x:auto;border:1px solid var(--line);border-radius:15px;background:#ffffffb8;scrollbar-width:thin;scrollbar-color:#b2a5ac transparent}.scroll:focus-visible{outline:2px solid var(--accent);outline-offset:3px}table{border-collapse:separate;border-spacing:0;width:100%;white-space:nowrap;font-variant-numeric:tabular-nums}th,td{padding:13px 12px;text-align:center;vertical-align:middle;border-bottom:1px solid var(--line)}th{background:#eae5e9;color:#474148;font-size:11.5px;font-weight:650;line-height:1.4}th[aria-sort=descending],th[aria-sort=ascending]{background:#f1dfe1;color:var(--accent)}th[aria-sort=descending]:after{content:" ↓";font-weight:700}th[aria-sort=ascending]:after{content:" ↑";font-weight:700}td{font-size:13px}tbody tr:nth-child(even){background:#f5f2f5a6}tbody tr:hover{background:#f0e6eaa6}tbody tr:last-child td{border-bottom:0}tr[hidden]{display:none!important}
.roi-pill{display:inline-block;min-width:62px;padding:5px 10px;border-radius:999px;font-weight:650;font-size:12px}.GREEN .roi-pill{background:#dcfce7;color:#166534}.ORANGE .roi-pill{background:#ffedd5;color:#9a3412}.RED .roi-pill{background:#fee2e2;color:#991b1b}
footer{font-size:12px;color:#5f5a62;margin:18px 5px 0;line-height:1.5}
@media(max-width:800px){main{padding:20px 14px}header{padding:23px 22px;border-radius:18px}.panel{padding:15px;border-radius:18px}.toolbar{align-items:flex-start;gap:14px}.toolbar-controls{width:100%}.field{flex:1 1 175px;min-width:0}.field input,.field select{width:100%;min-width:0}th,td{padding:12px 10px}}
@media(prefers-reduced-motion:reduce){*{scroll-behavior:auto}}
@media print{body{background:white}main{max-width:none;margin:0;padding:0}header,.panel,.scroll{box-shadow:none;backdrop-filter:none}.toolbar-controls{display:none}.scroll{overflow:visible}table{white-space:normal}th,td{padding:6px 4px;font-size:10px}header,.roi-pill{print-color-adjust:exact;-webkit-print-color-adjust:exact}}

/* Custom light glass menu: never use the OS/browser option popup when JS is available. */
.sort-wrap{position:relative;min-width:205px}.sort-wrap select{width:100%;background-color:#fff;color:#202124}.sort-wrap select option{background:#fff;color:#202124}.sort-wrap select[hidden],.sort-menu[hidden]{display:none!important}
.sort-button{width:100%;min-width:205px;height:38px;padding:0 13px;display:flex;align-items:center;justify-content:space-between;gap:18px;border:1px solid #fffffff0;border-radius:12px;background:linear-gradient(155deg,#ffffffeb,#ffffff73);box-shadow:inset 0 1px 2px #ffffff,0 1px 5px #38334416;color:var(--ink);font:inherit;font-size:13px;font-weight:500;cursor:pointer;text-align:left;transition:box-shadow .15s,background .15s}.sort-button:hover{background:linear-gradient(155deg,#fff,#f8f1f3);box-shadow:inset 0 1px 2px #fff,0 2px 8px #38334420}.sort-button:focus-visible{outline:2px solid var(--accent);outline-offset:2px}.sort-button[aria-expanded=true]{box-shadow:inset 0 1px 3px #4f354020,0 2px 5px #38334415}.sort-chevron{width:8px;height:8px;flex:0 0 8px;border-right:1.5px solid #69636b;border-bottom:1.5px solid #69636b;transform:translateY(-2px) rotate(45deg);margin-right:2px}.sort-button[aria-expanded=true] .sort-chevron{transform:translateY(2px) rotate(225deg)}
.toolbar{position:relative;z-index:2}.sort-menu{position:absolute;z-index:10;top:calc(100% + 7px);right:0;min-width:100%;width:max-content;max-width:calc(100vw - 60px);padding:5px;border:1px solid #fff;border-radius:14px;background:linear-gradient(150deg,rgba(255,255,255,.97),rgba(247,242,246,.95));box-shadow:0 12px 30px #3c243332,0 3px 8px #3c243312,inset 0 1px 1px #fff;backdrop-filter:blur(22px) saturate(130%);-webkit-backdrop-filter:blur(22px) saturate(130%);color:#29262c;max-height: min(320px,60vh);overflow:auto}.sort-option{display:flex;align-items:center;justify-content:space-between;gap:20px;min-height:34px;padding:7px 11px;border:1px solid transparent;border-radius:9px;font-size:13px;font-weight:450;cursor:pointer;white-space:nowrap;user-select:none}.sort-option[data-active=true]{background:#efe0e3;border-color:#e6cfd3;color:#79161d}.sort-option[aria-selected=true]{color:var(--accent);font-weight:650}.sort-check{width:11px;height:6px;border-left:2px solid currentColor;border-bottom:2px solid currentColor;transform:rotate(-45deg);visibility:hidden;margin-right:2px;margin-bottom:3px;flex:none}.sort-option[aria-selected=true] .sort-check{visibility:visible}
@media(max-width:800px){.sort-wrap,.sort-button{min-width:0;width:100%}.sort-menu{max-width:calc(100vw - 60px)}}
@media(forced-colors:active){.sort-button,.sort-menu,.sort-option[data-active=true]{background:Canvas;color:CanvasText;border:1px solid ButtonText}.sort-option[data-active=true]{outline:1px solid Highlight}.sort-option[aria-selected=true]{color:CanvasText}}

'''


EXTERNAL_JS = '''\
const input = document.getElementById('search');
const sort = document.getElementById('sort');
const tbody = document.querySelector('tbody');
const rows = Array.from(tbody.rows); // Preserve original order for ties/reset.
const headers = Array.from(document.querySelectorAll('thead th'));
const sourceColumn = headers.findIndex(th => th.textContent === 'Country / Active Source');
const domainColumn = headers.findIndex(th => th.textContent === 'offer');

function filterRows() {
    const query = input.value.trim().toLowerCase();
    let n = 0;
    for (const r of rows) {
        r.hidden = !r.cells[sourceColumn].textContent.toLowerCase().includes(query);
        if (!r.hidden) n++;
    }
    document.getElementById('count').textContent = n + (document.body.dataset.consolidated === 'true' ? ' source rows' : ' active sources');
}

// Sort only the already displayed external values. No hidden raw KPI data,
// no financial recalculation, and no changes to source eligibility or ROI.
function displayedNumber(row, column) {
    const text = row.cells[column].textContent.trim();
    if (!text || text === 'N/A') return null;
    const value = Number(text.replace(/[€,%\\s]/g, '').replace(/−/g, '-'));
    return Number.isFinite(value) ? value : null;
}
function sortRows() {
    const column = sort.value === '' ? -1 : Number(sort.value);
    const textSort = column >= 0 && column === domainColumn;
    const ordered = rows.map((row, index) => ({row, index,
        value: column < 0 ? null : textSort ? row.cells[column].textContent.trim() : displayedNumber(row, column)}));
    if (column >= 0) {
        ordered.sort((a, b) => {
            if (a.value === null) return b.value === null ? a.index - b.index : 1;
            if (b.value === null) return -1;
            if (textSort) return a.value.localeCompare(b.value, 'en', {sensitivity:'base'}) || a.index - b.index;
            return b.value - a.value || a.index - b.index;
        });
    }
    const fragment = document.createDocumentFragment();
    for (const item of ordered) fragment.appendChild(item.row);
    tbody.appendChild(fragment);
    headers.forEach((th, i) => {
        if (i === column) th.setAttribute('aria-sort', textSort ? 'ascending' : 'descending');
        else th.removeAttribute('aria-sort');
    });
    filterRows();
}
input.addEventListener('input', filterRows);
sort.addEventListener('change', sortRows);

// Presentation-only replacement for the native select. The select remains the
// authoritative value and invokes the existing change/sortRows handler.
(function enhanceSortMenu() {
    const wrap = sort.parentElement;
    const label = document.getElementById('sort-label');
    const options = Array.from(sort.options);
    const button = document.createElement('button');
    button.type = 'button'; button.id = 'sort-button'; button.className = 'sort-button';
    button.setAttribute('role', 'combobox');
    button.setAttribute('aria-labelledby', 'sort-label sort-value');
    button.setAttribute('aria-haspopup', 'listbox');
    button.setAttribute('aria-expanded', 'false');
    button.setAttribute('aria-controls', 'sort-menu');
    const value = document.createElement('span'); value.id = 'sort-value';
    const chevron = document.createElement('span'); chevron.className = 'sort-chevron'; chevron.setAttribute('aria-hidden', 'true');
    button.append(value, chevron);
    const menu = document.createElement('div'); menu.id = 'sort-menu'; menu.className = 'sort-menu'; menu.hidden = true;
    menu.setAttribute('role', 'listbox'); menu.setAttribute('aria-labelledby', 'sort-label');
    let active = 0;
    const items = options.map((option, i) => {
        const item = document.createElement('div'); item.className = 'sort-option'; item.id = 'sort-option-' + i;
        item.setAttribute('role', 'option');
        const text = document.createElement('span'); text.textContent = option.textContent;
        const check = document.createElement('span'); check.className = 'sort-check'; check.setAttribute('aria-hidden', 'true');
        item.append(text, check);
        item.addEventListener('pointermove', () => setActive(i, false));
        item.addEventListener('pointerdown', e => e.preventDefault());
        item.addEventListener('click', () => choose(i));
        menu.append(item); return item;
    });
    function refresh() {
        value.textContent = sort.selectedOptions[0].textContent;
        items.forEach((item, i) => item.setAttribute('aria-selected', String(i === sort.selectedIndex)));
    }
    function setActive(i, scroll = true) {
        active = Math.max(0, Math.min(items.length - 1, i));
        items.forEach((item, n) => item.dataset.active = String(n === active));
        button.setAttribute('aria-activedescendant', items[active].id);
        if (scroll) items[active].scrollIntoView({block:'nearest', inline:'nearest'});
    }
    function open() {
        refresh(); menu.hidden = false; button.setAttribute('aria-expanded','true');
        setActive(sort.selectedIndex);
    }
    function close() {
        menu.hidden = true; button.setAttribute('aria-expanded','false'); button.removeAttribute('aria-activedescendant');
    }
    function choose(i) {
        const old = sort.selectedIndex; sort.selectedIndex = i;
        if (i !== old) sort.dispatchEvent(new Event('change', {bubbles:true}));
        refresh(); close(); button.focus({preventScroll:true});
    }
    button.addEventListener('click', () => menu.hidden ? open() : close());
    button.addEventListener('keydown', e => {
        if (e.key === 'Tab') {close(); return;}
        if (e.key === 'Escape') {if (!menu.hidden) {e.preventDefault(); close();} return;}
        if (['ArrowDown','ArrowUp','Home','End','Enter',' '].includes(e.key)) {
            e.preventDefault();
            if (menu.hidden) {open(); if (e.key === 'Home') setActive(0); if (e.key === 'End') setActive(items.length-1); return;}
            if (e.key === 'Enter' || e.key === ' ') {choose(active); return;}
            setActive(e.key === 'Home' ? 0 : e.key === 'End' ? items.length-1 : active + (e.key === 'ArrowDown' ? 1 : -1));
        }
    });
    button.addEventListener('blur', close);
    document.addEventListener('pointerdown', e => {if (!wrap.contains(e.target)) close();});
    sort.addEventListener('change', refresh);
    wrap.append(button, menu); refresh();
    sort.hidden = true; sort.tabIndex = -1; label.htmlFor = button.id;
})();
'''


def write_html(path,rows,account,year,month,*, consolidated=False):
    e=escape
    columns = EXTERNAL
    head=''.join(f'<th scope="col">{e(c)}</th>' for c in columns)
    body=[]
    for r in rows:
        cells=[]
        for c in columns:
            attr=f' class="{r["Colour"]}"' if c=='MARKETING ROI' else ''
            value=e(display(c,r[c]))
            if c=='MARKETING ROI':
                value=f'<span class="roi-pill">{value}</span>'
            cells.append(f'<td{attr}>{value}</td>')
        body.append('<tr>'+''.join(cells)+'</tr>')
    period=date(year,month,1).strftime('%B %Y')
    title=f'{ACCOUNT_NAMES.get(account, "All accounts")} · {period}'
    subtitle='All countries / All domains · Consolidated' if consolidated else f'{rows[0]["GEO"]} / {rows[0]["offer"]}'
    sort_columns=('offer','API Calls','API Accepted','AR(API)','EPC(acc)','EPC(calls)','MARKETING ROI')
    labels={'offer':'Domain (A–Z)','MARKETING ROI':'Marketing ROI'}
    sort_options=''.join(f'<option value="{columns.index(c)}">{e(labels.get(c,c))}</option>' for c in sort_columns)
    path.write_text(f'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{e(title)}</title><style>{CSS}</style></head>
<body data-consolidated="{str(consolidated).lower()}"><main>
<header><small>{e(title)}</small><h1>API quality report</h1><div>{e(subtitle)}</div></header>
<section class="panel" aria-label="Source quality report">
<div class="toolbar"><strong id="count" aria-live="polite">{len(rows)} {'source rows' if consolidated else 'active sources'}</strong><div class="toolbar-controls">
<label class="field" for="search">Search source<input id="search" type="search" placeholder="Active Source"></label>
<div class="field sort-field"><label id="sort-label" for="sort">Sort by (metrics: highest first)</label><div class="sort-wrap"><select id="sort"><option value="">Original order</option>{sort_options}</select></div></div>
</div></div>
<div class="scroll" tabindex="0" role="region" aria-label="Quality report table"><table><thead><tr>{head}</tr></thead><tbody>{''.join(body)}</tbody></table></div>
</section><footer>Marketing ROI is an assigned adjustment, not measured financial ROI.</footer>
</main><script>{EXTERNAL_JS}</script></body></html>''',encoding='utf-8')


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--year',type=int,required=True); p.add_argument('--month',type=int,required=True,choices=range(1,13))
    p.add_argument('--account',choices=['ALL',*ACCOUNT_NAMES],default='ALL')
    p.add_argument('--geo',type=str.upper); p.add_argument('--site',type=str.upper)
    p.add_argument('--domains',type=Path,default=ROOT/'Domains.csv')
    p.add_argument('--snapshot',type=Path,help='Offline QA: a previous raw validation JSON, not a filtered CSV')
    p.add_argument('--output',type=Path,help='New output directory (must not exist)')
    a=p.parse_args(); idx=month_index(a.year,a.month)
    for c in (a.geo,a.site):
        if c and not re.fullmatch(r'[A-Z0-9]+',c): p.error('Invalid GEO/site code')
    import xlsxwriter, pycountry  # Check dependencies before connecting.
    domains=load_domains(a.domains)
    business_rules = rules_snapshot()  # Capture the loaded rules before extraction.
    print(f"Business rules version: {business_rules['version']} (module: {evaluate_source.__module__})", flush=True)
    out=a.output or Path(f'QA_Reports_{a.account}_{a.year:04d}{a.month:02d}'+(f'_{a.geo}' if a.geo else '')+(f'_{a.site}' if a.site else ''))
    out=out.resolve()
    if out.exists(): p.error('Output exists; choose a new --output directory')
    accounts=list(ACCOUNT_NAMES) if a.account=='ALL' else [a.account]
    results={}
    if a.snapshot:
        if len(accounts)!=1: p.error('--snapshot requires one account')
        snap=json.loads(a.snapshot.read_text(encoding='utf-8-sig'))
        query={'indirectAccountId':a.account,'dayIndex':idx}
        if a.geo: query['country']=a.geo
        if a.site: query['siteId']=a.site
        if snap.get('collection')!=COLLECTION or snap.get('query')!=query:
            p.error('Snapshot query does not match account, month, GEO and site; specify all original filters')
        results[a.account]=process(snap['documents'],a.account,a.year,a.month,domains,a.geo,a.site)
    else:
        from mongo_connection import configure,get_db,close_connection
        from pymongo.read_preferences import ReadPreference
        try:
            configure(mongo_host='172.31.3.22',mongo_port=27017,mongo_db='cb-reporting')
            db=get_db()
            info=db.client.admin.command('isMaster',read_preference=ReadPreference.SECONDARY)
            if info.get('setName')!='wiiziimaxx-reporting' or info.get('secondary') is not True:
                raise RuntimeError('Unexpected database environment; stopping')
            for account in accounts:
                query={'indirectAccountId':account,'dayIndex':idx}
                if a.geo: query['country']=a.geo
                if a.site: query['siteId']=a.site
                results[account] = extract_account(db[COLLECTION], query, account,
                                                   a.year, a.month, domains, a.geo, a.site)
        finally: close_connection()
    # Publish only after extraction and generation succeed; never overwrite prior output.
    out.parent.mkdir(parents=True,exist_ok=True)
    stage=Path(tempfile.mkdtemp(prefix='.report_stage_',dir=out.parent))
    manifest={'status':'QA_DRAFT','year':a.year,'month':a.month,'collection':COLLECTION,'dayIndex':idx,'mode':'snapshot' if a.snapshot else 'live','scope':{'account':a.account,'geo':a.geo,'site':a.site},'limitations':['LIA/JZL Ad Revenues and CPL(S) commission mapping not separately validated; JZL API metrics and positive-buyer ratios not fully validated.','Offer uses domain name; confirm partner label convention.','Ratios with zero denominators display N/A. Buyer sums are not deduplicated across sources.','Display rounding may differ from WiiMaxx at half-cent boundaries.'],'accounts':{},'reports':[]}
    manifest['business_rules'] = business_rules
    manifest['consolidated_reports'] = []
    try:
        for account,(groups,stats,unknown,unknown_geo) in results.items():
            acc={'stats':stats,'nonempty_reports':len(groups),'unmapped_site_codes':unknown,'unmapped_geo_codes':unknown_geo,'eligible_commission_eur':str(sum((r['Total Commission'] for rows in groups.values() for r in rows),Decimal(0)))}
            manifest['accounts'][account]=acc
            print(f'{account}: documents={stats.get("documents",0)}, reports={len(groups)}, eligible={stats.get("eligible",0)}, green={stats.get("GREEN",0)}, orange={stats.get("ORANGE",0)}, red={stats.get("RED",0)}, commission EUR={acc["eligible_commission_eur"]}')
            if unknown: print('Unmapped site codes (no eligible rows):',', '.join(unknown))
            if unknown_geo: print('Unmapped GEOs:',', '.join(unknown_geo))
            for (geo,site),rows in sorted(groups.items()):
                stem=f'{account}_{geo}_{site}_{a.year:04d}{a.month:02d}'
                ip=Path('internal')/account/f'QA_Internal_{stem}.xlsx'; ep=Path('external')/account/f'QA_External_{stem}.html'
                for path in (ip,ep): (stage/path).parent.mkdir(parents=True,exist_ok=True)
                write_excel(stage/ip,rows); write_html(stage/ep,rows,account,a.year,a.month)
                manifest['reports'].append({'account':account,'geo':geo,'site_id':site,'domain':domains[site],'rows':len(rows),'commission_eur':str(sum((r['Total Commission'] for r in rows),Decimal(0))),'classifications':dict(Counter(r['Colour'] for r in rows)),'internal':ip.as_posix(),'external':ep.as_posix()})
        if not a.geo and not a.site:
            # Keep each original account/GEO/domain/source row intact.
            merged = [r for account in accounts
                      for _, rows in sorted(results[account][0].items()) for r in rows]
            if merged:
                stem=f'{a.account}_ALL_COUNTRIES_ALL_DOMAINS_{a.year:04d}{a.month:02d}'
                ip=Path('consolidated')/'internal'/f'QA_Internal_{stem}.xlsx'
                ep=Path('consolidated')/'external'/f'QA_External_{stem}.html'
                for path in (ip,ep): (stage/path).parent.mkdir(parents=True,exist_ok=True)
                write_excel(stage/ip, merged)
                write_html(stage/ep, merged, a.account,a.year,a.month,consolidated=True)
                manifest['consolidated_reports'].append({
                    'account':a.account,'rows':len(merged),
                    'commission_eur':str(sum((r['Total Commission'] for r in merged),Decimal(0))),
                    'classifications':dict(Counter(r['Colour'] for r in merged)),
                    'internal':ip.as_posix(),'external':ep.as_posix()})
                print(f'Consolidated: {len(merged)} source rows, one extra report pair.')
                if a.account=='ALL':
                    print('Consolidated ALL-account HTML is for authorised review; check scope before partner distribution.')
        (stage/'manifest.json').write_text(json.dumps(manifest,indent=2,ensure_ascii=False),encoding='utf-8')
        if out.exists(): raise FileExistsError(out)
        stage.rename(out)
    finally:
        if stage.exists(): shutil.rmtree(stage)
    print('Saved QA reports:',out)
    print('Individual report pairs:',len(manifest['reports']))
    print('Consolidated report pairs:',len(manifest['consolidated_reports']))
    print('Report pairs:',len(manifest['reports'])+len(manifest['consolidated_reports']))

if __name__=='__main__': main()
