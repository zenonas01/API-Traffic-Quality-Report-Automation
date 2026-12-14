"""Redwalking Monthly QA Reports — macOS-inspired liquid glass desktop UI with frosted surfaces.
Run on Windows: py -3.14 report_gui_v17.py
Run elsewhere: python report_gui_v17.py
Requires: pywebview, pycountry and the existing report project dependencies.
All UI assets are embedded; no external web resources are loaded.
"""
import base64
import calendar
import json
import os
import queue
import re
import subprocess
import sys
import threading
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parent
ACCOUNTS = {'All accounts': 'ALL', 'LosPollos API (FJF)': 'FJF',
            'LosPollos 35+ (LIA)': 'LIA', 'LosPollos Social Media (JZL)': 'JZL'}
MONTHS = [f'{i:02d} - {calendar.month_name[i]}' for i in range(1, 13)]
REQUIRED = ('generate_reports.py', 'mongo_connection.py', 'report_inventory.py',
            'report_source_preview.py', 'report_rules.py', 'Domains.csv')
ALL_DOMAINS = 'All domains'
ALL_GEOS = 'All countries'


def read_geo_options():
    # Same ISO country catalogue used by generate_reports.py. No database call.
    import pycountry
    countries = sorted(pycountry.countries, key=lambda c: c.name.casefold())
    return {f'{c.name} ({c.alpha_2})': c.alpha_2 for c in countries}


def selected_geo_code(selection, options):
    if selection == ALL_GEOS:
        return ''
    if selection not in options:
        raise ValueError('Select a country from the GEO dropdown.')
    return options[selection]


def read_domain_options():
    # Reuse the generator's exact CSV validation; importing does not connect to MongoDB.
    from generate_reports import load_domains
    mapping = load_domains(ROOT / 'Domains.csv')
    return {f'{name} ({code})': code for code, name in sorted(mapping.items(), key=lambda x: x[1].casefold())}


def build_command(account, year, month, parent, geo='', site=''):
    if account not in ACCOUNTS.values():
        raise ValueError('Select a valid account.')
    year, month = int(year), int(month)
    if not 2000 <= year <= 2099 or not 1 <= month <= 12:
        raise ValueError('Enter a valid year (2000–2099) and month.')
    if (year, month) >= (date.today().year, date.today().month):
        raise ValueError('Select a completed calendar month.')
    geo, site = geo.strip().upper(), site.strip().upper()
    if geo and not re.fullmatch(r'[A-Z0-9]+', geo):
        raise ValueError('GEO must be an alphanumeric code.')
    if site and not re.fullmatch(r'[A-Z0-9]+', site):
        raise ValueError('Site code must be an alphanumeric code.')
    parent = Path(parent).expanduser().resolve()
    if not parent.is_dir():
        raise ValueError('Select an existing output folder.')
    missing = [name for name in REQUIRED if not (ROOT / name).is_file()]
    if missing:
        raise ValueError('Missing project files: ' + ', '.join(missing))
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    suffix = (f'_{geo}' if geo else '') + (f'_{site}' if site else '')
    out = parent / f'QA_Reports_{account}_{year:04d}{month:02d}{suffix}_{stamp}'
    exe = Path(sys.executable)
    if exe.name.lower() == 'pythonw.exe':
        exe = exe.with_name('python.exe')
    cmd = [
        str(exe), '-u', str(ROOT / 'generate_reports.py'), '--account', account,
        '--year', str(year), '--month', str(month), '--output', str(out)
    ]
    if geo:
        cmd += ['--geo', geo]
    if site:
        cmd += ['--site', site]
    return cmd, out


def verify_output(out, expected_scope, year, month):
    out = Path(out).resolve()
    manifest = json.loads((out / 'manifest.json').read_text(encoding='utf-8'))
    if (manifest['scope'] != expected_scope or manifest['year'] != year
            or manifest['month'] != month or manifest['status'] != 'QA_DRAFT'):
        raise ValueError('Unexpected manifest scope or status.')
    reports = manifest['reports']
    paths, keys = set(), set()
    for r in reports:
        key = (r['account'], r['geo'], r['site_id'])
        if key in keys or r['rows'] <= 0 or sum(r['classifications'].values()) != r['rows']:
            raise ValueError('Invalid or duplicate report entry.')
        keys.add(key)
        for name, ext in [('internal', '.xlsx'), ('external', '.html')]:
            f = (out / r[name]).resolve()
            if not f.is_relative_to(out) or f.suffix.lower() != ext or f in paths:
                raise ValueError('Invalid or duplicate report path.')
            if not f.is_file() or f.stat().st_size == 0:
                raise ValueError(f'Missing or empty report: {r[name]}')
            paths.add(f)
    expected_accounts = {'FJF', 'LIA', 'JZL'} if expected_scope['account'] == 'ALL' else {expected_scope['account']}
    if set(manifest['accounts']) != expected_accounts or any(r['account'] not in expected_accounts for r in reports):
        raise ValueError('Manifest account mismatch.')
    for a, info in manifest['accounts'].items():
        subset = [r for r in reports if r['account'] == a]
        if len(subset) != info['nonempty_reports'] or sum(r['rows'] for r in subset) != info['stats'].get('eligible', 0):
            raise ValueError(f'Manifest counts do not reconcile: {a}')
    # Consolidated reports duplicate eligible rows by design: validate separately.
    merged = manifest.get('consolidated_reports', [])
    expected_merged = int(not expected_scope['geo'] and not expected_scope['site'] and bool(reports))
    if len(merged) != expected_merged:
        raise ValueError('Unexpected consolidated report count; check generator version.')
    for r in merged:
        expected_colours = {c: sum(p['classifications'].get(c,0) for p in reports)
                            for c in ('GREEN','ORANGE','RED')}
        expected_colours = {c:n for c,n in expected_colours.items() if n}
        if (r['account'] != expected_scope['account'] or
                r['rows'] != sum(p['rows'] for p in reports) or
                r['classifications'] != expected_colours or
                Decimal(r['commission_eur']) != sum((Decimal(p['commission_eur']) for p in reports),Decimal(0))):
            raise ValueError('Consolidated report totals do not reconcile.')
        for name, ext in [('internal','.xlsx'),('external','.html')]:
            f = (out / r[name]).resolve()
            if not f.is_relative_to(out) or f.suffix.lower()!=ext or f in paths:
                raise ValueError('Invalid or duplicate consolidated report path.')
            if not f.is_file() or f.stat().st_size==0:
                raise ValueError(f'Missing or empty consolidated report: {r[name]}')
            paths.add(f)
    return manifest


class ReportAPI:
    """Local JS bridge. The worker never manipulates the GUI directly."""
    def __init__(self):
        self._window = None
        self._lock = threading.RLock()
        self._events = queue.Queue()
        self._busy = False
        self._last_output = None
        self._domain_map = {}
        self._mapping_ok = False
        self._geo_map = read_geo_options()
        self._state = 'READY'
        self._status = 'Ready — select a completed calendar month.'
        self._warning = 'No reports generated in this session.'
        self._metrics = dict.fromkeys(('pairs', 'sources', 'commission'), '—')
        self._summary = {a: ['—'] * 5 for a in ('FJF', 'LIA', 'JZL')}
        self._pending_log = self._status + '\n'
        self._clear_log = False
        self._error = None
        self._reload()

    def _reload(self):
        try:
            self._domain_map = read_domain_options()
            self._mapping_ok = True
            return None
        except Exception as exc:
            self._domain_map = {}
            self._mapping_ok = False
            self._pending_log += f'Domain mapping error: {exc}\n'
            return str(exc)

    def _mapping(self):
        return {'domains': [ALL_DOMAINS, *self._domain_map],
                'mapping_ok': self._mapping_ok,
                'mapping_label': (f'{len(self._domain_map)} mapped domains available.'
                                  if self._mapping_ok else 'Domain mapping unavailable')}

    def initialize(self):
        with self._lock:
            last = date.today().replace(day=1) - timedelta(days=1)
            return {'accounts': list(ACCOUNTS), 'months': MONTHS,
                    'countries': [ALL_GEOS, *self._geo_map],
                    'years': [str(y) for y in range(min(last.year, 2099), 1999, -1)],
                    'year': last.year, 'month': MONTHS[last.month - 1],
                    'parent': str(ROOT), **self._mapping()}

    def reload_domains(self):
        with self._lock:
            if self._busy:
                return {'ok': False, 'error': 'Run in progress.'}
            error = self._reload()
            return {'ok': error is None, 'error': error, **self._mapping()}

    def browse(self, parent):
        import webview
        with self._lock:
            if self._busy:
                return {'ok': False, 'error': 'Run in progress.'}
        try:
            folder = Path(parent).expanduser()
            directory = str(folder) if folder.is_dir() else str(ROOT)
            dialog = (webview.FileDialog.FOLDER if hasattr(webview, 'FileDialog')
                      else webview.FOLDER_DIALOG)
            result = self._window.create_file_dialog(dialog, directory=directory,
                                                    allow_multiple=False)
            return {'ok': True, 'path': str(result[0]) if result else None}
        except Exception as exc:
            return {'ok': False, 'error': str(exc)}

    def copy_log(self, text):
        """Use the Windows clipboard outside the browser permission sandbox."""
        if sys.platform != 'win32':
            return {'ok': False, 'error': 'Native clipboard is only enabled on Windows.'}
        try:
            if not isinstance(text, str):
                raise TypeError('Expected log text.')
            # Base64 over stdin preserves Unicode and multiline text. Never insert
            # user/log content into a PowerShell command or command-line argument.
            script = (
                "$ErrorActionPreference = 'Stop'; "
                "Add-Type -AssemblyName System.Windows.Forms; "
                "$raw = [Console]::In.ReadToEnd(); "
                "$value = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($raw)); "
                "for ($i = 0; $i -lt 6; $i++) { "
                "try { if ($value.Length -eq 0) { [Windows.Forms.Clipboard]::Clear() } "
                "else { [Windows.Forms.Clipboard]::SetText($value, [Windows.Forms.TextDataFormat]::UnicodeText) }; "
                "exit 0 } catch { if ($i -eq 5) { throw }; Start-Sleep -Milliseconds 100 } }"
            )
            powershell = Path(os.environ.get('SystemRoot', r'C:\Windows')) / 'System32' / 'WindowsPowerShell' / 'v1.0' / 'powershell.exe'
            result = subprocess.run(
                [str(powershell), '-NoProfile', '-NonInteractive', '-STA', '-Command', script],
                input=base64.b64encode(text.encode('utf-8')).decode('ascii'),
                capture_output=True, text=True, encoding='utf-8', errors='replace',
                timeout=12, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            if result.returncode:
                raise RuntimeError(result.stderr.strip() or 'Windows clipboard failed.')
            return {'ok': True}
        except Exception as exc:
            return {'ok': False, 'error': str(exc)}

    def start(self, settings):
        with self._lock:
            if self._busy or not self._mapping_ok:
                return {'ok': False, 'error': 'A run is active or domain mapping is unavailable.'}
            try:
                account = ACCOUNTS[settings['account']]
                year = int(settings['year'])
                month = int(settings['month'][:2])
                geo = selected_geo_code(settings['geo'], self._geo_map)
                selected = settings['domain']
                current = read_domain_options()
                if current != self._domain_map:
                    self._reload()
                    return {'ok': False, 'error': 'Domains.csv changed. Review the refreshed domain selection and run again.', **self._mapping()}
                site = '' if selected == ALL_DOMAINS else current[selected]
                cmd, out = build_command(account, year, month, settings['parent'], geo, site)
            except (ValueError, KeyError, OSError, ImportError, TypeError) as exc:
                return {'ok': False, 'error': str(exc)}
            self._busy = True
            self._last_output = None
            self._state = 'RUNNING'
            self._status = 'Extracting data and generating QA reports.'
            self._warning = 'Run in progress.'
            self._metrics = dict.fromkeys(self._metrics, '—')
            self._summary = {a: ['—'] * 5 for a in self._summary}
            self._clear_log = True
            self._error = None
            self._pending_log = (f'Account: {account} | Period: {year:04d}-{month:02d}\n'
                                 f'GEO: {settings["geo"]} | Domain: {selected}\nOutput: {out}\n\n')
            scope = {'account': account, 'geo': geo or None, 'site': site or None}
            try:
                threading.Thread(target=self._worker, args=(cmd, out, scope, year, month), daemon=True).start()
            except Exception as exc:
                self._fail(str(exc))
                return {'ok': False, 'error': str(exc)}
            return {'ok': True}

    def _worker(self, cmd, out, scope, year, month):
        try:
            env = os.environ.copy()
            env['PYTHONIOENCODING'] = 'utf-8'
            self._events.put(('log', f'Python executable: {cmd[0]}\nChecking report dependencies…\n'))
            check = subprocess.run(
                [cmd[0], '-c', 'import xlsxwriter, pycountry'],
                cwd=ROOT, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT, text=True, encoding='utf-8', errors='replace',
                env=env, timeout=30,
                creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            if check.returncode:
                if check.stdout:
                    self._events.put(('log', check.stdout.rstrip() + '\n'))
                if sys.platform == 'win32':
                    install = f'& "{cmd[0]}" -m pip install XlsxWriter pycountry'
                else:
                    import shlex
                    install = f'{shlex.quote(cmd[0])} -m pip install XlsxWriter pycountry'
                self._events.put(('log', f'Install dependencies in the interpreter shown above:\n{install}\n'))
                raise RuntimeError('Report dependency check failed. See execution log for the exact interpreter and installation command.')
            self._events.put(('log', 'Report dependencies OK.\n\n'))
            with subprocess.Popen(cmd, cwd=ROOT, stdout=subprocess.PIPE,
                                  stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                                  text=True, encoding='utf-8', errors='replace',
                                  bufsize=1, env=env,
                                  creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0)) as proc:
                for line in proc.stdout:
                    self._events.put(('log', line))
                code = proc.wait()
            if code:
                raise RuntimeError(f'Generator exited with code {code}. See execution log.')
            manifest = verify_output(out, scope, year, month)
            self._events.put(('done', (out, manifest)))
        except Exception as exc:
            self._events.put(('error', str(exc)))

    def _fail(self, error):
        self._busy = False
        self._last_output = None
        self._state = 'FAILED'
        self._status = 'Generation failed — see execution log.'
        self._warning = 'Run failed or output verification failed.'
        self._pending_log += '\nERROR: ' + error + '\n'
        self._error = error

    def _complete(self, out, m):
        # Same metric calculations and classifications as the original GUI.
        merged_count = len(m.get('consolidated_reports', []))
        pair_count = len(m['reports']) + merged_count
        metrics = {'pairs': f"{pair_count:,}",
                   'sources': f"{sum(i['stats'].get('eligible', 0) for i in m['accounts'].values()):,}",
                   'commission': f"€{sum((Decimal(i['eligible_commission_eur']) for i in m['accounts'].values()), Decimal(0)):,.2f}"}
        summary = {a: ['—'] * 5 for a in self._summary}
        warnings = []
        for a, info in m['accounts'].items():
            stats = info['stats']
            vals = [info['nonempty_reports'], *(stats.get(k, 0) for k in ('eligible', 'GREEN', 'ORANGE', 'RED'))]
            summary[a] = [f'{n:,}' for n in vals]
            for field, tag in [('unmapped_site_codes', 'site codes'), ('unmapped_geo_codes', 'GEO codes')]:
                if info.get(field):
                    warnings.append(f'{a}: unmapped {tag}: ' + ', '.join(info[field]))
        if warnings:
            self._pending_log += '\n' + '\n'.join(warnings) + '\n'
        self._metrics, self._summary = metrics, summary
        self._last_output = out
        self._busy = False
        self._state = 'COMPLETED'
        self._status = f"Completed — {2 * pair_count} files + manifest checked."
        if merged_count:
            self._pending_log += f"\nReport pairs: {len(m['reports'])} individual + {merged_count} consolidated. Eligible totals exclude duplicate merged rows.\n"
        self._warning = ('Mapping warnings — see execution log.' if warnings else
                         'No eligible sources for this selection.' if not m['reports'] else
                         'Report paths and counts verified. QA approval required.')

    def poll(self):
        with self._lock:
            for _ in range(200):
                try:
                    kind, value = self._events.get_nowait()
                except queue.Empty:
                    break
                if kind == 'log':
                    self._pending_log += value
                elif kind == 'done':
                    try:
                        self._complete(*value)
                    except Exception as exc:
                        self._fail(str(exc))
                elif kind == 'error':
                    self._fail(value)
            snapshot = {'busy': self._busy, 'mapping_ok': self._mapping_ok,
                        'state': self._state, 'status': self._status, 'warning': self._warning,
                        'metrics': dict(self._metrics), 'summary': {k: list(v) for k, v in self._summary.items()},
                        'can_open': self._last_output is not None and not self._busy,
                        'log': self._pending_log, 'clear_log': self._clear_log, 'error': self._error}
            self._pending_log, self._clear_log, self._error = '', False, None
            return snapshot

    def open_output(self):
        with self._lock:
            if not self._last_output or self._busy:
                return {'ok': False, 'error': 'No verified output folder is available.'}
            try:
                if sys.platform == 'win32':
                    os.startfile(str(self._last_output))
                else:
                    subprocess.Popen(['open' if sys.platform == 'darwin' else 'xdg-open', str(self._last_output)])
                return {'ok': True}
            except OSError as exc:
                return {'ok': False, 'error': str(exc)}

    def _on_close(self):
        with self._lock:
            busy = self._busy
        if busy:
            # A synchronous closing handler returning False cancels the native close.
            try:
                self._window.evaluate_js('showError("Run in progress", "Allow the current run to finish so the database connection closes cleanly.")')
            except Exception:
                pass
            return False
        return True


HTML = r'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Redwalking | Monthly QA Reports</title>
<style>

/* V16: refined Apple-inspired liquid glass styling with frosted surfaces. */
:root{
 color-scheme:light;
 font-family:-apple-system,BlinkMacSystemFont,"Inter Variable",Inter,"Segoe UI Variable","Segoe UI",Arial,sans-serif;
 font-size:13px;
 color:#1d1d1f;
 --muted:#49505d;
 --accent:#91191a;
 --accent-soft:#a83234;
 --green:#19734c;
 --orange:#94600e;
 --red:#91191a;
 --text:#1d1d1f;
 --line:rgba(255,255,255,.52);
 --line-strong:rgba(255,255,255,.72);
 --shadow:rgba(28,33,44,.14);
 --shadow-soft:rgba(28,33,44,.08);
 --glass-top:rgba(255,255,255,.56);
 --glass-bottom:rgba(255,255,255,.24);
 --glass-fill:rgba(255,255,255,.34);
 --glass-strong:rgba(255,255,255,.48);
 --glass-hover:rgba(255,255,255,.62);
 --field-top:rgba(255,255,255,.58);
 --field-bottom:rgba(255,255,255,.28);
}
*{box-sizing:border-box}
html,body{margin:0;width:100%;height:100%;overflow:hidden}
body{
 background:
  radial-gradient(1200px 520px at -12% -16%, rgba(255,255,255,.75), transparent 62%),
  radial-gradient(720px 300px at 112% -8%, rgba(145,25,26,.12), transparent 58%),
  radial-gradient(640px 360px at 50% 118%, rgba(255,255,255,.42), transparent 65%),
  linear-gradient(180deg,#dbe0e8 0%,#d2d7e0 42%,#c8ced8 100%);
}
body::before,body::after{content:"";position:fixed;inset:auto;pointer-events:none;z-index:0;border-radius:999px;filter:blur(60px);opacity:.95}
body::before{width:280px;height:280px;top:52px;right:64px;background:rgba(255,255,255,.26)}
body::after{width:360px;height:360px;left:-100px;bottom:-120px;background:rgba(145,25,26,.08)}
button,input,select{font:inherit;color:inherit}
button{cursor:pointer}
button:disabled{cursor:default;opacity:.48}
input:disabled{opacity:.6}
button:focus-visible,input:focus-visible,summary:focus-visible,.log:focus-visible{outline:2px solid rgba(145,25,26,.76);outline-offset:2px}
.shell{position:relative;z-index:1;height:100vh;min-height:0;display:flex;flex-direction:column;gap:14px;padding:16px 20px 12px;overflow:hidden;background:transparent}
.brandbar,.brand,.toolbar,.section-title,.loghead,.mapping,.statusline{display:flex;align-items:center}
.brandbar{flex:none;min-height:52px;gap:16px;justify-content:space-between;padding:0 2px 4px}
.brand{gap:11px;min-width:0;flex-shrink:0}
.logo{width:36px;height:36px;border-radius:50%;object-fit:cover;display:block;box-shadow:0 8px 20px rgba(145,25,26,.18), inset 0 1px 1px rgba(255,255,255,.36)}
.brand-divider{height:25px;width:1px;background:rgba(255,255,255,.52);margin:0 3px}
.brand-name{font-size:17px;font-weight:650;letter-spacing:-.55px;text-shadow:0 1px 0 rgba(255,255,255,.4)}
.workspace{font-size:10.5px;color:var(--muted);letter-spacing:.02em;margin-top:2px}
.toolbar{gap:8px;padding:5px;border:1px solid rgba(255,255,255,.55);border-radius:999px;background:linear-gradient(165deg,rgba(255,255,255,.40),rgba(255,255,255,.18));backdrop-filter:blur(26px) saturate(145%);-webkit-backdrop-filter:blur(26px) saturate(145%);box-shadow:inset 0 1px 0 rgba(255,255,255,.62),0 14px 36px rgba(36,44,60,.10),0 3px 10px rgba(36,44,60,.06);flex:none}
.pill,.control,.btn{background:linear-gradient(165deg,var(--field-top),var(--field-bottom));border:1px solid rgba(255,255,255,.66);box-shadow:inset 0 1px 0 rgba(255,255,255,.72),inset 0 -1px 2px rgba(84,96,120,.10),0 6px 18px rgba(35,41,54,.08),0 1px 2px rgba(35,41,54,.06);border-radius:15px;transition:background-color .15s,border-color .15s,box-shadow .15s,opacity .15s,transform .15s}
.pill{display:flex;align-items:center;gap:7px;padding:0 13px;height:34px;font-weight:560;white-space:nowrap;background:linear-gradient(165deg,rgba(255,255,255,.42),rgba(255,255,255,.18));box-shadow:inset 0 1px 0 rgba(255,255,255,.68),0 4px 12px rgba(35,41,54,.06)}
.dot{width:8px;height:8px;border-radius:50%;background:#258b4a;box-shadow:0 0 0 4px rgba(37,139,74,.14)}
.pill[data-state=RUNNING] .dot{background:#ae7826;animation:pulse 1.2s infinite}
.pill[data-state=FAILED] .dot{background:var(--red)}
@keyframes pulse{50%{opacity:.45}}
.columns{display:grid;grid-template-columns:minmax(270px,31%) minmax(0,1fr);grid-template-rows:minmax(0,1fr);gap:18px;flex:0 1 auto;min-height:0;align-items:stretch}
.glass{min-width:0;min-height:0}
.settings,.overview{overflow-y:auto;overscroll-behavior:contain;scrollbar-width:thin;scrollbar-color:#7b819640 transparent}
.settings,.overview,.logcard{
 border:1px solid rgba(255,255,255,.58);
 border-radius:24px;
 background:linear-gradient(165deg,var(--glass-top),var(--glass-bottom));
 backdrop-filter:blur(26px) saturate(145%);
 -webkit-backdrop-filter:blur(26px) saturate(145%);
 box-shadow:inset 0 1px 0 rgba(255,255,255,.68), inset 0 -1px 0 rgba(255,255,255,.16), 0 16px 40px rgba(38,47,63,.10), 0 4px 12px rgba(38,47,63,.06);
}
.settings{display:flex;flex-direction:column;padding:18px 18px 15px}.settings>*{flex-shrink:0}
.section-title{gap:8px;margin:0 0 15px;font-size:16px;font-weight:630;letter-spacing:-.35px}
.icon{width:19px;height:19px;flex:none;fill:none;stroke:currentColor;stroke-width:1.65;stroke-linecap:round;stroke-linejoin:round;color:#515867}
.section-title .icon{width:18px;height:18px}
.fields{display:grid;gap:10px}
.field{display:grid;gap:5px;min-width:0}
.field-label{display:flex;align-items:center;gap:7px;font-size:12px;color:#404652;font-weight:550}.field-label .icon{width:15px;height:15px}
.control{min-width:0;width:100%;height:35px;padding:0 12px;background-color:transparent}
.control:hover:not(:disabled),.btn:hover:not(:disabled){background:linear-gradient(165deg,rgba(255,255,255,.68),rgba(255,255,255,.34));border-color:rgba(255,255,255,.78);box-shadow:inset 0 1px 0 rgba(255,255,255,.76),0 8px 22px rgba(35,41,54,.09),0 2px 4px rgba(35,41,54,.05)}
.control:not(:disabled):active,.btn:not(:disabled):active{background:linear-gradient(165deg,rgba(255,255,255,.44),rgba(255,255,255,.24));box-shadow:inset 0 2px 4px rgba(59,69,86,.12),0 2px 6px rgba(35,41,54,.05);transform:translateY(0.5px)}
.selectwrap{min-width:0;position:relative}.selectwrap select{display:none}
.glass-select{display:flex;align-items:center;justify-content:space-between;gap:8px;text-align:left}
.select-value{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0}
.chevron{width:7px;height:7px;flex:0 0 7px;border:solid #555b66;border-width:0 1.5px 1.5px 0;transform:translateY(-2px) rotate(45deg);margin-right:4px;transition:transform .15s}
.glass-select[aria-expanded=true] .chevron{transform:translateY(2px) rotate(225deg)}
.glass-select[aria-expanded=true]{border-color:rgba(145,25,26,.30);background:linear-gradient(165deg,rgba(255,255,255,.74),rgba(255,255,255,.38));box-shadow:inset 0 1px 0 rgba(255,255,255,.78),0 0 0 3px rgba(145,25,26,.07),0 10px 24px rgba(35,41,54,.09)}
.period{display:grid;grid-template-columns:94px minmax(0,1fr);gap:6px}
.folder{display:flex;gap:6px;min-width:0;align-items:center}.folder input{flex:1;width:0;text-overflow:ellipsis}.folder .btn{width:36px;flex:0 0 36px;padding:0}
.btn{display:inline-flex;align-items:center;justify-content:center;gap:7px;min-height:35px;padding:0 13px;font-weight:560;white-space:nowrap}
.btn .icon{width:16px;height:16px}
.small{min-height:28px;font-size:11px;padding:0 10px}.small .icon{width:13px;height:13px}
.primary{color:#fff;font-weight:620;background:linear-gradient(165deg,#a9363b,#91191a 68%,#7f1518);border-color:rgba(255,255,255,.38);box-shadow:inset 0 1px 0 rgba(255,255,255,.30),inset 0 -1px 2px rgba(76,8,14,.24),0 10px 24px rgba(145,25,26,.22),0 2px 6px rgba(28,33,44,.10)}
.primary .icon{color:#fff;fill:#fff;stroke:none}
.primary:hover:not(:disabled){background:linear-gradient(165deg,#b03a40,#992023 68%,#87171a);border-color:rgba(255,255,255,.42);box-shadow:inset 0 1px 0 rgba(255,255,255,.36),0 12px 26px rgba(145,25,26,.26),0 2px 6px rgba(28,33,44,.10)}
.primary:not(:disabled):active{background:linear-gradient(165deg,#992b31,#86171b 72%,#741317);box-shadow:inset 0 2px 4px rgba(76,8,14,.26),0 4px 10px rgba(145,25,26,.16)}
.mapping{justify-content:space-between;gap:7px;margin-top:12px;color:var(--muted);font-size:10.5px}.mapping span{overflow-wrap:anywhere;min-width:0}
.rule{height:1px;background:linear-gradient(90deg,rgba(255,255,255,.08),rgba(255,255,255,.68),rgba(255,255,255,.08));margin:14px 0;flex:none}
.settings-bottom{margin-top:auto}
.notice{display:flex;align-items:flex-start;gap:7px;font-size:11px;line-height:1.4;color:var(--muted)}.notice .icon{width:14px;height:14px}
.progress{height:4px;border-radius:99px;background:rgba(90,104,126,.14);overflow:hidden;margin-top:11px;box-shadow:inset 0 1px 0 rgba(255,255,255,.38)}
.progress span{height:100%;display:block;width:0;background:linear-gradient(90deg,#a9363b,#91191a);border-radius:99px;transition:width .2s}
.progress[data-state=RUNNING] span{width:35%;animation:slide 1.5s ease-in-out infinite}
.progress[data-state=COMPLETED] span{width:100%;background:linear-gradient(90deg,#429f73,#2f865c)}
@keyframes slide{from{transform:translateX(-100%)}to{transform:translateX(390%)}}
.statusline{margin-top:7px;font-size:11px;color:var(--muted);line-height:1.4;min-height:15px;overflow-wrap:anywhere}.statusline[data-state=FAILED]{color:var(--red)}.statusline[data-state=COMPLETED]{color:var(--green)}
.overview{padding:18px 20px 15px}
.headline{margin:0 0 19px}.headline h1{font-size:clamp(24px,2.5vw,32px);font-weight:650;letter-spacing:-.047em;line-height:1.15;margin:0;text-shadow:0 1px 0 rgba(255,255,255,.40)}
.subtitle{font-size:12px;color:var(--muted);margin:6px 0 0}
.overview-kicker{font-size:11px;font-weight:600;color:var(--muted);margin:0 0 12px;letter-spacing:.015em}
.metrics{display:grid;grid-template-columns:minmax(0,.8fr) minmax(0,.9fr) minmax(0,1.4fr);gap:0;margin:0 0 17px}
.metric{min-width:0;padding:0 13px;border-left:1px solid rgba(255,255,255,.42);display:flex;align-items:flex-start;gap:8px}.metric:first-child{padding-left:0;border:0}.metric:last-child{padding-right:0}
.metric .icon{width:17px;height:17px;margin-top:1px;color:#515968}
.metric-text{min-width:0}.metric-label{font-size:11px;color:var(--muted);line-height:1.3}.metric-value{font-size:clamp(20px,2.5vw,31px);line-height:1.24;font-weight:560;letter-spacing:-.055em;margin-top:7px;font-variant-numeric:tabular-nums;overflow-wrap:anywhere}.metric:last-child .metric-value{font-size:clamp(18px,2.3vw,29px)}
.break-title{font-size:15px;margin:0 0 12px}
.account-table{display:grid;gap:8px;font-variant-numeric:tabular-nums}
.account-row,.account-header{display:grid;grid-template-columns:.92fr .76fr 1.05fr repeat(3,.9fr);align-items:center;gap:8px;padding:0 13px;min-width:0}
.account-header{font-size:11px;font-weight:550;color:var(--muted);padding-bottom:3px}
.account-row{min-height:38px;padding-top:7px;padding-bottom:7px;background:linear-gradient(165deg,rgba(255,255,255,.44),rgba(255,255,255,.24));border:1px solid rgba(255,255,255,.56);border-radius:16px;box-shadow:inset 0 1px 0 rgba(255,255,255,.58),0 8px 20px rgba(35,41,54,.05)}
.account-row>span,.account-header>span{min-width:0;text-align:right;overflow-wrap:anywhere}.account-row>span:first-child,.account-header>span:first-child{text-align:left}.account-row>span:first-child{font-weight:600}
.green{color:var(--green)}.orange{color:var(--orange)}.red{color:var(--red)}.warning{margin-top:13px;font-size:11px;color:var(--muted);line-height:1.4;overflow-wrap:anywhere}
.logcard{display:flex;flex-direction:column;min-height:0;flex:1 0 146px;overflow:hidden;padding:13px 14px}
.loghead{flex:none;justify-content:space-between;gap:10px;margin-bottom:8px}.loghead .section-title{margin:0;font-size:14px}.loghead .btn{min-height:30px;font-size:11.5px}
.toast{font-size:11px;color:var(--green);margin-right:8px}
.log{flex:1 1 0;height:0;min-height:0;margin:0;padding:11px 12px;overflow-y:auto;overflow-x:hidden;overscroll-behavior:contain;white-space:pre-wrap;overflow-wrap:anywhere;font:11.5px/1.55 ui-monospace,"SF Mono","Cascadia Code",Consolas,monospace;color:#2d3440;background:linear-gradient(165deg,rgba(255,255,255,.50),rgba(255,255,255,.28));border:1px solid rgba(255,255,255,.58);border-radius:18px;box-shadow:inset 0 1px 0 rgba(255,255,255,.68),0 6px 18px rgba(35,41,54,.05);user-select:text;scrollbar-width:thin;scrollbar-color:#7b849800 transparent}
.log:hover,.log:focus-within{scrollbar-color:#7b849899 transparent}.log::-webkit-scrollbar{width:8px}.log::-webkit-scrollbar-thumb{background:#7b849899;border:2px solid transparent;background-clip:padding-box;border-radius:999px}
.footer{flex:none;font-size:10px;color:var(--muted);padding-left:3px}
.glass-menu{position:fixed;z-index:1000;overflow:auto;overscroll-behavior:contain;scrollbar-width:thin;scrollbar-color:#8a91a86b transparent;padding:5px;border:1px solid rgba(255,255,255,.68);border-radius:18px;background:linear-gradient(165deg,rgba(250,250,252,.82),rgba(237,240,246,.54));backdrop-filter:blur(28px) saturate(150%);-webkit-backdrop-filter:blur(28px) saturate(150%);box-shadow:inset 0 1px 0 rgba(255,255,255,.70),0 18px 40px rgba(34,41,55,.18),0 4px 12px rgba(34,41,55,.08);animation:menu-in .13s ease-out;outline:none}
.glass-menu[hidden]{display:none}
@keyframes menu-in{from{opacity:0;transform:translateY(4px) scale(.985)}to{opacity:1;transform:translateY(0) scale(1)}}
.glass-option{display:flex;align-items:center;justify-content:space-between;gap:10px;min-height:31px;padding:6px 10px;border:1px solid transparent;border-radius:12px;cursor:pointer;line-height:1.3;white-space:normal;color:#24262d;user-select:none}
.glass-option[data-active=true]{background:linear-gradient(165deg,rgba(255,255,255,.70),rgba(255,255,255,.36));border-color:rgba(255,255,255,.74);box-shadow:inset 0 1px 0 rgba(255,255,255,.72),0 4px 10px rgba(35,41,54,.06)}
.glass-option[aria-selected=true]{color:#91191a;font-weight:600}.glass-option .check{flex:0 0 12px;width:12px;height:7px;transform:rotate(-45deg);border:solid currentColor;border-width:0 0 1.8px 1.8px;visibility:hidden;margin-right:2px;margin-top:-3px}.glass-option[aria-selected=true] .check{visibility:visible}
.dialog{border:1px solid rgba(255,255,255,.66);border-radius:22px;padding:23px;max-width:min(460px,90vw);background:linear-gradient(165deg,rgba(248,249,252,.82),rgba(234,237,244,.62));color:#1d1d1f;backdrop-filter:blur(28px) saturate(150%);-webkit-backdrop-filter:blur(28px) saturate(150%);box-shadow:inset 0 1px 0 rgba(255,255,255,.70),0 24px 60px rgba(38,47,63,.24)}
.dialog::backdrop{background:rgba(58,63,78,.18);backdrop-filter:blur(6px)}.dialog h2{margin:0 0 10px;font-size:18px}.dialog p{white-space:pre-wrap;overflow-wrap:anywhere;line-height:1.5}.dialog .btn{float:right}
@media(max-width:1000px){.shell{padding:12px 14px 9px;gap:10px}.columns{gap:13px;grid-template-columns:minmax(255px,34%) minmax(0,1fr)}.settings,.overview{padding-left:14px;padding-right:14px}.metric{padding:0 8px;gap:5px}.metric .icon{display:none}.account-row,.account-header{padding-left:9px;padding-right:9px;gap:5px}.workspace{font-size:10px}.toolbar{gap:5px}.toolbar .btn{padding:0 10px}}
@media(max-height:740px){.shell{padding-top:10px;gap:9px}.brandbar{min-height:42px;padding-bottom:4px}.logo{width:31px;height:31px}.settings{padding-top:12px;padding-bottom:10px}.section-title{margin-bottom:10px}.fields{gap:7px}.field{gap:3px}.control{height:31px}.folder .btn{min-height:31px}.mapping{margin-top:7px}.rule{margin:9px 0}.notice{font-size:10.5px}.progress{margin-top:7px}.statusline{margin-top:4px}.overview{padding-top:12px}.headline{margin-bottom:14px}.metrics{margin-bottom:12px}.metric-value{margin-top:4px}.account-row{min-height:32px;padding-top:5px;padding-bottom:5px}.account-table{gap:7px}.warning{margin-top:8px}.logcard{flex-basis:114px;padding:9px 12px}}
@media(max-height:650px){.shell{padding-top:7px;gap:7px}.brandbar{min-height:37px;padding-bottom:2px}.logo{width:27px;height:27px}.toolbar .btn,.toolbar .pill{min-height:29px;height:29px}.settings{padding-top:10px;padding-bottom:8px}.fields{gap:5px}.field{gap:2px}.control{height:29px}.folder .btn{min-height:29px}.mapping{margin-top:5px}.section-title{margin-bottom:8px}.rule{margin:7px 0}.notice{font-size:10px}.statusline{font-size:10px}.headline{margin-bottom:11px}.logcard{flex-basis:96px}.account-table{gap:6px}.account-row{min-height:28px}.overview-kicker{margin-bottom:8px}}
@media(max-width:700px){.brand-divider,.workspace{display:none}.brand-name{font-size:14px}.toolbar{gap:3px;padding:4px}.toolbar .btn{font-size:11px;padding:0 6px}.toolbar .pill{font-size:11px;padding:0 7px}.columns{grid-template-columns:minmax(190px,43%) minmax(0,1fr);gap:8px}.settings{padding-left:10px;padding-right:10px}.metrics{grid-template-columns:1fr 1fr;row-gap:9px}.metric:last-child{grid-column:1/-1;border:0;padding:0}.account-row,.account-header{gap:3px;padding-left:4px;padding-right:4px;font-size:10px}.mapping{flex-wrap:wrap}}
@media(prefers-reduced-motion:reduce){*,*::before,*::after{animation-duration:.01ms!important;transition-duration:.01ms!important}.progress[data-state=RUNNING] span{width:100%;opacity:.65}}
@media(forced-colors:active){body::before,body::after{display:none}.shell,.settings,.overview,.logcard,.toolbar,.account-row,.control,.btn,.pill,.glass-menu,.glass-option[data-active=true]{background:Canvas;color:CanvasText;border:1px solid ButtonText;box-shadow:none;backdrop-filter:none}.primary .icon{color:ButtonText;fill:ButtonText}.dot{background:ButtonText}.green,.orange,.red{color:CanvasText}}

</style></head><body>
<!-- Inline line icons; no CDN or external assets. -->
<svg xmlns="http://www.w3.org/2000/svg" width="0" height="0" style="position:absolute" aria-hidden="true"><defs>
<symbol id="sliders" viewBox="0 0 24 24"><path d="M3 5h18M3 12h18M3 19h18"/><circle cx="8" cy="5" r="2" fill="#e8e9f0"/><circle cx="16" cy="12" r="2" fill="#e8e9f0"/><circle cx="10" cy="19" r="2" fill="#e8e9f0"/></symbol>
<symbol id="layers" viewBox="0 0 24 24"><path d="m12 3 10 5-10 5L2 8l10-5Zm-10 9 10 5 10-5M2 16l10 5 10-5"/></symbol>
<symbol id="calendar" viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M7 3v4m10-4v4M3 10h18"/></symbol>
<symbol id="globe" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><ellipse cx="12" cy="12" rx="4" ry="10"/><path d="M2 12h20"/></symbol>
<symbol id="link" viewBox="0 0 24 24"><path d="m10 13 4-4m-5 7-2 2a4 4 0 0 1-6-6l5-5a4 4 0 0 1 6 0m3 1 2-2a4 4 0 0 1 6 6l-5 5a4 4 0 0 1-6 0" transform="translate(0 0) scale(.95)"/></symbol>
<symbol id="folder" viewBox="0 0 24 24"><path d="M3 5h7l2 3h9v12H3z"/></symbol>
<symbol id="chart" viewBox="0 0 24 24"><path d="M3 14h4v7H3zM10 9h4v12h-4zM17 3h4v18h-4z"/></symbol>
<symbol id="file" viewBox="0 0 24 24"><path d="M5 3h10l5 5v13H5zM14 3v6h6"/></symbol>
<symbol id="database" viewBox="0 0 24 24"><ellipse cx="12" cy="5" rx="9" ry="3"/><path d="M3 5v14c0 4 18 4 18 0V5M3 12c0 4 18 4 18 0"/></symbol>
<symbol id="coins" viewBox="0 0 24 24"><ellipse cx="8" cy="11" rx="6" ry="3"/><path d="M2 11v8c0 4 12 4 12 0v-8M2 15c0 4 12 4 12 0M10 8V5c0-4 12-4 12 0v9c0 2-4 4-8 3M10 5c0 4 12 4 12 0M14 10c4 1 8 0 8-2"/></symbol>
<symbol id="users" viewBox="0 0 24 24"><circle cx="9" cy="7" r="4"/><path d="M2 21v-3a6 6 0 0 1 6-6h2a6 6 0 0 1 6 6v3zM17 3a4 4 0 0 1 0 8m1 3a5 5 0 0 1 4 5v2h-4"/></symbol>
<symbol id="info" viewBox="0 0 24 24"><circle cx="12" cy="12" r="10"/><path d="M12 11v6m0-10h.01"/></symbol>
<symbol id="play" viewBox="0 0 24 24"><path d="M5 3l16 9L5 21z"/></symbol>
<symbol id="terminal" viewBox="0 0 24 24"><path d="m3 5 8 7-8 7m11 0h7"/></symbol>
<symbol id="copy-icon" viewBox="0 0 24 24"><rect x="8" y="8" width="12" height="13" rx="2"/><path d="M16 8V3H3v13h5"/></symbol>
<symbol id="refresh" viewBox="0 0 24 24"><path d="M20 8a8 8 0 1 0 0 8M20 2v6h-6"/></symbol>
</defs></svg>
<main class="shell"><header class="brandbar"><div class="brand"><img class="logo" alt="Redwalking logo" src="__LOGO__"><span class="brand-divider" aria-hidden="true"></span><div><div class="brand-name">Redwalking</div><div class="workspace">Internal analytics / QA workspace</div></div></div><div class="toolbar" role="group" aria-label="Report actions"><div class="pill" id="state" data-state="READY" role="status"><span class="dot"></span><span id="stateLabel">Ready</span></div><button class="btn primary" id="run" type="submit" form="reportForm" disabled><svg class="icon"><use href="#play"/></svg><span id="runLabel">Generate QA Reports</span></button><button class="btn" id="open" type="button" disabled><svg class="icon"><use href="#folder"/></svg>Open Folder</button></div></header>
<div class="columns"><section class="glass settings"><h2 class="section-title"><svg class="icon"><use href="#sliders"/></svg>Report Settings</h2>
<form id="reportForm"><div class="fields">
<div class="field"><label for="account" class="field-label"><svg class="icon"><use href="#layers"/></svg>Account</label><div class="selectwrap"><select class="control" id="account" disabled></select></div></div>
<div class="field"><label for="year" class="field-label"><svg class="icon"><use href="#calendar"/></svg>Period</label><div class="period"><div class="selectwrap"><select class="control" id="year" aria-label="Year" disabled></select></div><div class="selectwrap"><select class="control" id="month" aria-label="Month" disabled></select></div></div></div>
<div class="field"><label for="geo" class="field-label"><svg class="icon"><use href="#globe"/></svg>Country</label><div class="selectwrap"><select class="control" id="geo" disabled></select></div></div>
<div class="field"><label for="domain" class="field-label"><svg class="icon"><use href="#link"/></svg>Domain</label><div class="selectwrap"><select class="control" id="domain" disabled></select></div></div>
<div class="field"><label for="parent" class="field-label"><svg class="icon"><use href="#folder"/></svg>Output folder</label><div class="folder"><input class="control" id="parent" placeholder="Select folder…" required disabled><button class="btn" id="browse" type="button" title="Browse for output folder" aria-label="Browse for output folder" disabled><svg class="icon"><use href="#folder"/></svg></button></div></div>
</div><div class="mapping"><span id="mapping">Loading domains…</span><button class="btn small" id="reload" type="button" disabled><svg class="icon"><use href="#refresh"/></svg>Reload domains</button></div></form>
<div class="settings-bottom"><div class="rule"></div><div class="notice"><svg class="icon"><use href="#info"/></svg><span>Read-only extraction · QA drafts, manager approval required.</span></div><div class="progress" id="progress" data-state="READY" role="progressbar" aria-label="Report generation progress"><span></span></div><div class="statusline" id="status" role="status">Connecting to local report engine…</div></div></section>
<section class="glass overview" aria-label="Run overview"><div class="headline"><h1>Monthly QA Reports</h1><p class="subtitle">LosPollos · Quality assurance workspace</p></div><h2 class="overview-kicker">Run Overview</h2><div class="metrics"><div class="metric"><svg class="icon"><use href="#file"/></svg><div class="metric-text"><div class="metric-label">Report Pairs (incl. merged)</div><div class="metric-value" id="pairs">—</div></div></div><div class="metric"><svg class="icon"><use href="#database"/></svg><div class="metric-text"><div class="metric-label">Eligible Source Rows</div><div class="metric-value" id="sources">—</div></div></div><div class="metric"><svg class="icon"><use href="#coins"/></svg><div class="metric-text"><div class="metric-label">Eligible Commission (EUR)</div><div class="metric-value" id="commission">—</div></div></div></div><div class="rule"></div><h3 class="section-title break-title"><svg class="icon"><use href="#users"/></svg>Account Breakdown</h3>
<div class="account-table" role="table" aria-label="Account breakdown"><div class="account-header" role="row"><span role="columnheader">Account</span><span role="columnheader">Pairs</span><span role="columnheader">Rows</span><span role="columnheader" class="green">+20%</span><span role="columnheader" class="orange">+5%</span><span role="columnheader" class="red">−20%</span></div><div id="FJF" class="account-row" role="row"><span role="rowheader">FJF</span><span role="cell">—</span><span role="cell">—</span><span role="cell" class="green">—</span><span role="cell" class="orange">—</span><span role="cell" class="red">—</span></div><div id="LIA" class="account-row" role="row"><span role="rowheader">LIA</span><span role="cell">—</span><span role="cell">—</span><span role="cell" class="green">—</span><span role="cell" class="orange">—</span><span role="cell" class="red">—</span></div><div id="JZL" class="account-row" role="row"><span role="rowheader">JZL</span><span role="cell">—</span><span role="cell">—</span><span role="cell" class="green">—</span><span role="cell" class="orange">—</span><span role="cell" class="red">—</span></div></div><div class="warning" id="warning">No reports generated in this session.</div></section></div>
<section class="glass logcard"><div class="loghead"><h2 class="section-title"><svg class="icon"><use href="#terminal"/></svg>Execution Log</h2><div><span class="toast" id="copyFeedback" role="status"></span><button type="button" id="copy" class="btn"><svg class="icon"><use href="#copy-icon"/></svg>Copy Log</button></div></div><pre class="log" id="log" tabindex="0" aria-label="Execution log"></pre></section><div class="footer">Rules: report_rules.py · QA outputs require manager approval.</div></main>
<dialog class="dialog" id="errorDialog"><h2 id="errorTitle"></h2><p id="errorText"></p><form method="dialog"><button class="btn" autofocus>OK</button></form></dialog>
<script>
const $=id=>document.getElementById(id);let busy=false,mappingOk=false,canOpen=false,pending=false,connected=false,polling=false;

// Keep the original selects as the authoritative values for the Python bridge.
const glassSelects=new Map();let openSelect=null;
const menu=document.createElement('div');menu.className='glass-menu';menu.id='glass-options';menu.setAttribute('role','listbox');menu.hidden=true;document.body.append(menu);
function closeSelect(refocus=false){if(!openSelect)return;const item=openSelect;openSelect=null;item.button.setAttribute('aria-expanded','false');item.button.removeAttribute('aria-activedescendant');menu.hidden=true;menu.replaceChildren();if(refocus&&!item.button.disabled)item.button.focus({preventScroll:true});}
function itemMenuWidth(id){return id==='domain'?285:205;}
function positionMenu(){if(!openSelect)return;const r=openSelect.button.getBoundingClientRect(),gap=6,pad=9,w=Math.min(Math.max(r.width,itemMenuWidth(openSelect.select.id)),window.innerWidth-2*pad);const below=window.innerHeight-r.bottom-gap-pad,above=r.top-gap-pad;const flip=below<Math.min(210,menu.scrollHeight)&&above>below;const max=Math.max(60,Math.min(300,flip?above:below));menu.style.width=w+'px';menu.style.maxHeight=max+'px';menu.style.left=Math.max(pad,Math.min(r.left,window.innerWidth-w-pad))+'px';menu.style.top=(flip?Math.max(pad,r.top-gap-menu.offsetHeight):r.bottom+gap)+'px';}
function setActive(index,scroll=true){if(!openSelect)return;const item=openSelect,n=item.select.options.length;if(!n)return;item.active=Math.max(0,Math.min(n-1,index));Array.from(menu.children).forEach((el,i)=>el.dataset.active=String(i===item.active));const el=menu.children[item.active];item.button.setAttribute('aria-activedescendant',el.id);if(scroll)el.scrollIntoView({block:'nearest'});}
function choose(index){if(!openSelect)return;const item=openSelect;if(item.select.disabled||!item.select.options[index]){closeSelect();return;}const previous=item.select.value;item.select.selectedIndex=index;refreshGlassSelect(item.select.id);if(previous!==item.select.value){item.select.dispatchEvent(new Event('input',{bubbles:true}));item.select.dispatchEvent(new Event('change',{bubbles:true}));}closeSelect(true);}
function showSelect(item){if(item.select.disabled||!item.select.options.length)return;closeSelect();openSelect=item;item.query='';item.lastKey=0;item.button.setAttribute('aria-expanded','true');menu.setAttribute('aria-label',item.label);menu.replaceChildren(...Array.from(item.select.options,(opt,i)=>{const el=document.createElement('div');el.className='glass-option';el.id='glass-option-'+item.select.id+'-'+i;el.setAttribute('role','option');el.setAttribute('aria-selected',String(opt.selected));const text=document.createElement('span');text.textContent=opt.text;const check=document.createElement('span');check.className='check';check.setAttribute('aria-hidden','true');el.append(text,check);el.addEventListener('pointermove',()=>{if(openSelect===item&&item.active!==i)setActive(i,false);});el.addEventListener('pointerdown',e=>{e.preventDefault();});el.addEventListener('click',()=>choose(i));return el;}));menu.hidden=false;menu.scrollTop=0;positionMenu();setActive(Math.max(0,item.select.selectedIndex));}
function refreshGlassSelect(id){const item=glassSelects.get(id);if(!item)return;item.value.textContent=item.select.selectedOptions[0]?.text||'Select…';item.button.title=item.value.textContent;item.button.disabled=item.select.disabled;if(item.button.disabled&&openSelect===item)closeSelect();}
function setupGlassSelect(id){const select=$(id),label=select.getAttribute('aria-label')||document.querySelector('label[for="'+id+'"]')?.textContent.trim()||id;const button=document.createElement('button');button.type='button';button.className='control glass-select';button.id=id+'-glass';button.setAttribute('role','combobox');button.setAttribute('aria-haspopup','listbox');button.setAttribute('aria-expanded','false');button.setAttribute('aria-controls',menu.id);button.setAttribute('aria-label',label);const value=document.createElement('span');value.className='select-value';const arrow=document.createElement('span');arrow.className='chevron';arrow.setAttribute('aria-hidden','true');button.append(value,arrow);select.parentElement.append(button);select.tabIndex=-1;select.setAttribute('aria-hidden','true');const oldLabel=document.querySelector('label[for="'+id+'"]');if(oldLabel)oldLabel.htmlFor=button.id;const item={select,button,value,label,active:0,query:'',lastKey:0};glassSelects.set(id,item);refreshGlassSelect(id);button.addEventListener('click',()=>{if(openSelect===item)closeSelect(true);else showSelect(item);});button.addEventListener('blur',e=>{if(openSelect===item&&e.relatedTarget&&!menu.contains(e.relatedTarget))closeSelect();});button.addEventListener('keydown',e=>{const key=e.key,wasOpen=openSelect===item;if(key==='Tab'){if(wasOpen)closeSelect();return;}if(key==='Escape'){if(wasOpen){e.preventDefault();e.stopPropagation();closeSelect(true);}return;}if(['ArrowDown','ArrowUp','Home','End','PageDown','PageUp','Enter',' '].includes(key)){e.preventDefault();if(!wasOpen){showSelect(item);if(key==='Home')setActive(0);if(key==='End')setActive(select.options.length-1);return;}if(key==='Enter'||key===' '){choose(item.active);return;}const next=key==='Home'?0:key==='End'?select.options.length-1:item.active+({ArrowDown:1,ArrowUp:-1,PageDown:8,PageUp:-8}[key]||0);setActive(next);return;}if(key.length===1&&!e.ctrlKey&&!e.altKey&&!e.metaKey){e.preventDefault();if(!wasOpen)showSelect(item);if(openSelect!==item)return;const now=performance.now();item.query=(now-item.lastKey>700?'':item.query)+key.toLocaleLowerCase();item.lastKey=now;const opts=Array.from(select.options);let match=opts.findIndex(o=>o.text.toLocaleLowerCase().startsWith(item.query));if(match<0){item.query=key.toLocaleLowerCase();match=opts.findIndex(o=>o.text.toLocaleLowerCase().startsWith(item.query));}if(match>=0)setActive(match);}});}
for(const id of ['account','year','month','geo','domain'])setupGlassSelect(id);
document.addEventListener('pointerdown',e=>{if(openSelect&&!menu.contains(e.target)&&!openSelect.button.contains(e.target))closeSelect();},true);
window.addEventListener('resize',()=>{if(openSelect)positionMenu();});window.addEventListener('scroll',e=>{if(openSelect&&!menu.contains(e.target))positionMenu();},true);
// V15: no wallpaper sampling, WebGL bevels or pointer glints.

function showError(title,message){closeSelect();$('errorTitle').textContent=title;$('errorText').textContent=message;const d=$('errorDialog');if(d.showModal){if(!d.open)d.showModal();}else alert(title+'\n'+message);}
function fill(id,values,selected){const e=$(id);e.replaceChildren(...values.map(v=>new Option(v,v)));if(values.includes(selected))e.value=selected;if(openSelect?.select===e)closeSelect();refreshGlassSelect(id);}
function mapping(data){const selected=$('domain').value;fill('domain',data.domains,selected);mappingOk=data.mapping_ok;$('mapping').textContent=data.mapping_label;$('mapping').style.color=mappingOk?'':'var(--red)';sync();}
function sync(){const lock=!connected||busy||pending;for(const id of ['account','year','month','geo','domain','parent','browse','reload'])$(id).disabled=lock;for(const id of glassSelects.keys())refreshGlassSelect(id);$('run').disabled=lock||!mappingOk;$('open').disabled=lock||!canOpen;$('runLabel').textContent=busy?'Generating…':'Generate QA Reports';}
function render(s){busy=s.busy;mappingOk=s.mapping_ok;canOpen=s.can_open;const state=s.state;$('state').dataset.state=state;$('stateLabel').textContent=({READY:'Ready',RUNNING:'Running',COMPLETED:'Completed',FAILED:'Failed'})[state]||state;$('progress').dataset.state=state;if(state==='RUNNING')$('progress').removeAttribute('aria-valuenow');else $('progress').setAttribute('aria-valuenow',state==='COMPLETED'?'100':'0');$('status').dataset.state=state;$('status').textContent=s.status;$('warning').textContent=s.warning;for(const [key,value] of Object.entries(s.metrics))$(key).textContent=value;for(const [key,values] of Object.entries(s.summary))values.forEach((v,i)=>$(key).children[i+1].textContent=v);const log=$('log');const follow=log.scrollHeight-log.scrollTop-log.clientHeight<30;if(s.clear_log)log.textContent='';if(s.log)log.append(document.createTextNode(s.log));if(follow||s.clear_log)log.scrollTop=log.scrollHeight;sync();if(s.error)showError('Report generation failed',s.error);}
async function tick(){if(!connected||polling||pending)return;polling=true;try{render(await window.pywebview.api.poll());}catch(e){$('status').textContent='Local connection error: '+String(e);}finally{polling=false;}}
async function action(fn){if(pending||!connected)return;pending=true;sync();try{while(polling)await new Promise(r=>setTimeout(r,20));await fn();}catch(e){showError('Application error',String(e));}finally{pending=false;sync();await tick();}}
$('reportForm').addEventListener('submit',e=>{e.preventDefault();if(busy||!mappingOk||pending)return;const settings=Object.fromEntries(['account','year','month','geo','domain','parent'].map(id=>[id,$(id).value]));action(async()=>{const r=await window.pywebview.api.start(settings);if(r.domains)mapping(r);if(!r.ok)showError('Check settings',r.error);else{busy=true;canOpen=false;sync();}});});
$('reload').onclick=()=>action(async()=>{const r=await window.pywebview.api.reload_domains();if(r.domains)mapping(r);if(!r.ok)showError('Domain mapping',r.error);});
$('browse').onclick=()=>action(async()=>{const r=await window.pywebview.api.browse($('parent').value);if(!r.ok)showError('Cannot browse folders',r.error);else if(r.path)$('parent').value=r.path;});
$('open').onclick=()=>action(async()=>{const r=await window.pywebview.api.open_output();if(!r.ok)showError('Cannot open folder',r.error);});
$('copy').onclick=async()=>{const value=$('log').textContent;const button=$('copy');if(button.disabled)return;button.disabled=true;try{let copied=false;let nativeError='';if(connected){try{const r=await window.pywebview.api.copy_log(value);copied=r.ok;nativeError=r.error||'';}catch(e){nativeError=String(e);}}if(!copied){try{if(navigator.clipboard&&window.isSecureContext){try{await navigator.clipboard.writeText(value);}catch(e){copyFallback(value);}}else copyFallback(value);copied=true;}catch(e){throw new Error(nativeError||String(e));}}$('copyFeedback').textContent='Copied';setTimeout(()=>$('copyFeedback').textContent='',1800);}catch(e){showError('Cannot copy log',String(e)+'\n\nSelect the log text and press Ctrl+C (or Cmd+C).');}finally{button.disabled=false;}};
function copyFallback(value){const t=document.createElement('textarea');t.value=value;t.style.cssText='position:fixed;left:-10000px;top:0';document.body.append(t);t.select();let ok;try{ok=document.execCommand('copy');}finally{t.remove();}if(!ok)throw new Error('Clipboard unavailable');}
window.addEventListener('pywebviewready',async()=>{if(connected)return;try{const d=await window.pywebview.api.initialize();fill('account',d.accounts,d.accounts[0]);fill('month',d.months,d.month);fill('geo',d.countries,d.countries[0]);fill('year',d.years,String(d.year));$('parent').value=d.parent;connected=true;mapping(d);await tick();setInterval(tick,180);}catch(e){$('status').textContent='Initialization failed';showError('Cannot initialize',String(e));}});
</script></body></html>'''

# The original supplied JPEG is embedded without redrawing or recolouring it.
LOGO_DATA = "data:image/jpeg;base64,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"

def make_html():
    return HTML.replace('__LOGO__', LOGO_DATA)


def main():
    try:
        import webview
    except ImportError:
        raise SystemExit('Install pywebview first: python -m pip install pywebview')
    api = ReportAPI()
    # Keep native titlebar and resize controls for reliable desktop behaviour.
    # Use Edge WebView2 on Windows, avoiding the legacy MSHTML renderer.
    window = webview.create_window('Redwalking | Monthly QA Reports', html=make_html(),
                                   js_api=api, width=1240, height=850,
                                   min_size=(860, 620), text_select=True,
                                   background_color='#d8dde5')
    api._window = window
    window.events.closing += api._on_close
    webview.start(gui='edgechromium' if sys.platform == 'win32' else None, debug=False)


if __name__ == '__main__':
    main()
