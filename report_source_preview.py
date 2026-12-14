"""Read-only source KPI and provisional eligibility preview; no final ROI rules.
Place alongside mongo_connection.py and report_inventory.py.
"""
import argparse
import csv
import json
from collections import defaultdict
from decimal import Decimal
from pathlib import Path
from report_inventory import COLLECTION, EXCLUSIONS, month_index

COUNT_FIELDS = {'API Accepted': 'apiAcceptanceCnt', 'API Rejected': 'apiRejectionsCnt',
                'Unique Views': 'clicksCnt', 'SOI': 'newUsersCnt', 'DOI': 'verifiedEmailsCnt',
                'Unique Buyers': 'uniqueBuyers'}
MONEY_FIELDS = {'Gross Unique Sales': 'uniqueSales', 'Gross Tail Sales': 'tailSales',
                'Gross Total Sales': 'gross', 'Net Total Sales': 'grossNoVat',
                'Ad Revenues': 'monetizationIncomeMoneyParts', 'Total Commission': 'newUsersNet'}
DIMENSIONS = ['indirectAccountId', 'country', 'siteId', 'trackingSourcePath', 'dayIndex', 'dayString']
PROJECTION = {k: 1 for k in DIMENSIONS + list(COUNT_FIELDS.values()) + list(MONEY_FIELDS.values())}
PROJECTION['_id'] = 0
MAX_DOCUMENTS = 100_000  # Per account; exceed => abort, never silently truncate.
MAX_TIME_MS = 60_000


def number(doc, field, count=False):
    # Only known reporting metrics default to zero if absent; explicit null is invalid.
    raw = doc.get(field, 0)
    if isinstance(raw, bool) or not isinstance(raw, (int, float, Decimal)):
        raise ValueError(f'Invalid numeric field {field}: {raw!r}')
    value = Decimal(str(raw))
    if not value.is_finite() or (count and (value < 0 or value != value.to_integral_value())):
        raise ValueError(f'Invalid numeric field {field}: {raw!r}')
    return int(value) if count else value


def ratio(a, b):
    return Decimal(a) / Decimal(b) if b else None


def source_row(doc, account, year, month, min_soi, min_commission):
    if doc.get('indirectAccountId') != account or doc.get('dayIndex') != month_index(year, month):
        raise ValueError('Unexpected account or date in document')
    if 'dayString' in doc and doc['dayString'] != f'{year:04d}{month:02d}':
        raise ValueError('Unexpected dayString in document')
    for field in ('country', 'siteId', 'trackingSourcePath'):
        if not isinstance(doc.get(field), str) or not doc[field].strip():
            raise ValueError(f'Missing or invalid dimension: {field}')
    row = {'Account': account, 'GEO': doc['country'], 'Site ID': doc['siteId'],
           'Active Source': doc['trackingSourcePath']}
    row.update({k: number(doc, f, count=True) for k, f in COUNT_FIELDS.items()})
    row.update({k: number(doc, f) / 1000 for k, f in MONEY_FIELDS.items()})
    row['API Calls'] = row['API Accepted'] + row['API Rejected']
    row['AR(API)'] = ratio(row['API Accepted'], row['API Calls'])
    row['CR(Reg)'] = ratio(row['SOI'], row['Unique Views'])
    row['CR(DOI)'] = ratio(row['DOI'], row['SOI'])
    row['CR(UB)'] = ratio(row['Unique Buyers'], row['SOI'])
    row['Total Commission Per Buyer'] = ratio(row['Total Commission'], row['Unique Buyers'])
    row['EPC(acc)'] = ratio(row['Total Commission'], row['API Accepted'])
    row['EPC(calls)'] = ratio(row['Total Commission'], row['API Calls'])
    if row['Site ID'] in EXCLUSIONS[account]:
        row['Preview Status'] = 'EXCLUDED_DOMAIN'
    elif row['SOI'] < min_soi:
        row['Preview Status'] = 'BELOW_SOI'
    elif row['Total Commission'] < min_commission:
        row['Preview Status'] = 'BELOW_COMMISSION'
    else:
        row['Preview Status'] = 'ELIGIBLE_PREVIEW'
    return row


def summarize(documents, account, year, month, min_soi=100, min_commission=Decimal('200')):
    groups = defaultdict(lambda: {'documents': 0, 'soi': 0, 'buyers_sum': 0,
                                  'commission_eur': Decimal(0), 'eligible_sources': 0,
                                  'eligible_soi': 0, 'eligible_buyers_sum': 0,
                                  'eligible_commission_eur': Decimal(0), 'negative_commission_sources': 0})
    seen = set()
    eligible = []
    for i, doc in enumerate(documents, 1):
        if i > MAX_DOCUMENTS:
            raise RuntimeError('Document safety limit exceeded; no complete output written.')
        row = source_row(doc, account, year, month, min_soi, min_commission)
        key = (row['GEO'], row['Site ID'], row['Active Source'])
        if key in seen:
            raise ValueError(f'Duplicate source key for {account}: {key!r}; investigate grain before aggregating.')
        seen.add(key)
        g = groups[key[:2]]
        g['documents'] += 1
        g['soi'] += row['SOI']
        g['buyers_sum'] += row['Unique Buyers']
        g['commission_eur'] += row['Total Commission']
        g['negative_commission_sources'] += int(row['Total Commission'] < 0)
        if row['Preview Status'] == 'ELIGIBLE_PREVIEW':
            eligible.append(row)
            g['eligible_sources'] += 1
            g['eligible_soi'] += row['SOI']
            g['eligible_buyers_sum'] += row['Unique Buyers']
            g['eligible_commission_eur'] += row['Total Commission']
    result = []
    for (geo, site), g in sorted(groups.items()):
        status = ('EXCLUDED_DOMAIN' if site in EXCLUSIONS[account] else
                  'NONEMPTY_PREVIEW' if g['eligible_sources'] else 'EMPTY_PREVIEW')
        result.append({'account': account, 'geo': geo, 'site_id': site, 'status': status, **g})
    return result, eligible


def inventory_check(rows, path, year, month, accounts):
    previous = json.loads(path.read_text(encoding='utf-8'))
    if (previous['year'], previous['month'], previous['collection']) != (year, month, COLLECTION):
        raise ValueError('Inventory period or collection does not match requested extraction')
    def key(r): return r['account'], r['geo'], r['site_id']
    old_rows = [r for r in previous['rows'] if r['account'] in accounts]
    old, new = {key(r): r for r in old_rows}, {key(r): r for r in rows}
    if len(old) != len(old_rows) or len(new) != len(rows):
        raise ValueError('Duplicate inventory keys')
    differences = []
    for k in sorted(old.keys() | new.keys()):
        if k not in old or k not in new:
            differences.append({'key': k, 'reason': 'new combination' if k not in old else 'missing combination'})
            continue
        for f in ('documents', 'soi', 'buyers_sum', 'commission_eur'):
            if Decimal(str(old[k][f])) != Decimal(str(new[k][f])):
                differences.append({'key': k, 'field': f, 'inventory': old[k][f], 'preview': new[k][f]})
        expected_status = 'EXCLUDED_DOMAIN' if new[k]['status'] == 'EXCLUDED_DOMAIN' else 'CANDIDATE'
        if old[k]['status'] != expected_status:
            differences.append({'key': k, 'field': 'domain exclusion', 'inventory': old[k]['status'], 'preview': expected_status})
    return differences


CSV_FIELDS = ['Account', 'GEO', 'Site ID', 'Active Source', 'API Calls', 'API Accepted', 'API Rejected',
              'AR(API)', 'Unique Views', 'SOI', 'CR(Reg)', 'DOI', 'CR(DOI)', 'Unique Buyers', 'CR(UB)',
              *MONEY_FIELDS, 'Total Commission Per Buyer', 'EPC(acc)', 'EPC(calls)', 'Preview Status']


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--year', required=True, type=int)
    parser.add_argument('--month', required=True, type=int, choices=range(1, 13))
    parser.add_argument('--account', choices=['ALL', *EXCLUSIONS], default='ALL')
    parser.add_argument('--min-soi', type=int, default=100)
    parser.add_argument('--min-commission', type=Decimal, default=Decimal('200'))
    parser.add_argument('--inventory', type=Path, help='Optional prior inventory JSON for consistency check')
    args = parser.parse_args()
    idx = month_index(args.year, args.month)
    if args.min_soi < 0 or not args.min_commission.is_finite() or args.min_commission < 0:
        parser.error('Thresholds must be finite and non-negative')
    accounts = list(EXCLUSIONS) if args.account == 'ALL' else [args.account]
    stem = f'{args.account}_{args.year:04d}{args.month:02d}'
    summary_path = Path(f'source_preview_{stem}.json')
    csv_path = Path(f'eligible_sources_preview_{stem}.csv')
    if summary_path.exists() or csv_path.exists():
        parser.error('Output already exists; archive or rename it before rerunning.')
    if args.inventory and not args.inventory.is_file():
        parser.error('Inventory file does not exist.')
    from mongo_connection import configure, get_db, close_connection
    from pymongo.read_preferences import ReadPreference
    all_rows, eligible = [], []
    try:
        configure(mongo_host='172.31.3.22', mongo_port=27017, mongo_db='cb-reporting')
        db = get_db()
        info = db.client.admin.command('isMaster', read_preference=ReadPreference.SECONDARY)
        if info.get('setName') != 'wiiziimaxx-reporting' or info.get('secondary') is not True:
            raise RuntimeError('Unexpected database environment; stopping.')
        for account in accounts:
            query = {'indirectAccountId': account, 'dayIndex': idx}
            cursor = (db[COLLECTION].find(query, PROJECTION).max_time_ms(MAX_TIME_MS)
                      .limit(MAX_DOCUMENTS + 1).batch_size(1000))
            try:
                rows, sources = summarize(cursor, account, args.year, args.month, args.min_soi, args.min_commission)
            finally:
                cursor.close()
            all_rows.extend(rows)
            eligible.extend(sources)
            print(f'\nACCOUNT: {account}')
            print('Documents:', sum(r['documents'] for r in rows))
            print('Candidate combinations:', sum(r['status'] != 'EXCLUDED_DOMAIN' for r in rows))
            print('Non-empty report previews:', sum(r['status'] == 'NONEMPTY_PREVIEW' for r in rows))
            print('Empty previews:', sum(r['status'] == 'EMPTY_PREVIEW' for r in rows))
            print('Eligible source rows:', len(sources))
            print('Eligible commission EUR:', sum((r['Total Commission'] for r in sources), Decimal(0)))
            print('Negative commission rows (all domains):', sum(r['negative_commission_sources'] for r in rows))
    finally:
        close_connection()
    differences = (inventory_check(all_rows, args.inventory, args.year, args.month, accounts)
                   if args.inventory else None)
    print('\nInventory differences:', len(differences) if differences is not None else 'Not checked')
    if differences:
        print('WARNING: inventory differs; review before relying on previews.')
    payload = {'year': args.year, 'month': args.month, 'dayIndex': idx, 'collection': COLLECTION,
               'min_soi_inclusive': args.min_soi, 'min_commission_eur_inclusive': args.min_commission,
               'note': 'Provisional eligibility only, not final manager rules. Buyer sums not deduplicated across sources. Missing known metrics default to zero; ratios with zero denominator blank in CSV. JZL API and LIA/JZL ad revenue formulas remain provisional.',
               'inventory_differences': differences, 'rows': all_rows}
    with summary_path.open('x', encoding='utf-8') as f:
        json.dump(payload, f, default=str, indent=2, ensure_ascii=False)
    # Source identifiers are potentially confidential; CSV is local QA, not partner-facing.
    with csv_path.open('x', newline='', encoding='utf-8-sig') as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writeheader()
        for row in sorted(eligible, key=lambda r: (r['Account'], r['GEO'], r['Site ID'], r['Active Source'])):
            # Prevent spreadsheet formula injection in identifiers.
            safe = {k: ("'" + v if isinstance(v, str) and v.startswith(('=', '+', '-', '@', '\t', '\r', '\n')) else v) for k, v in row.items()}
            writer.writerow(safe)
    print('Saved:', summary_path.resolve())
    print('Saved:', csv_path.resolve(), '(internal QA only)')


if __name__ == '__main__':
    main()
