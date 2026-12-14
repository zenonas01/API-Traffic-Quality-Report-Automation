"""Read-only monthly report inventory. Requires the existing mongo_connection.py."""
import argparse
import json
from pathlib import Path
from datetime import date
from decimal import Decimal

COLLECTION = 'reporting-month-cntr-sid-trkSp'
EXCLUSIONS = {
    'FJF': set('ED AO JE FA DF JF EL AY EY F'.split()),
    'LIA': set('JF ED AO FA DF EL AY F CA EY'.split()),
    'JZL': set('JF JE'.split()),
}


def month_index(year, month):
    d = date(year, month, 1)
    return (d.year << 9) + ((d.month - 1) << 5) + d.day


def pipeline(account, year, month):
    return [
        {'$match': {'indirectAccountId': account, 'dayIndex': month_index(year, month)}},
        {'$group': {
            '_id': {'geo': '$country', 'site': '$siteId'},
            'documents': {'$sum': 1},
            'soi': {'$sum': '$newUsersCnt'},
            'buyers': {'$sum': '$uniqueBuyers'},
            'commission_parts': {'$sum': '$newUsersNet'},
        }},
    ]


def inventory_row(account, row):
    geo, site = row['_id'].get('geo'), row['_id'].get('site')
    if not isinstance(geo, str) or not geo.strip() or not isinstance(site, str) or not site.strip():
        status = 'INVALID_DIMENSION'
    elif site in EXCLUSIONS[account]:
        status = 'EXCLUDED_DOMAIN'
    else:
        status = 'CANDIDATE'
    return {'account': account, 'geo': geo, 'site_id': site,
            'documents': row['documents'], 'soi': row['soi'], 'buyers_sum': row['buyers'],
            'commission_eur': str(Decimal(str(row['commission_parts'])) / 1000), 'status': status}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--year', type=int, required=True)
    parser.add_argument('--month', type=int, choices=range(1, 13), required=True)
    parser.add_argument('--account', choices=['ALL', *EXCLUSIONS], default='ALL')
    args = parser.parse_args()
    month_index(args.year, args.month)  # Validate date before opening connection.
    from mongo_connection import configure, get_db, close_connection
    from pymongo.read_preferences import ReadPreference
    accounts = list(EXCLUSIONS) if args.account == 'ALL' else [args.account]
    result = []
    try:
        configure(mongo_host='172.31.3.22', mongo_port=27017, mongo_db='cb-reporting')
        db = get_db()
        info = db.client.admin.command('isMaster', read_preference=ReadPreference.SECONDARY)
        if info.get('setName') != 'wiiziimaxx-reporting' or info.get('secondary') is not True:
            raise RuntimeError('Unexpected database environment; stopping.')
        for account in accounts:
            cursor = db[COLLECTION].aggregate(pipeline(account, args.year, args.month), maxTimeMS=20000, allowDiskUse=False)
            try:
                rows = [inventory_row(account, row) for row in cursor]
            finally:
                cursor.close()
            rows.sort(key=lambda r: (str(r['geo']), str(r['site_id'])))
            result.extend(rows)
            print('\nACCOUNT:', account)
            print('GEO/site combinations:', len(rows))
            for status in ('CANDIDATE', 'EXCLUDED_DOMAIN', 'INVALID_DIMENSION'):
                print(status, sum(r['status'] == status for r in rows))
            print('Candidate site IDs:', ', '.join(sorted({r['site_id'] for r in rows if r['status'] == 'CANDIDATE'})))
    finally:
        close_connection()
    output = Path(f'report_inventory_{args.account}_{args.year:04d}{args.month:02d}.json')
    payload = {'year': args.year, 'month': args.month, 'dayIndex': month_index(args.year, args.month),
               'collection': COLLECTION, 'note': 'Candidate combinations only; no source eligibility filtering. Buyer sum is not a cross-source deduplicated buyer count.', 'rows': result}
    # Do not overwrite an existing inventory silently.
    with output.open('x', encoding='utf-8') as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)
    print('\nSaved:', output.resolve())


if __name__ == '__main__':
    main()
