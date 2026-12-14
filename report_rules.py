"""LosPollos API Quality Report: confirmed eligibility and Marketing ROI rules.

Keep alongside report_inventory.py. This module does not connect to MongoDB.
Marketing ROI is a fixed assigned fraction (-0.20, 0.05, 0.20), not actual ROI.
"""
import hashlib
import json
from dataclasses import dataclass
from decimal import Decimal
from report_inventory import EXCLUSIONS

# Increment when effective business rules change, not for GUI changes.
# 1.2 extends the orange CPB tolerance to exactly four buyers.
RULE_VERSION = '1.2'
MIN_SOI = 100
MIN_COMMISSION = Decimal('200')
TEST_MAX_CPB = Decimal('200')
TESTING_ALLOWANCE = Decimal('1.15')  # CPB multiplier, NOT a Marketing ROI adjustment.
GREEN_CPB = Decimal('100')
ORANGE_MAX_CPB = Decimal('152')
TEST_MAX_BUYERS = 3  # Green testing exception stays limited to 1–3 buyers.
TOLERANCE_MAX_BUYERS = 4  # Extend the orange ceiling only, not the green exception.
ROI_GREEN = Decimal('0.20')
ROI_ORANGE = Decimal('0.05')
ROI_RED = Decimal('-0.20')


def rules_snapshot():
    """Return a JSON-safe copy of the effective rules for this run.

    Monetary thresholds and ROI fractions are exact decimal strings.
    Update descriptive scope/boundary metadata if the eligibility or
    classification predicates change. The fingerprint covers this configuration,
    not the full source code or input data.
    """
    config = {
        'version': RULE_VERSION,
        'minimum_soi': MIN_SOI,
        'minimum_commission_eur': str(MIN_COMMISSION),
        'minimum_commission_applies_to': 'all_sources',
        'testing_exception_max_buyers': TEST_MAX_BUYERS,
        'testing_exception_max_cpb': str(TEST_MAX_CPB),
        'testing_exception_allowance': str(TESTING_ALLOWANCE),
        'testing_exception_limit_formula': 'buyers * base_cpb * allowance',
        'testing_exception_orange_max_cpb': str(TEST_MAX_CPB * TESTING_ALLOWANCE),
        'testing_exception_min_buyers': 1,
        'green_cpb_threshold': str(GREEN_CPB),
        'orange_max_cpb': str(ORANGE_MAX_CPB),
        'cpb_tolerance_max_buyers': TOLERANCE_MAX_BUYERS,
        'standard_tolerance_buyer_range': [TEST_MAX_BUYERS + 1, TOLERANCE_MAX_BUYERS],
        'standard_tolerance_multiplier': str(TESTING_ALLOWANCE),
        'standard_tolerance_orange_max_cpb': str(ORANGE_MAX_CPB * TESTING_ALLOWANCE),
        'standard_tolerance_limit_formula': 'buyers * standard_orange_base_cpb * allowance',
        'standard_tolerance_classification': 'ORANGE',
        'threshold_boundaries': {
            'minimum_soi': '>=',
            'minimum_commission': '>=',
            'testing_exception_cpb': '<=',
            'testing_exception_orange_cpb_lower': '>',
            'testing_exception_orange_cpb_upper': '<=',
            'standard_green_cpb': '<',
            'standard_orange_cpb_upper': '<=',
            'standard_tolerance_cpb_lower': '>',
            'standard_tolerance_cpb_upper': '<=',
        },
        'zero_buyers_classification': 'RED',
        'testing_exception_classification': 'GREEN',  # At or below base CPB.
        'testing_exception_orange_classification': 'ORANGE',
        'testing_exception_above_allowance_classification': 'RED',
        'marketing_roi_fraction_by_colour': {
            'GREEN': str(ROI_GREEN), 'ORANGE': str(ROI_ORANGE), 'RED': str(ROI_RED),
        },
        'excluded_site_codes_by_account': {
            account: sorted(codes) for account, codes in sorted(EXCLUSIONS.items())
        },
    }
    canonical = json.dumps(config, sort_keys=True, separators=(',', ':'), ensure_ascii=True)
    config['configuration_sha256'] = hashlib.sha256(canonical.encode('utf-8')).hexdigest()
    return config


@dataclass(frozen=True)
class Decision:
    eligible: bool
    colour: str | None
    marketing_roi: Decimal | None
    reason: str


def evaluate_source(account, site_id, soi, buyers, commission):
    """Apply inclusion rules first, then classify using unrounded commission.

    commission must be expressed in EUR, not raw MongoDB money parts.
    ROI is None for excluded rows. A zero-buyer CPB is undefined, not zero.
    """
    if account not in EXCLUSIONS:
        raise ValueError(f'Unknown account: {account!r}')
    if not isinstance(site_id, str) or not site_id.strip():
        raise ValueError('Missing site ID')
    for name, value in [('SOI', soi), ('buyers', buyers)]:
        if isinstance(value, bool) or not isinstance(value, int) or value < 0:
            raise ValueError(f'{name} must be a non-negative integer')
    if isinstance(commission, bool):
        raise ValueError('Invalid commission')
    commission = Decimal(str(commission))
    if not commission.is_finite():
        raise ValueError('Commission must be finite')
    if site_id in EXCLUSIONS[account]:
        return Decision(False, None, None, 'EXCLUDED_DOMAIN')
    if soi < MIN_SOI:
        return Decision(False, None, None, 'BELOW_SOI')
    if commission < MIN_COMMISSION:
        return Decision(False, None, None, 'BELOW_COMMISSION')
    if buyers == 0:
        return Decision(True, 'RED', ROI_RED, 'ZERO_BUYERS')
    # Compare total commission to buyer count times threshold to avoid rounding CPB.
    if buyers <= TEST_MAX_BUYERS:
        base_limit = buyers * TEST_MAX_CPB
        extended_limit = base_limit * TESTING_ALLOWANCE
        if commission <= base_limit:
            return Decision(True, 'GREEN', ROI_GREEN, 'TESTING_EXCEPTION_GREEN')
        if commission <= extended_limit:
            return Decision(True, 'ORANGE', ROI_ORANGE, 'TESTING_EXCEPTION_ORANGE')
    if commission < buyers * GREEN_CPB:
        return Decision(True, 'GREEN', ROI_GREEN, 'STANDARD_GREEN')
    if commission <= buyers * ORANGE_MAX_CPB:
        return Decision(True, 'ORANGE', ROI_ORANGE, 'STANDARD_ORANGE')
    if TEST_MAX_BUYERS < buyers <= TOLERANCE_MAX_BUYERS:
        if commission <= buyers * ORANGE_MAX_CPB * TESTING_ALLOWANCE:
            return Decision(True, 'ORANGE', ROI_ORANGE, 'STANDARD_TOLERANCE_ORANGE')
    return Decision(True, 'RED', ROI_RED, 'STANDARD_RED')


def self_test():
    cases = [
        ('FJF','ED',150,2,'350',None),
        ('FJF','JA',99,2,'350',None),
        ('FJF','JA',100,1,'199.99',None),
        ('FJF','JA',100,0,'200','-0.20'),
        ('FJF','JA',100,1,'180',None),
        ('FJF','JA',100,1,'200','0.20'),
        ('FJF','JA',100,1,'200.01','0.05'),
        ('FJF','JA',100,1,'230','0.05'),
        ('FJF','JA',100,1,'230.01','-0.20'),
        ('FJF','JA',150,2,'350','0.20'),
        ('FJF','JA',150,2,'400','0.20'),
        ('FJF','JA',150,2,'400.01','0.05'),
        ('FJF','JA',150,2,'420','0.05'),
        ('FJF','JA',150,2,'460','0.05'),
        ('FJF','JA',150,2,'460.01','-0.20'),
        ('FJF','JA',150,3,'450','0.20'),
        ('FJF','JA',150,3,'600','0.20'),
        ('FJF','JA',150,3,'600.01','0.05'),
        ('FJF','JA',150,3,'690','0.05'),
        ('FJF','JA',150,3,'690.01','-0.20'),
        ('FJF','JA',150,3,'750','-0.20'),
        ('FJF','JA',150,4,'399.99','0.20'),
        ('FJF','JA',150,4,'400','0.05'),
        ('FJF','JA',150,4,'608','0.05'),
        ('FJF','JA',150,4,'608.01','0.05'),
        ('FJF','JA',150,4,'623.44','0.05'),
        ('FJF','JA',150,4,'678.75','0.05'),
        ('FJF','JA',150,4,'699.20','0.05'),
        ('FJF','JA',150,4,'699.201','-0.20'),
        ('FJF','JA',150,4,'800','-0.20'),
        ('FJF','JA',150,5,'499.99','0.20'),
        ('FJF','JA',150,5,'500','0.05'),
        ('FJF','JA',150,5,'760','0.05'),
        ('FJF','JA',150,5,'760.01','-0.20'),
        ('FJF','JA',150,5,'874','-0.20'),
        ('LIA','IX',150,4,'699.20','0.05'),
        ('JZL','KE',150,4,'699.20','0.05'),
        ('FJF','JA',99,4,'678.75',None),
        ('FJF','ED',150,4,'678.75',None),
        ('LIA','CA',150,4,'400',None),
        ('JZL','JE',150,4,'400',None),
        ('JZL','KE',150,4,'400','0.05'),
        ('LIA','IX',150,2,'420','0.05'),
        ('JZL','KE',150,2,'420','0.05'),
        ('FJF','JA',99,2,'420',None),
        ('FJF','ED',150,2,'420',None),
        ('FJF','JA',150,0,'420','-0.20'),
        ('FJF','JA',150,4,'840','-0.20'),
    ]
    for account, site, soi, buyers, commission, expected in cases:
        actual = evaluate_source(account, site, soi, buyers, commission)
        assert actual.marketing_roi == (Decimal(expected) if expected is not None else None), (account, site, soi, buyers, commission, actual)
        assert actual.eligible == (expected is not None)
        assert actual.colour == {None: None, '0.20': 'GREEN', '0.05': 'ORANGE', '-0.20': 'RED'}[expected]
        if expected == '0.05' and 1 <= buyers <= TEST_MAX_BUYERS:
            assert actual.reason == 'TESTING_EXCEPTION_ORANGE'
        if expected == '0.05' and TEST_MAX_BUYERS < buyers <= TOLERANCE_MAX_BUYERS and Decimal(commission) > buyers * ORANGE_MAX_CPB:
            assert actual.reason == 'STANDARD_TOLERANCE_ORANGE'
    print(f'{len(cases)} rule tests passed.')


if __name__ == '__main__':
    self_test()
