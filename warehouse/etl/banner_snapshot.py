"""Reconcile live Banner quantities by day/dealer, not only row counts."""
from collections import defaultdict

from banner_tracker.banner_identity import local_datetime, select_banner_reports
from .banner_eligibility import has_meaningful_banner_text

OFFICIAL_BRANDS = {
    'CBC', 'CB 4.4', 'CB BLACK', 'CB LITE', 'C-COLA', 'C-ED', 'C-SPORT',
    'CB WEDDING', 'DAZZ', 'DAZZ ZERO', 'EXPREZ', 'WURKZ ICE', 'WURKZ', 'WATER', 'IZE',
}


def source_banner_totals(source):
    groups = {int(r['group_id']): dict(r) for r in source.execute('SELECT * FROM telegram_groups')}
    forms = []
    for row in source.execute('SELECT * FROM banner_forms'):
        f = dict(row)
        submitted = local_datetime(f.get('submitted_at'))
        group = groups.get(int(f['group_id']))
        if submitted is None or submitted.date().isoformat() < '2026-09-01':
            continue
        if group and (not group.get('is_active', 1) or group.get('source_kind') != 'EXECUTION'):
            continue
        if has_meaningful_banner_text(f.get('original_banner_text')):
            forms.append(f)
    details = [dict(r) for r in source.execute("SELECT * FROM banner_details WHERE status IN ('OK','SPECIAL')")]
    from banner_tracker.banner_reviews import reviewed_detail_rows
    details = reviewed_detail_rows(forms,details)
    kept, _ = select_banner_reports(forms, details)
    forms_by_key = {(int(f['group_id']), int(f['message_id'])): f for f in kept}
    totals = defaultdict(int)
    for d in details:
        f = forms_by_key.get((int(d['group_id']), int(d['message_id'])))
        if f and str(d['banner_name']).strip().upper() in OFFICIAL_BRANDS:
            key = (local_datetime(f['submitted_at']).date().isoformat(), str(f['dealer']).strip().upper())
            totals[key] += int(d['quantity'])
    return dict(totals)


def compare_banner_totals(expected, actual):
    mismatches = [dict(date=k[0], dealer=k[1], source=expected.get(k, 0),
                       warehouse=actual.get(k, 0), difference=actual.get(k, 0)-expected.get(k, 0))
                  for k in sorted(expected.keys() | actual.keys())
                  if expected.get(k, 0) != actual.get(k, 0)]
    source_count, target_count = sum(expected.values()), sum(actual.values())
    return dict(source_count=source_count, target_count=target_count,
                difference=target_count-source_count, status='FAIL' if mismatches else 'PASS',
                mismatches=mismatches)
