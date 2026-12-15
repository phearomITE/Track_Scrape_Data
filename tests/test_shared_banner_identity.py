import unittest
from decimal import Decimal
from datetime import datetime
from banner_tracker.banner_identity import select_banner_reports


def form(mid, lat=11.53, outlet=None, phone=None):
    return dict(group_id=1,message_id=mid,submitted_at=f'2026-10-08T10:00:{mid:02d}+07:00',
                region='R1',dealer='CA2',outlet_name=outlet,phone=phone,latitude=lat,longitude=104.915)


def details(forms):
    return [dict(group_id=f['group_id'],message_id=f['message_id'],banner_name='CBC',quantity=1,status='OK') for f in forms]


class SharedBannerIdentityTests(unittest.TestCase):
    def test_blank_outlet_and_rounding_parity_sqlite_vs_postgres(self):
        rows=[form(1,11.530441),form(2,11.530443)]
        python_kept, duplicates=select_banner_reports(rows,details(rows))
        pg_rows=[dict(r,latitude=Decimal(str(r['latitude'])),longitude=Decimal(str(r['longitude'])),
                      submitted_at=datetime.fromisoformat(r['submitted_at'])) for r in rows]
        pg_kept, pg_duplicates=select_banner_reports(pg_rows,details(pg_rows))
        self.assertEqual([r['message_id'] for r in python_kept],[1])
        self.assertEqual([r['message_id'] for r in pg_kept],[1])
        self.assertEqual(duplicates[0]['kept']['message_id'],pg_duplicates[0]['kept']['message_id'])

    def test_nearby_blank_outlet_matches_without_null_sql_comparison(self):
        rows=[form(1),form(2,11.53010)]
        kept, duplicates=select_banner_reports(rows,details(rows))
        self.assertEqual(len(kept),1)
        self.assertLess(duplicates[0]['distance_m'],20)

    def test_chain_compares_only_kept_rows(self):
        rows=[form(1),form(2,11.53014),form(3,11.53028)]
        kept, _=select_banner_reports(rows,details(rows))
        self.assertEqual([r['message_id'] for r in kept],[1,3])

    def test_missing_gps_preserves_distinct_phones(self):
        rows=[form(1,None,phone='0123'),form(2,None,phone='0456')]
        kept,_=select_banner_reports(rows,details(rows))
        self.assertEqual(len(kept),2)

    def test_unicode_outlets_do_not_collapse_to_blank(self):
        rows=[form(1,outlet='សុភាព'),form(2,outlet='សូលីកា')]
        kept,_=select_banner_reports(rows,details(rows))
        self.assertEqual(len(kept),2)

    def test_date_and_signature_preserve_different_installations(self):
        rows=[form(1),form(2)]
        rows[1]['submitted_at']='2026-10-09T10:00:02+07:00'
        kept,_=select_banner_reports(rows,details(rows));self.assertEqual(len(kept),2)
        rows[1]['submitted_at']=rows[0]['submitted_at']
        ds=details(rows);ds[1]['quantity']=2
        kept,_=select_banner_reports(rows,ds);self.assertEqual(len(kept),2)
