import json
import sqlite3
import unittest
from pathlib import Path
from datetime import datetime
from openpyxl import Workbook
from banner_tracker.banner_reviews import reviewed_messages, review_for_form, reviewed_items, reviewed_detail_rows
from banner_tracker.banner_identity import select_banner_reports
from banner_tracker.parser import BannerNormalizer
from banner_tracker.exporter import _restore_deployed_formulas, _refresh_deployed_template_sheet, FORMULA_DATA_SHEET
ROOT=Path(__file__).resolve().parents[1]

class ApprovedBannerReviewTests(unittest.TestCase):
    def example(self,action='QUANTITIES'):
        review=next(r for r in reviewed_messages().values() if r['action']==action)
        return review,dict(group_id=review['group_id'],message_id=review['message_id'],dealer=review['dealer'],region='R1',submitted_at=review['date']+'T09:00:00+07:00',original_banner_text=review['original_banner_text'],outlet_name='Reviewed outlet',phone='',latitude=11.5,longitude=104.5)
    def test_quantity_review_is_exact_message_date_and_caption_scoped(self):
        review,form=self.example();normalizer=BannerNormalizer(ROOT/'config/banner_aliases.json')
        items=reviewed_items(form,normalizer.parse(form['original_banner_text']))
        self.assertEqual({x.official_name:x.quantity for x in items},review['items'])
        for changed in [dict(form,message_id=999999999),dict(form,submitted_at='2026-10-01T09:00:00+07:00'),dict(form,original_banner_text='Water 2'),dict(form,dealer='OTHER')]:self.assertIsNone(review_for_form(changed))
        self.assertEqual(normalizer.parse('Water 2')[0].quantity,2)
    def test_reviewed_exclusion_retains_raw_form_but_not_published_count(self):
        _,form=self.example('EXCLUDE');raw=dict(form)
        details=[dict(group_id=form['group_id'],message_id=form['message_id'],banner_name='Water',quantity=1,status='OK')]
        kept,_=select_banner_reports([form],details)
        self.assertEqual(kept,[]);self.assertEqual(form,raw)
    def test_warehouse_extraction_applies_reviews_without_changing_sqlite(self):
        from warehouse.etl.run import source_rows
        review,form=self.example();con=sqlite3.connect(':memory:');con.row_factory=sqlite3.Row
        con.execute('CREATE TABLE banner_forms(group_id INTEGER,message_id INTEGER,dealer TEXT,submitted_at TEXT,original_banner_text TEXT)')
        con.execute('INSERT INTO banner_forms VALUES(?,?,?,?,?)',[form[k] for k in ['group_id','message_id','dealer','submitted_at','original_banner_text']])
        con.execute('CREATE TABLE banner_details(group_id INTEGER,message_id INTEGER,banner_name TEXT,quantity INTEGER,original_token TEXT,status TEXT)')
        con.execute('INSERT INTO banner_details VALUES(?,?,?,?,?,?)',(form['group_id'],form['message_id'],'Water',999,'raw token','OK'))
        result=list(source_rows(con,'banner_details'))
        self.assertEqual({d['banner_name']:d['quantity'] for d in result},review['items'])
        self.assertEqual(con.execute('SELECT quantity FROM banner_details').fetchone()[0],999);con.close()
    def test_current_authoritative_values_replace_stale_template_values(self):
        wb=Workbook();ws=wb.active;ws.title='Deployed_Telegram'
        headers=['No','Region','Dealer','Outlet Name','Outlet Type','Phone','Banner','POSM','PROGRAM','Latitude','Longitude','Has','Message date','Message ID','Sender','Raw','Day','Month','Water','Total']
        ws.append(headers);ws.append([1,'R1','CA1','Test','DS','','Water 1','','',11.5,104.5,'Yes',datetime(2026,11,14),123,'Name','','14','Nov',999,999])
        mapping={h:i for i,h in enumerate(headers,1)}
        _restore_deployed_formulas(ws,mapping,1,2,BannerNormalizer(ROOT/'config/banner_aliases.json'),authoritative_keys={'CA1|123'},authoritative_quantities={'CA1|123':{'Water':1}})
        self.assertEqual(wb[FORMULA_DATA_SHEET].cell(2,4).value,1)
        self.assertEqual(ws.cell(2,19).data_type,'f');wb.close()
    def test_selected_period_removes_appended_future_rows(self):
        wb=Workbook();ws=wb.active;ws.title='Deployed_Telegram'
        headers=['No','Region','Dealer','Outlet Name','Outlet Type','Phone','Banner','POSM','PROGRAM','Latitude','Longitude','Has','Message date','Message ID','Sender','Raw','Day','Month','Water','Total','Username','Telegram ID']
        ws.append(headers)
        form=dict(group_id=1,message_id=123,dealer='CA1',region='R1',outlet_name='Test',outlet_type='DS',phone='',original_banner_text='Water 1',submitted_at='2026-11-03T09:00:00+07:00',latitude=11.5,longitude=104.5,raw_text='',sender_name='Name',sender_id=12345,sender_username='')
        for day,mid in [(3,123),(14,124)]:ws.append([1,'R1','CA1','Test','DS','','Water 1','','',11.5,104.5,'Yes',datetime(2026,11,day),mid,'Name','','03','Nov',1,1,'','12345'])
        _refresh_deployed_template_sheet(ws,[form],BannerNormalizer(ROOT/'config/banner_aliases.json'),report_start_date='2026-11-01',report_end_date='2026-11-09')
        self.assertEqual(ws.max_row,2);self.assertEqual(ws.cell(2,14).value,123);wb.close()
    def test_approved_manifest_controls_and_period(self):
        payload=json.loads((ROOT/'config/banner_message_reviews.json').read_text())
        self.assertEqual(payload['data_through'],'2026-11-14');self.assertEqual(payload['source_report_rows'],1238)
        self.assertEqual(sum(payload['daily_totals'].values()),1591);self.assertEqual(sum(payload['dealer_totals'].values()),1591)
        self.assertEqual(sum(v for d,v in payload['daily_totals'].items() if d<='2026-11-09'),719)
        self.assertEqual(sum(r['action']=='QUANTITIES' for r in payload['reviews']),35)
