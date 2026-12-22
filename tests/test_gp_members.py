import asyncio
import csv
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, patch

from openpyxl import Workbook, load_workbook
from banner_tracker.database import Database
from banner_tracker.groups import DEALER_TO_REGION
from banner_tracker.report_gp_exporter import export_report_gp
from banner_tracker.telegram_members import HEADERS, add_members_sheet, refresh_members, save_member_snapshot

PROJECT=Path(__file__).resolve().parents[1]
STAMP='2026-10-23T21:00:00+07:00'


def person(identity, name='Unlisted Person', username='new_user', **kwargs):
    return SimpleNamespace(id=identity,first_name=name,last_name='',username=username,**kwargs)


class TotalUsers(list):
    def __init__(self, users, total=None):
        super().__init__(users)
        self.total=len(users) if total is None else total


class GpMembersTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.root=Path(self.temp.name)
        self.db=Database(self.root/'test.db')
        self.add_group(-100123,'CA1','R1')

    def tearDown(self):
        self.temp.cleanup()

    def add_group(self,gid,dealer,region):
        with self.db.connect() as con:
            con.execute('INSERT INTO telegram_groups VALUES (?,?,?,?,?,?,?)',
                (gid,region+'-'+dealer+' Execution',region,dealer,'EXECUTION',1,STAMP))

    def members(self,gid=-100123):
        with self.db.connect() as con:
            return list(con.execute('SELECT * FROM telegram_group_members WHERE group_id=? ORDER BY telegram_id',(gid,)))

    def test_success_replaces_old_members_deduplicates_and_preserves_other_group(self):
        self.add_group(-100456,'CA2','R1')
        save_member_snapshot(self.db,-100123,[person(1),person(1),person(2)],STAMP,status='COMPLETE',reported_total=2)
        save_member_snapshot(self.db,-100456,[person(1)],STAMP,status='COMPLETE',reported_total=1)
        save_member_snapshot(self.db,-100123,[person(1,'Updated name')],STAMP,status='COMPLETE',reported_total=1)
        self.assertEqual(len(self.members()),1)
        self.assertEqual(self.members()[0]['telegram_name'],'Updated name')
        self.assertEqual(len(self.members(-100456)),1)

    def test_incomplete_and_failed_refresh_keep_last_complete_snapshot(self):
        save_member_snapshot(self.db,-100123,[person(1),person(2)],STAMP,status='COMPLETE',reported_total=2)
        save_member_snapshot(self.db,-100123,[person(3)],'2026-10-24T10:00:00+07:00',status='VISIBLE_ONLY',reported_total=4,detail='Incomplete')
        self.assertEqual([r['telegram_id'] for r in self.members()],[1,2])
        save_member_snapshot(self.db,-100123,[],'2026-10-24T11:00:00+07:00',status='ERROR',detail='Admin required')
        self.assertEqual(len(self.members()),2)
        with self.db.connect() as con:
            scan=con.execute('SELECT * FROM telegram_member_scans').fetchone()
        self.assertEqual(scan['last_success_at'],STAMP)
        self.assertEqual(scan['status'],'ERROR')

    def test_first_visible_only_fetch_is_labelled_without_claiming_complete(self):
        tracker=SimpleNamespace(db=self.db,settings=SimpleNamespace(timezone='Asia/Phnom_Penh'),
            client=SimpleNamespace(get_participants=AsyncMock(return_value=TotalUsers([person(1)],total=4))))
        result=asyncio.run(refresh_members(tracker))
        self.assertEqual(result['issues'],1)
        self.assertEqual(result['complete_groups'],0)
        self.assertEqual(len(self.members()),1)
        with self.db.connect() as con:
            self.assertEqual(con.execute('SELECT status FROM telegram_member_scans').fetchone()[0],'VISIBLE_ONLY')

    def test_refresh_all_65_groups_preserves_same_person_in_different_groups(self):
        with self.db.connect() as con:
            con.execute('DELETE FROM telegram_groups')
        for index,(dealer,region) in enumerate(DEALER_TO_REGION.items(),1):
            self.add_group(-100000-index,dealer,region)
        client=SimpleNamespace(get_participants=AsyncMock(return_value=TotalUsers([person(1)])))
        tracker=SimpleNamespace(db=self.db,settings=SimpleNamespace(timezone='Asia/Phnom_Penh'),client=client)
        result=asyncio.run(refresh_members(tracker))
        self.assertEqual(result,{'groups':65,'complete_groups':65,'members':65,'issues':0})
        self.assertEqual(client.get_participants.await_count,65)
        self.assertTrue(all(call.kwargs=={'limit':None} for call in client.get_participants.await_args_list))
        with self.db.connect() as con:
            self.assertEqual(con.execute('SELECT count(*) FROM telegram_group_members').fetchone()[0],65)

    def test_one_permission_failure_does_not_erase_cache_or_stop_other_groups(self):
        self.add_group(-100456,'CA2','R1')
        save_member_snapshot(self.db,-100123,[person(1)],STAMP,status='COMPLETE',reported_total=1)
        async def fetch(gid,**kwargs):
            if gid==-100123:
                raise ValueError('Member list not visible')
            return TotalUsers([person(2)])
        tracker=SimpleNamespace(db=self.db,settings=SimpleNamespace(timezone='Asia/Phnom_Penh'),
            client=SimpleNamespace(get_participants=AsyncMock(side_effect=fetch)))
        result=asyncio.run(refresh_members(tracker))
        self.assertEqual((result['complete_groups'],result['issues']),(1,1))
        self.assertEqual(self.members()[0]['telegram_id'],1)
        self.assertEqual(self.members(-100456)[0]['telegram_id'],2)

    def test_transient_server_error_retries_without_duplicates(self):
        RpcCallFailError=type('RpcCallFailError',(Exception,),{})
        tracker=SimpleNamespace(db=self.db,settings=SimpleNamespace(timezone='Asia/Phnom_Penh'),
            client=SimpleNamespace(get_participants=AsyncMock(side_effect=[RpcCallFailError('retry'),TotalUsers([person(1)])])))
        with patch('banner_tracker.telegram_members.asyncio.sleep',new_callable=AsyncMock) as wait:
            result=asyncio.run(refresh_members(tracker))
        self.assertEqual(result['complete_groups'],1)
        self.assertEqual(wait.await_count,1)
        self.assertEqual(len(self.members()),1)

    def test_directory_matches_template_and_preserves_literal_names_and_dates(self):
        save_member_snapshot(self.db,-100123,[person(1234567890,'=Untrusted name',username=None),person(2,'Bot',bot=True)],STAMP,status='COMPLETE',reported_total=2)
        wb=Workbook();output=self.root/'members.xlsx'
        add_members_sheet(wb,self.db,output);wb.save(output);wb.close()
        wb=load_workbook(output);ws=wb['All_Sale_From_Telegram']
        self.assertEqual([c.value for c in ws[1]],HEADERS)
        self.assertEqual(ws.max_row,3)
        self.assertEqual(ws['A2'].value,1)
        self.assertEqual(ws['B2'].value.date().isoformat(),'2026-10-23')
        row=next(r for r in range(2,ws.max_row+1) if ws.cell(r,5).value=='1234567890')
        self.assertEqual(ws.cell(row,6).value,'=Untrusted name')
        self.assertEqual(ws.cell(row,6).data_type,'s')
        self.assertIsNone(ws.cell(row,7).value)
        self.assertEqual(ws.cell(row,8).hyperlink.target,'https://t.me/c/123')
        self.assertEqual(ws.freeze_panes,'A2')
        self.assertEqual(ws.auto_filter.ref,'A1:H3')
        self.assertEqual(ws['A1'].fill.fgColor.rgb,'001B395D')
        wb.close()

    def test_gp_export_has_five_sheets_without_changing_summary_formulas(self):
        save_member_snapshot(self.db,-100123,[person(9999999999)],STAMP,status='COMPLETE',reported_total=1)
        output=self.root/'gp.xlsx'
        export_report_gp(self.db,output,'2026-10-21','2026-10-21',
            PROJECT/'templates/Simple-Report GP.xlsx',PROJECT/'templates/R1-R8-Master List.xlsx')
        wb=load_workbook(output)
        self.assertEqual(wb.sheetnames,['Report GP','Report with Dealer','Remark Detail','Pin Detail','All_Sale_From_Telegram'])
        self.assertEqual(wb['All_Sale_From_Telegram']['E2'].value,'9999999999')
        self.assertEqual(wb['All_Sale_From_Telegram']['F2'].value,'Unlisted Person')
        self.assertEqual(wb['Report GP']['G10'].value,'=D10+E10-F10')
        self.assertEqual(wb['Report GP']['K10'].value,'=IFERROR(J10/G10,0)')
        wb.close()
        with (self.root/'gp_Member_Refresh_Audit.csv').open(encoding='utf-8-sig') as stream:
            self.assertEqual(list(csv.DictReader(stream))[0]['status'],'COMPLETE')

if __name__=='__main__':unittest.main()
