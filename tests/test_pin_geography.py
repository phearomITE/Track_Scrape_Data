import json
import unittest
from tempfile import TemporaryDirectory
from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import Workbook, load_workbook
from banner_tracker.pin_geography import ReferencePinGeography, default_pin_geography
from banner_tracker.market_activities import LocationPinRecord, location_pin_rows, export_location_pin_users

class PinGeographyTests(unittest.TestCase):
    def fixture(self,root):
        ref=root/'reference';ref.mkdir()
        feature={'type':'Feature','properties':{'ADM3_PCODE':'050901','ADM3_EN':'Boundary commune'},'geometry':{'type':'Polygon','coordinates':[[[104,11],[105,11],[105,12],[104,12],[104,11]]]}}
        (ref/'CambodiaCommuneBoundaries.geojson').write_text(json.dumps({'type':'FeatureCollection','features':[feature]}))
        w=Workbook();s=w.active;s.append(['COM_Code','PRO_Code','PRO_Name','DIS_Code','DIS_Name','COM_Name'])
        s.append(['050901',5,'Kampong Speu',509,'Odongk Maechay','Veang Chas']);w.save(ref/'Location_All.xlsx');w.close()
        return ReferencePinGeography(root)
    def record(self,lat=11.5,lon=104.5,message=1):
        return LocationPinRecord(-1001,message,datetime(2026,10,1,8,tzinfo=ZoneInfo('Asia/Phnom_Penh')),'R1-CA1 Execution','R1','CA1','Cheat Un',101,lat,lon)
    def test_coordinates_join_reference_names_and_preserve_code_text(self):
        with TemporaryDirectory() as tmp:
            root=Path(tmp);geo=self.fixture(root)
            self.assertEqual(geo.resolve(11.5,104.5).values(),['Kampong Speu','Odongk Maechay','050901','Veang Chas'])
            rows=location_pin_rows([self.record()],geography=geo)
            self.assertEqual(rows[0][6:10],['Kampong Speu','Odongk Maechay','050901','Veang Chas'])
            path=export_location_pin_users([self.record()],root/'out.xlsx',geography=geo)
            w=load_workbook(path);s=w.active
            self.assertEqual([s.cell(1,c).value for c in range(7,11)],['Province','District','Com_Code','Commune'])
            self.assertEqual(s['I2'].value,'050901');self.assertEqual(s['I2'].number_format,'@')
            self.assertEqual(s.auto_filter.ref,'A1:L2')
            self.assertEqual((s['K1'].value,s['L1'].value),('Lat','Lon'))
            self.assertEqual((s['K2'].value,s['L2'].value),(11.5,104.5))
            self.assertEqual((s['K2'].data_type,s['L2'].data_type),('n','n'))
            self.assertEqual(s['K2'].number_format,'0.000000');w.close()
    def test_unmatched_and_missing_coordinates_keep_pin_with_blank_fields(self):
        with TemporaryDirectory() as tmp:
            geo=self.fixture(Path(tmp))
            for lat,lon in [(0,0),(None,None),(100,200)]:
                rows=location_pin_rows([self.record(lat,lon)],geography=geo)
                self.assertEqual(len(rows),1);self.assertEqual(rows[0][6:10],['','','',''])
    def test_unique_users_keeps_earliest_pin_geography(self):
        with TemporaryDirectory() as tmp:
            geo=self.fixture(Path(tmp))
            rows=location_pin_rows([self.record(0,0,message=2),self.record(message=1)],geography=geo,unique_users_per_day=True)
            self.assertEqual(len(rows),1);self.assertEqual(rows[0][8],'050901')
    def test_real_project_reference_point(self):
        place=default_pin_geography().resolve(11.636068,104.869083)
        self.assertEqual(place.values(),['Phnom Penh','Saensokh','120803','Khmuonh'])
    def test_missing_reference_fails_instead_of_exporting_all_empty_geography(self):
        with TemporaryDirectory() as tmp:
            with self.assertRaises(FileNotFoundError):ReferencePinGeography(Path(tmp))
