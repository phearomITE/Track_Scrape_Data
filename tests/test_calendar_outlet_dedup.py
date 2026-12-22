"""Test duplicate detection, Image column, and upper Total Calendar calculation for Calendar 2027 tracking."""
from datetime import datetime
from pathlib import Path
import openpyxl

from banner_tracker.calendar_parser import (
    CalendarReport,
    calendar_outlet_key,
    deduplicate_calendar_reports,
)
from banner_tracker.calendar_exporter import export_calendar_workbook, populate_deployed_telegram


def test_row_82_and_row_117_duplicate_resolution():
    """Verify that Row 82 and Row 117 from user's screenshot are recognized as duplicates."""
    r82 = CalendarReport(
        region="R1",
        dealer="CA7",
        outlet_name="ថៃ មុន្នី",
        outlet_type="DS",
        phone="069223379",
        posm="",
        latitude=11.495592,
        longitude=104.6641368,
        province="Kandal",
        district="Angk Snuol",
        has="Yes",
        submitted_at=datetime(2026, 11, 18, 11, 46, 4),
        message_id=979,
        sender_name="Lim Longdy R1_SO",
        total_calendar=0,
    )

    r117 = CalendarReport(
        region="R1",
        dealer="CA7",
        outlet_name="ថៃ មុន្នី",
        outlet_type="DS",
        phone="069223379",
        posm="1",
        latitude=11.495592,
        longitude=104.6641368,
        province="Kandal",
        district="Angk Snuol",
        has="Yes",
        submitted_at=datetime(2026, 11, 18, 11, 52, 47),
        message_id=1083,
        sender_name="Lim Longdy R1_SO",
        total_calendar=1,
    )

    key82 = calendar_outlet_key(r82)
    key117 = calendar_outlet_key(r117)
    assert key82 == key117

    deduped = deduplicate_calendar_reports([r82, r117])
    assert len(deduped) == 1
    # Check that Row 117 (with POSM 1) was preserved
    assert deduped[0].message_id == 1083
    assert deduped[0].total_calendar == 1
    assert deduped[0].posm == "1"


def test_image_column_and_upper_total_formula():
    """Verify that Row 1 of Deployed_Telegram contains T1='Total' and U1='=SUBTOTAL(9, U3:U...)',
    and Col K is 'Image' with clickable link.
    """
    template_path = Path("templates/Template_Calendar_Tracking.xlsx")
    out_path = Path("scratch/test_out.xlsx")
    out_path.parent.mkdir(parents=True, exist_ok=True)

    sample_report = CalendarReport(
        region="R1",
        dealer="CA7",
        outlet_name="ថៃ មុន្នី",
        outlet_type="DS",
        phone="069223379",
        posm="1",
        latitude=11.495592,
        longitude=104.6641368,
        province="Kandal",
        district="Angk Snuol",
        has="Yes",
        submitted_at=datetime(2026, 11, 18, 11, 52, 47),
        message_id=1083,
        group_id=-1002458921234,
        sender_name="Lim Longdy R1_SO",
        total_calendar=1,
    )

    export_calendar_workbook(template_path, out_path, reports=[sample_report])

    wb = openpyxl.load_workbook(out_path, data_only=False)
    ws = wb["Deployed_Telegram"]

    # Check Headers Row 2
    assert ws.cell(2, 9).value == "Latitude"
    assert ws.cell(2, 10).value == "Longitude"
    assert ws.cell(2, 11).value == "Image"
    assert ws.cell(2, 12).value == "Province"
    assert ws.cell(2, 13).value == "District"
    assert ws.cell(2, 21).value == "Total Calendar"

    # Check Row 1 Upper Total
    t1 = ws.cell(1, 20)
    assert t1.value == "Total"
    assert t1.fill.start_color.rgb == "00FFC000"

    u1 = ws.cell(1, 21)
    assert str(u1.value).startswith("=SUBTOTAL(9,U3:")

    # Check Row 3 Data Image Link
    k3 = ws.cell(3, 11)
    assert "=HYPERLINK(" in str(k3.value)
    assert "https://t.me/c/2458921234/1083" in str(k3.value)
    assert "Open Image" in str(k3.value)


def test_distinct_latitude_longitude_across_outlets():
    """Verify that distinct outlets from the same sender in a burst have distinct coordinates."""
    r1 = CalendarReport(
        dealer="PTM6",
        outlet_name="meng lyhorng",
        latitude=11.888528,
        longitude=105.159227,
        submitted_at=datetime(2026, 11, 18, 20, 53, 55),
        message_id=1652,
        sender_name="CHHOUN Chhem",
    )
    r2 = CalendarReport(
        dealer="PTM6",
        outlet_name="Bora srey oun",
        latitude=11.890255,
        longitude=105.161275,
        submitted_at=datetime(2026, 11, 18, 20, 54, 5),
        message_id=1659,
        sender_name="CHHOUN Chhem",
    )
    r3 = CalendarReport(
        dealer="PTM6",
        outlet_name="srey Ros",
        latitude=11.861796,
        longitude=105.138649,
        submitted_at=datetime(2026, 11, 18, 20, 54, 13),
        message_id=1665,
        sender_name="CHHOUN Chhem",
    )

    reports = [r1, r2, r3]
    coords = {(r.latitude, r.longitude) for r in reports}
    assert len(coords) == 3, "Each outlet must have its own unique latitude and longitude"
    deduped = deduplicate_calendar_reports(reports)
    assert len(deduped) == 3, "Distinct outlets must not be deduplicated"


def test_parse_new_form_variants_and_forwarded_locations():
    """Verify parsing of new form variants:
    1. Standard form with Forwarded header and reply location (Che Chanthou, Depo E Houy)
    2. Stock Audit form with 'Outlet :' and 'Posm : Calendar 1' (King Buffet 168, ព្រះអាទិត្យ)
    """
    from banner_tracker.calendar_parser import parse_chat_transcript, parse_calendar_report, is_calendar_report

    transcript = """[19/11/2026 10:29] Heng Kimhong:
Forwarded from ផៃ មករា - Phai Makara
[ 3 photos ]

Dealer: CA1
Outlet Name: Che Chanthou 
Phone : +855963733081
Outlet Type: WS
Banner Type : 
POSM: Calendar 1
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water: 
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : yes
*Remark Issues:
[19/11/2026 10:29] Heng Kimhong in reply to ផៃ មករា - Phai Makara:
Forwarded from ផៃ មករា - Phai Makara
> ‎⁨Dealer: CA1 Outlet Name: Che Chanthou  Phone :...
[ Location ]
https://maps.google.com/maps?q=11.678721,104.781615&ll=11.678721,104.781615&z=16
[19/11/2026 10:29] Heng Kimhong:
Forwarded from MOEUN RATANA
[ 5 photos ]

Dealer: CA1
Outlet Name: Depo E Houy
Phone : 016888558
Outlet Type: DS
Banner Type : 
POSM:Calendar 1
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 
Key Wholesale: 
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[19/11/2026 10:29] Heng Kimhong in reply to MOEUN RATANA:
Forwarded from MOEUN RATANA
> ‎⁨Dealer: CA1 Outlet Name: Depo E Houy Phone :...
[ Location ]
https://maps.google.com/maps?q=11.654313,104.866937&ll=11.654313,104.866937&z=16
[19/11/2026 11:04] Heng Kimhong:
Forwarded from គ្រឹះស្នា (Kriesna)🧑‍💼
[ 6 photos ]

Dealer: CA9
Outlet : King Buffet 168
Phone : 070 370550
Outlet Type: Horace
Stock in Outlet(Ctn):
1. CB Pint: 7
   -  Tiger Lite: 
   -  HM Pint: 
2. CB Can: 17
   -  GB Snow: 13
   -  HM Lite: 
3. C Water: 13
4. C-Cola: 2
5. Exprez: 3
Purchased From: CMFB
Branding Type: 
Remark : 
Posm : Calendar 1
[19/11/2026 11:04] Heng Kimhong:
Forwarded from គ្រឹះស្នា (Kriesna)🧑‍💼
[ 7 photos ]

Dealer: CA9
Outlet : ព្រះអាទិត្យ
Phone : 
Outlet Type: Horace
Stock in Outlet(Ctn):
1. CB Pint: 
   -  Tiger Lite: 3
   -  HM Pint: 
2. C
Purchased From: CMFB
Branding Type: 
Remark : 
Posm : Calendar 1"""

    reports = parse_chat_transcript(transcript)
    assert len(reports) == 4

    # 1. Che Chanthou
    r1 = reports[0]
    assert r1.dealer == "CA1"
    assert r1.outlet_name == "Che Chanthou"
    assert r1.phone == "+855963733081"
    assert r1.outlet_type == "WS"
    assert r1.posm == "Calendar 1"
    assert r1.total_calendar == 1
    assert r1.latitude == 11.678721
    assert r1.longitude == 104.781615
    assert r1.province == "Kandal"
    assert r1.district == "Ponhea Lueu"
    assert r1.sender_name == "ផៃ មករា - Phai Makara"

    # 2. Depo E Houy
    r2 = reports[1]
    assert r2.dealer == "CA1"
    assert r2.outlet_name == "Depo E Houy"
    assert r2.phone == "016888558"
    assert r2.outlet_type == "DS"
    assert r2.posm == "Calendar 1"
    assert r2.total_calendar == 1
    assert r2.latitude == 11.654313
    assert r2.longitude == 104.866937
    assert r2.province == "Phnom Penh"
    assert r2.district == "Russey Keo"
    assert r2.sender_name == "MOEUN RATANA"

    # 3. King Buffet 168 (Stock form with 'Outlet :' and 'Posm :')
    r3 = reports[2]
    assert r3.dealer == "CA9"
    assert r3.region == "R1"
    assert r3.outlet_name == "King Buffet 168"
    assert r3.phone == "070 370550"
    assert r3.outlet_type == "ON"  # Horace normalized to ON
    assert r3.posm == "Calendar 1"
    assert r3.total_calendar == 1
    assert r3.sender_name == "គ្រឹះស្នា (Kriesna)🧑‍💼"

    # 4. ព្រះអាទិត្យ (Stock form with Khmer outlet name)
    r4 = reports[3]
    assert r4.dealer == "CA9"
    assert r4.region == "R1"
    assert r4.outlet_name == "ព្រះអាទិត្យ"
    assert r4.phone == ""
    assert r4.outlet_type == "ON"
    assert r4.posm == "Calendar 1"
    assert r4.total_calendar == 1
    assert r4.sender_name == "គ្រឹះស្នា (Kriesna)🧑‍💼"
