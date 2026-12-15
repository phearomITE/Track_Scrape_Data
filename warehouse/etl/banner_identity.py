"""Apply the shared Excel identity selector to current Silver records."""
from sqlalchemy import text
from banner_tracker.banner_identity import select_banner_reports


def refresh_banner_identity(connection):
    forms = [dict(row) for row in connection.execute(text("""
        SELECT f.* FROM silver.banner_form f
        LEFT JOIN silver.telegram_group g USING(group_id)
        WHERE f.is_reportable_banner AND (g.group_id IS NULL OR g.is_active)
          AND (g.group_id IS NULL
               OR ((f.submitted_at AT TIME ZONE 'Asia/Phnom_Penh')::date <= DATE '2026-08-18'
                   AND g.source_kind='BANNER_MAPPING')
               OR ((f.submitted_at AT TIME ZONE 'Asia/Phnom_Penh')::date >= DATE '2026-08-19'
                   AND g.source_kind='EXECUTION'))
    """)).mappings()]
    details = [dict(row) for row in connection.execute(text("""
        SELECT group_id,message_id,banner_name,quantity,status FROM silver.banner_detail
        WHERE status IN ('OK','SPECIAL')
    """)).mappings()]
    kept, duplicates = select_banner_reports(forms, details)
    connection.execute(text("""UPDATE silver.banner_form
        SET is_canonical_banner=false,canonical_group_id=NULL,canonical_message_id=NULL"""))
    values = [{"g":f["group_id"], "m":f["message_id"], "keep":True,
               "kg":f["group_id"], "km":f["message_id"]} for f in kept]
    values += [{"g":d["form"]["group_id"], "m":d["form"]["message_id"], "keep":False,
                "kg":d["kept"]["group_id"], "km":d["kept"]["message_id"]} for d in duplicates]
    statement = text("""UPDATE silver.banner_form SET is_canonical_banner=:keep,
        canonical_group_id=:kg,canonical_message_id=:km WHERE group_id=:g AND message_id=:m""")
    for offset in range(0,len(values),5000):
        connection.execute(statement, values[offset:offset+5000])
    return {"canonical_reports":len(kept), "duplicate_reports":len(duplicates)}
