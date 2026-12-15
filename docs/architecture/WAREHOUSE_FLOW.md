# Production warehouse flow

Telegram and the local SQLite operational store are source systems. The ETL
copies every distinct source version to append-only `bronze.source_record_history`
and keeps a latest-state Bronze table for deterministic reruns. Silver converts
types, standardizes names and phones, loads monthly dealer targets, and records
rejected tokens in Quarantine. Gold creates conformed Date, Dealer, Employee,
Outlet, and Banner dimensions plus installation and target facts.

Canonical report identity is report date, dealer, normalized outlet name, the
complete sorted banner/quantity/status signature, and GPS distance within 20
metres. Phone and sender are deliberately excluded. The earliest Telegram
timestamp/message is retained; all later nearby matches appear in
`gold.vw_duplicate_banner_reports`. Locations more than 20 metres apart or
different banner quantities remain separate facts.

This makes the warehouse structured, integrated, historical, non-volatile at
Bronze-history level, and subject-oriented around banner installation performance.

## August 2026 authoritative history

`reference/All Banner Tracking-01 to 31-Aug-2026.xlsx` is the approved cleaned
source for August. The ETL loads its 2,735 report rows and normalized brand
quantities directly into Bronze history, replaces only the August slice in
Silver, and then rebuilds canonical Gold facts. Operational SQLite August rows
remain in Bronze for lineage but are excluded from Silver while this approved
file is active, so corrected rows are never added on top of raw rows.
