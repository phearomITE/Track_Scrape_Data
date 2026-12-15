# Banner mart data dictionary

| Column | Definition |
|---|---|
| date | Cambodia-local report date |
| region | Standardized region code |
| dealer_code | Standardized dealer code |
| outlet_name | Retained source outlet name |
| outlet_type | Standardized outlet type |
| phone | Digits/plus normalized phone |
| sender_name | Sender of the earliest retained Telegram report |
| banner | Original Banner field text |
| banner_name | Official normalized banner name |
| banner_quantity | Positive installed-banner quantity |
| latitude / longitude | Source coordinates |
| open_map | Google Maps link generated from coordinates |

`Wurkz Special Volleyball cup` and `Wurkz Special volleyball cup 1` are
promotional items, not banners; both contribute zero.

## Forwarded sender and wide output

For a Telegram message marked `Forwarded from`, `sender_name` is the original
forwarded author shown by Telegram. Direct reports continue to use the direct
sender. The five guideline/reference accounts remain in Banner Tracking and
are filtered only from outputs whose business rule explicitly excludes them.

`gold.vw_banner_wide` provides one retained report per row with Region, Dealer,
Outlet, Phone, raw Banner, coordinates, Open Map, Sender, Raw, Day, Month, and
the 15 official banner quantity columns. Export it locally with:

```powershell
.\run_local_warehouse.bat export-wide
```
