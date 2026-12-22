# Power BI semantic model

Connect Power BI PostgreSQL DirectQuery or Import mode to:

- `gold.vw_banner_reporting`: canonical banner detail at one banner type per retained report.
- `gold.vw_banner_wide`: one canonical report per row with the 15 banner columns.
- `gold.vw_banner_target_vs_actual`: monthly dealer target, actual, variance, and achievement.
- `gold.vw_duplicate_banner_reports`: excluded later Telegram reports for audit.
- `gold.vw_powerbi_data_quality`: pipeline quality evidence.

Use `target_month` with `dealer_code` as the target grain. Actuals come only
from canonical Gold facts; never sum Silver records directly.

Relationships for target reporting:

- `Dim Date[Date]` (1) to `Target vs Actual[target_month]` (*)
- `Dim Dealer[Dealer]` (1) to `Target vs Actual[dealer_code]` (*)

Use single-direction filtering from each dimension. Do not directly relate the
target view to `gold vw_banner_wide`.
