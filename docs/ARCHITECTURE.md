# Banner-only architecture

```mermaid
flowchart TD
 T[Telegram Execution groups] --> P[Banner parser]
 X[Historical Banner Mapping / Excel base] --> O[SQLite operational store]
 P --> O
 O --> E[Banner-only incremental ETL]
 E --> B[Bronze raw lineage]
 B --> S[Silver integrated Banner data]
 S --> G[Gold Banner star schema]
 G --> BI[Power BI / SQL / CSV]
 E --> C[Audit, quality, reconciliation]
```

Operational SQLite remains responsible for collecting messages. PostgreSQL is
historical, centralized, integrated, mostly read-oriented, and optimized for
Banner analysis. The fact grain is one Telegram Banner form × normalized Banner
type. All layers retain group ID and message ID for lineage.

