# AI Verification & Error Ledger

| Date | Task | Prompt / Action Summary | What I Verified & How | Error Found? | Fix |
| :--- | :--- | :--- | :--- | :---: | :--- |
| 2026-12-03 | Raw CSV Profiling | Ran Python read-only CSV row/column check + Power Query profiler | Verified exact row counts & columns on local files | None | — |
| 2026-12-03 | Python One-Liner & Power Query Check | Fixed PowerShell 5.1 quoting bug + `1252` encoding default + Day 1 audit | Verified 99,441 orders (2,965 missing delivery dates), 99,224 reviews (98,673 unique `order_id`s), and `\ufeff` BOM on translation CSV | Other (PS quoting & raw line count) | Switched to `csv.reader` + `encoding='utf-8-sig'` and `65001: Unicode (UTF-8)` |