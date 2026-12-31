# Monthly Operations Report Automation — Delivery Note

> **Language**: [中文](delivery-note.zh.md) ｜ **English** (this file)

> English edition of [delivery-note.zh.md](delivery-note.zh.md). In case of any discrepancy, the Chinese version prevails.

**Supplier**: __________ ("Supplier")
**Client**: __________ ("Client")
**Delivery date**: ____ / ____ / 2026
**Version**: v1.0

---

## 1. Deliverables

| # | Item | Form | Purpose |
|---|---|---|---|
| 1 | Complete `monthly-report-automation/` folder | ZIP archive | Re-runnable reporting tool |
| 2 | `經營月報_YYYY-MM_*.xlsx` | Excel | Monthly main report (8 sheets, with charts) |
| 3 | `經營月報摘要_*.docx` | Word | One-page management summary |
| 4 | `異常清單_*.csv` | CSV | Data-quality checklist for entry/finance staff |
| 5 | `README.md` | Markdown / printout | One-page operating instructions |
| 6 | `docs/異常處理SOP.md` | Markdown / printout | How to handle dirty data |
| 7 | Screen recording | 10–15 min video | Handover and self-learning |
| 8 | Metric definition sheet | Sheet inside the Excel | Basis for acceptance and dispute resolution |

All files are placed in a single folder; the archive is named `monthly-report-automation_<client>_YYYYMMDD.zip`.

---

## 2. Scope

### Included

1. Reads the Client's Excel/CSV sales detail files (multiple files, multiple sheets, header not necessarily on row 1).
2. Automatically detects date, store, category, quantity, amount, order number and status columns, tolerating Traditional/Simplified Chinese, full-width characters and spacing differences.
3. Cleaning: total-row exclusion, date and amount normalisation, deduplication, refund identification, missing-field flags.
4. Metrics: net revenue, gross revenue, refund amount, orders, valid orders, AOV, refund rate, MoM, YoY, share, rank.
5. Output: cover findings, core KPIs, store comparison, category mix, daily trend, exception list, metric definitions, data sources — 8 sheets with native charts.
6. Word summary and exception-list CSV.
7. Automatic "period + timestamp" naming, raw-file archiving, and run logging.

### Excluded

1. Entry or correction of the Client's source data (Client responsibility — see section 5).
2. Accounting treatment, tax filing, or audit-level compliance conclusions.
3. API integration with POS/ERP/accounting systems (separate quotation).
4. Web or mobile dashboards, multi-user permissions, cloud deployment.
5. Category/store re-mapping decisions (e.g. whether "電子" and "電子產品" should be merged) — requires written Client confirmation and is quoted separately.
6. Business decisions behind the numbers (the report supplies metrics and rule-based prompts; decisions remain with the Client).

---

## 3. Acceptance criteria

All six must pass; each is signed off on the acceptance form.

1. **Runnable** — on a clean Client machine, following the README, a double-click produces the report without the Supplier being present.
2. **Traceable numbers** — for 3 stores × any 1 day, report figures match a manual recalculation from the source (differences caused by cleaning are permitted only if each one is listed in the exception list).
3. **Exceptions visible** — insert 1 blank date, 1 text amount and 1 duplicate order into the source; a rerun captures all three and states their locations.
4. **Stable reruns** — two consecutive runs produce identical metrics (timestamps and filenames may differ).
5. **Consistent definitions** — every figure on the 核心指標 sheet maps to a definition on 指標口徑, and matches what the Client confirmed.
6. **Handover-ready** — one nominated Client staff member can complete a monthly run and explain 5 core metrics without reading the code.

Acceptance window: 7 working days after delivery. Without written objection within that period, acceptance is deemed complete.

---

## 4. Use and maintenance

- **Frequency**: once a month after month-end close; roughly 10 seconds per run depending on volume.
- **Environment**: Windows 10/11 or macOS, Python 3.10+, no network required.
- **Maintenance boundary**: within 30 days of delivery, defects caused by Supplier code are fixed free of charge. Changes caused by Client data-format changes, metric-definition changes, or new stores/categories are treated as change requests.

---

## 5. Data quality responsibilities

| Item | Responsible party |
|---|---|
| Source data is genuine, complete and timely | Client |
| Advance notice of source column changes | Client |
| Reasonableness of cleaning rules | Supplier (definitions must be confirmed by Client) |
| Exceptions remaining after cleaning (already listed) | Used externally only after Client confirmation |
| Errors in report calculation logic | Supplier |

**Important**: the tool flags exceptions but **does not decide how the Client should treat them**. While "high" priority exceptions remain unresolved, that month's figures are not recommended for external reporting, banking or tax purposes.

---

## 6. Change requests

The following are treated as changes, quoted per occurrence (0.5–1 person-day each):

- A new data source (another system export, another file format).
- A new metric or a changed definition (e.g. refund rate by amount instead of by order count).
- A new dimension (by staff, channel or time band).
- A new output (e.g. an extra regional-manager version).
- API / database / cloud integration.

Process: written request → Supplier estimates effort and cost → mutual confirmation → implementation → merged into the next version.

---

## 7. Data security and confidentiality

1. All data is processed **locally** on the Client's machine; no network access, nothing uploaded to any cloud service.
2. The Supplier only works on the Client's premises or in an environment provided by the Client, and keeps no copy of Client data on personal devices.
3. After delivery the Supplier deletes the sample data used during development (written confirmation available on request).
4. Where personal data is involved (customer lists, staff payroll), a separate NDA applies and processing follows the Hong Kong Personal Data (Privacy) Ordinance (PDPO): collect only what is necessary, restrict purpose, define a retention period.
5. Report files themselves contain commercially sensitive information; setting an open password and limiting distribution is recommended.

---

## 8. Knowledge transfer

- One 60-minute online walkthrough (recorded), covering: placing data, running the script, reading the exception list, changing the three fields in `config.json`.
- Email/messaging support for 30 days after delivery (new features excluded).

---

## 9. Optional extensions (quoted separately)

1. **Reconciliation automation** — order table vs. settlement table, difference list + collection-letter draft.
2. **Inventory replenishment alerts** — safety stock + sales velocity → restock / slow-moving lists.
3. **Multi-store daily briefing** — previous-day summary for each store in management's inbox before 09:00.
4. **Quarterly business review** — metric interpretation and improvement recommendations on top of this report (advisory, per engagement).
5. **Attendance / payroll roll-up** — from clock-in exports to a monthly summary.
