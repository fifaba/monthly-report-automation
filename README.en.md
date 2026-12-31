# Monthly Ops Report Automation

**Language**: [中文](README.zh.md) ｜ **English** (this file)　·　[Bilingual landing page](README.md)

Turns a multi-store monthly close from **1.5–2 working days of manual copy-paste** into a **one-click, ~10-second report**, with an automatic data-quality exception list and a one-page management summary.

Built for non-technical ops and finance staff: **drop the data in → run it → collect the report**. Everything runs locally — no network, no cloud, no database.

---

## 1. Quick start (3 steps)

```bash
# 1. Install dependencies (Python 3.10+)
pip install -r requirements.txt

# 2. Generate demo data (3 months of store sales, seeded with 10 kinds of real-world dirty data)
python tools/make_demo_data.py

# 3. Build the report
python run_report.py
```

On Windows you can also just double-click `一鍵生成月報.bat`; on macOS / Linux run `sh 一鍵生成月報.sh`.

| Command | What it does |
|---|---|
| `python run_report.py` | Uses the latest month found in the data |
| `python run_report.py --month 2026-09` | Builds a specific month |
| `python run_report.py --no-word` | Excel only, no Word summary |

To use real data: clear `data/raw/`, drop in the store/POS exports (`.xlsx` / `.xls` / `.csv`, multiple files and sheets are merged automatically), and run again.

---

## 2. Outputs (`output/`)

| File | Audience | Content |
|---|---|---|
| `經營月報_YYYY-MM_*.xlsx` | Owner / ops | Main workbook, 8 sheets, native charts |
| `經營月報摘要_YYYY-MM_*.docx` | Management | One-page summary + 4–6 auto-generated findings |
| `異常清單_YYYY-MM_*.csv` | Data entry / finance | Every dirty record with location, raw value, suggested fix |
| `運行日誌_*.log` | Maintainer | Full run log |
| `_原始數據存檔/YYYY-MM/` | Archive | Automatic copy of that month's raw files |

The workbook's 8 sheets:

| Sheet | Audience | Content |
|---|---|---|
| 封面 (Cover) | Owner | Period, processing volume, 4–6 auto-generated key findings |
| 核心指標 (Core KPIs) | Owner / ops | Net revenue, gross, refunds, orders, AOV, refund rate, units — with MoM and YoY |
| 門店對比 (Store comparison) | Ops | Revenue, AOV, refund rate, MoM, share, rank per store + bar chart |
| 品類結構 (Category mix) | Buying / ops | Category revenue, share, AOV |
| 日趨勢 (Daily trend) | Ops | Daily revenue and order count line chart |
| 異常清單 (Exception list) | Finance / data entry | Dirty records sorted by severity (high / medium / low) |
| 指標口徑 (Metric definitions) | Everyone | How each number is calculated — the acceptance and handover reference |
| 數據來源 (Data sources) | Ops | Which files were read, how many rows each, what was skipped |

---

## 3. Project layout

```
monthly-report-automation/
├── run_report.py            # single entry point
├── config.json              # company name, column aliases, outlier thresholds, targets
├── requirements.txt
├── 一鍵生成月報.bat / .sh    # double-click launchers
├── core/
│   ├── config.py            # config loading, Traditional/Simplified Chinese normalisation
│   ├── loader.py            # directory scan, automatic header detection (header may be on row 3)
│   ├── cleaner.py           # type casting, dirty-data detection, dedup, refund tagging
│   ├── metrics.py           # KPI computation and rule-based findings
│   └── render.py            # Excel (openpyxl native charts) and Word (python-docx)
├── tools/make_demo_data.py  # demo data generator (can be removed for client delivery)
├── tests/smoke_test.py      # end-to-end smoke test
├── data/raw/                # ← put the monthly raw exports here
├── output/                  # ← reports, logs, archived raw files
└── docs/                    # delivery note, data-quality SOP, portfolio case card (bilingual)
```

---

## 4. Verification status (measured 2026-12-31)

| Check | Result |
|---|---|
| Environment | Python 3.13.16 / pandas 3.1.2 / openpyxl 3.1.5 / python-docx |
| `python run_report.py` | Pass, exit code 0, ~3 s |
| Excel structure | 8 sheets, 2 native charts (store bar chart, daily trend line) |
| Load & clean | 1,906 rows → 1,901 valid (excluded: 1 total row, 1 blank date, 1 text amount, 2 duplicates) |
| Exception capture | 10 issues, 2 high priority, all located by file + row number |
| Rerun stability | Two consecutive runs produce identical net revenue / orders / AOV |
| Specific month | `--month 2026-09` passes (net revenue 1,603,800) |
| Excel only | `--no-word` passes, no docx produced |
| Error handling | Empty input folder and month without data both return a clear message and exit code 1 |
| `tests/smoke_test.py` | All 19 checks pass |

Demo result for 2026-10: **net revenue HK$1,895,670**, 697 orders, AOV **HK$2,732**, refund rate **0.4%**, 10 exceptions (2 high).

> One real bug was fixed while preparing this repo: `tools/make_demo_data.py` raised `TypeError` under pandas 3 when writing an Excel date serial (float) into a `datetime64` column. It now casts to `object` first, and `tests/smoke_test.py` guards against regressions.

---

## 5. Adapting to another company: 3 fields in `config.json`

1. `company` — the client's company name.
2. `column_aliases` — add the client's actual column names to the matching field (e.g. they write 「實收」 instead of 「實收金額」; Traditional/Simplified, full-width characters and spaces are normalised automatically).
3. `targets.monthly_revenue` — the client's monthly target, used for the attainment rate.

Nothing else needs to change. If stores are named 「XX分店」 instead of 「門店」, just add 「分店」 to `column_aliases.store`.

---

## 6. Troubleshooting

| Symptom | Cause | Fix |
|---|---|---|
| "All files failed header detection" | Column names don't match | Add the real names to `config.json → column_aliases` |
| A file is "skipped" | No date + amount column pair, or an empty sheet | Check whether a summary/README sheet was placed in `data/raw/` |
| Numbers look wrong | High-priority exceptions unhandled | Open the exception list, clear the "high" items, rerun |
| `.xls` won't open | `xlrd` missing | Save as `.xlsx`, or `pip install xlrd` |
| Garbled Chinese in the Windows console | Terminal isn't UTF-8 | `set PYTHONUTF8=1`, or use the `.bat` (it sets `chcp 65001`) |

**Never edit numbers inside the generated report by hand** — the next run overwrites them. Change `config.json` or the source data, then rerun.

---

## 7. Known limitations

- Scans only the top level of `data/raw/`; sub-folders are not traversed.
- Multiple months in one folder: a single month is reported (`--month` or the latest), no multi-month merge.
- Outputs Excel, Word and CSV; PDF is not generated (export from Office if needed).
- Refund rate defaults to "refund orders ÷ total orders"; switching to an amount-based definition means editing `core/metrics.py` and the 指標口徑 sheet together.

---

## 8. Documentation (bilingual)

| Chinese | English |
|---|---|
| [docs/delivery-note.zh.md](docs/delivery-note.zh.md) | [docs/delivery-note.en.md](docs/delivery-note.en.md) |
| [docs/data-quality-sop.zh.md](docs/data-quality-sop.zh.md) | [docs/data-quality-sop.en.md](docs/data-quality-sop.en.md) |
| [docs/portfolio-case-card.zh.md](docs/portfolio-case-card.zh.md) | [docs/portfolio-case-card.en.md](docs/portfolio-case-card.en.md) |

---

## 9. License

[MIT](LICENSE). The demo data is simulated and contains no real client information.
