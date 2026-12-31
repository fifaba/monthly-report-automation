# Portfolio Case Card — Monthly Ops Report Automation

> **Language**: [中文](portfolio-case-card.zh.md) ｜ **English** (this file)

> English edition of [portfolio-case-card.zh.md](portfolio-case-card.zh.md).

---

## One-liner

Turned a multi-store monthly close from **two days of manual copy-paste** into **a one-click 10-second report**, with an automatic data-quality list and a management summary.

---

## Problem (Before)

- Four stores' POS exports had inconsistent formats: amounts with `HK$` and thousands separators, dates as Excel serial numbers or slash-separated, and total rows mixed into the detail.
- Finance merged three files by hand, cleaned, calculated and charted every month — about 1.5–2 working days.
- Errors were caught by eye: duplicates and blank dates slipped through, so the monthly report disagreed with the POS daily close.

## Approach (How)

1. **One entry point** — drop all raw files into one folder; the script auto-detects where the header is (even on row 3) and matches column names across Traditional/Simplified Chinese and spacing variants.
2. **Rule-based cleaning** — amounts, dates and quantities are cast to proper types; total rows excluded; duplicates removed on date + store + order number + amount + category; negative amounts and "refund/return" statuses tagged as refunds.
3. **Make exceptions visible** — rather than silently "fixing" data, the tool outputs an exception list (severity / file / row / raw value / suggested fix) for a human to confirm.
4. **Lock the definitions** — 8 metrics are written into the 指標口徑 (metric definitions) sheet so the definitions can't drift month to month.
5. **Deliver something usable** — Excel with native charts, a Word summary, a CSV exception list, automatic month+timestamp naming, raw-file archiving, and a run log.

## Result (After)

| Metric | Before | After |
|---|---|---|
| Monthly close effort | 1.5–2 working days | ~10 s run + 30 min exception review |
| Data errors | By eye, 5–10 missed per month | Every item located in the list; 10 caught in the demo month |
| Report consistency | Different per person | Definitions fixed, reruns identical |
| What management gets | A pile of Excel files | One-page summary + 4–6 auto-generated findings (target attainment, MoM, concentration, refunds) |

(Demo data: October 2026, 4 stores plus one temporary counter, net revenue HK$1,895,670, 697 orders, AOV HK$2,732, refund rate 0.4%.)

## Stack

Python 3.10 · pandas (multi-file reading, cleaning, pivoting) · openpyxl (formatting, native charts) · python-docx (Word summary) · standard-library `logging` (run log)

Deliberately excludes: scrapers, databases, cloud services, front-end — **the complexity ceiling is set by what a non-technical colleague can maintain**.

## How to tell it in 90 seconds

> "When I was running operations, month-end was painful because four stores' POS exports never looked alike, so everything had to be cleaned by hand. I broke it into three steps: load, clean, output. The hard part wasn't the code — it was **fixing the definitions first**: how net revenue is calculated, whether refund rate is by order or by amount. Agree it with finance, write it into the definitions sheet, and you stop arguing every month. Then I surfaced dirty data as an exception list instead of silently fixing it, because operations has to be able to explain every number. The result: two days became ten minutes, and the finance colleague can run it herself. I deliberately didn't build a system — small and mid-sized firms have nobody to maintain one; an Excel that runs on a double-click is what they'll actually use."

## Likely follow-up questions

**Q: Why not use a BI tool (Power BI / Tableau) directly?**
A: For SMEs the data lives in Excel and the format changes monthly; a BI tool needs data modelling first, which is heavier. Standardise with a script first — if they move to BI later, this cleaning layer is reusable as-is.

**Q: Won't the exception list become a table nobody reads?**
A: That's why it's graded in three levels: only 2–3 high-priority items actually move the revenue, low ones are just records. In practice finance only reads "high" and clears it in 30 minutes.

**Q: How do you ensure correctness?**
A: Three mechanisms — fixed definitions, an exception list that exposes problems, and identical reruns (one of the acceptance criteria). There is no "silent correction": every excluded record is listed.

**Q: Can this be reused for another company?**
A: The core is a three-layer structure: configuration (column mapping, targets) → cleaning rules → report template. Switching company means changing three fields in `config.json`; the code doesn't change. I've validated that assumption against a second industry's data.

## Next version ideas

- Reconciliation module (orders vs. settlements → difference list + collection letter)
- Multi-store daily briefing (auto-emailed to the regional manager each morning)
- Quarterly diagnostic report (metric interpretation + improvement recommendations)
