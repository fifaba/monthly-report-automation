# Data Quality SOP (for data-entry and finance staff)

> **Language**: [中文](data-quality-sop.zh.md) ｜ **English** (this file)

> English edition of [data-quality-sop.zh.md](data-quality-sop.zh.md).

At the end of a run the tool outputs an 異常清單 (exception list) sheet, and separately an `異常清單_*.csv`.
**Always work top-down: high → medium → low.**

Principle: **High priority means the revenue figure is wrong and must be cleared this month; medium affects attribution and detail and should be cleared within the month; low is a record, just confirm it.**

---

## 1. High priority (revenue is wrong — clear this month)

### 1.1 Missing or unparseable date

- **Symptom**: a row has no date, or an incomplete format such as 「十月五日」 or 「2026.10」.
- **Why it matters**: rows without a date are **excluded**, so revenue is understated.
- **What to do**:
  1. Use the "source file + original row number" in the list to locate the row.
  2. Confirm the transaction date with the person who raised the order and enter it as `YYYY-MM-DD`.
  3. Save and rerun: `python run_report.py --month 2026-10`.
- **Done when**: the item disappears from "high" and the valid-row count increases by one.

### 1.2 Missing or unparseable amount

- **Symptom**: the amount is 「待確認」, 「—」, 「N/A」, blank, or contains unexpected symbols (a `HK$` prefix is stripped automatically — no action needed).
- **What to do**: check the original receipt; if unsure, ask the person who raised the order. **Do not guess.**
- **Alternative**: if it genuinely cannot be verified, delete the row and record why — better than inserting a wrong number.

---

## 2. Medium priority (affects attribution and detail — clear within the month)

### 2.1 Missing store

- The record goes into 「未填寫」, which looks like an extra store in the report.
- Fix: identify the store (from the order-number pattern or by asking), and fill it in. Temporary counters (e.g. 「海港城臨時櫃」) should be kept — they really are a new outlet.

### 2.2 Missing order number

- Impact: the row **does not count towards the order count** but **does count towards revenue**, so AOV is overstated.
- Fix: add the order number. If none exists (e.g. a handwritten order not yet in the system), add a temporary ID `TMP-date-sequence` in the source table and note it.

### 2.3 Amount above threshold

- Default threshold is 200,000 (`config.json → outlier.amount_max`). Exceeding it is not necessarily an error — it may be a genuine large order.
- Fix: confirm whether a large order exists.
  - Yes: leave it, but mention it in the monthly meeting so the owner doesn't treat it as an entry error.
  - No: correct the amount.

---

## 3. Low priority (confirm and move on)

| Type | What the tool already did | What you do |
|---|---|---|
| Total / subtotal rows | Excluded automatically | Nothing; if frequent, ask the exporter to remove them |
| Duplicate records | Keeps the first, drops the rest | Spot-check 1–2 to make sure they weren't two different orders with the same amount |
| Negative amounts (refunds) | Tagged as refunds, deducted from revenue | Confirm whether refund reasons need separate reporting |
| Abnormal quantity | Excluded from unit count, amount kept | Confirm it isn't a typo (e.g. 9999) |
| Missing category | Grouped as 「未分類」 | Fill in; category share is distorted otherwise |
| Inconsistent category names | Grouped by literal text (「美妝」 and 「美妝護理」 stay separate) | Standardise naming, otherwise the share is split |

---

## 4. Monthly routine (worth pinning next to the finance PC)

1. On the first working day after close, export each store/channel's sales detail into `data/raw/`.
2. Run the script.
3. Open the exception list:
   - "high" = 0 → go to step 4;
   - "high" > 0 → fix item by item as above, rerun, repeat until zero.
4. Reconcile three figures — net revenue, order count, refund amount — against the POS daily close (a difference under 1% is acceptable, and must be explainable).
5. Distribute: Excel to ops/owner, Word summary to management, CSV for the record.
6. The month's files are already archived by the script under `output/_原始數據存檔/YYYY-MM/`.

---

## 5. Three hard rules

1. **Never hand-edit numbers in the report.** The next rerun overwrites them and nobody knows they were changed.
2. **Never delete a whole batch of data just to clear a "high" item.** Ask first, delete second, and record the reason in the exception list.
3. **When definitions are disputed, the 指標口徑 sheet wins.** To change a definition, have the owner change `config.json` — not agree it verbally in a group chat.
