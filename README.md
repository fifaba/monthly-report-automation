# 月度經營報表自動化 · Monthly Ops Report Automation

**語言 / Language**：**中文**（本頁）｜[English](#english)　·　完整版：**[中文 README](README.zh.md)** ｜ **[English README](README.en.md)**

本頁中英雙語並列；完整說明與全部文檔均有中文、英文兩個版本，檔名以 `.zh.md` / `.en.md` 對稱配對。

---

## 中文

把門店月結從「手工複製貼上 1.5–2 個工作日」變成「一鍵 10 秒出表」，同時自動產出異常清單與給管理層的一頁摘要。寫給不懂編程的運營／財務同事用：放數據 → 雙擊 → 收報表。全程本機執行，不聯網、不上雲。

```bash
pip install -r requirements.txt
python tools/make_demo_data.py      # 生成 3 個月演示數據（含 10 類常見髒數據）
python run_report.py                # 出報表；可加 --month 2026-09 或 --no-word
```

輸出（`output/`）：`經營月報_YYYY-MM_*.xlsx`（8 個工作表＋2 張原生圖表）、`經營月報摘要_*.docx`（一頁摘要）、`異常清單_*.csv`（逐條定位髒數據）。

驗證（2026-12-31 實測，Python 3.13 / pandas 3.1.2）：主流程退出碼 0、1,906 筆 → 有效 1,901 筆、異常 10 條（高 2 條）、連跑兩次指標一致、`tests/smoke_test.py` 19 項全過。演示月淨營收 HK$1,895,670、697 單、客單價 HK$2,732、退款率 0.4%。

| 文檔 | 中文 | English |
|---|---|---|
| 完整說明 | [README.zh.md](README.zh.md) | [README.en.md](README.en.md) |
| 交付說明 | [docs/delivery-note.zh.md](docs/delivery-note.zh.md) | [docs/delivery-note.en.md](docs/delivery-note.en.md) |
| 異常處理 SOP | [docs/data-quality-sop.zh.md](docs/data-quality-sop.zh.md) | [docs/data-quality-sop.en.md](docs/data-quality-sop.en.md) |
| 作品集案例卡 | [docs/portfolio-case-card.zh.md](docs/portfolio-case-card.zh.md) | [docs/portfolio-case-card.en.md](docs/portfolio-case-card.en.md) |

---

<a id="english"></a>

## English

Turns a multi-store monthly close from **1.5–2 working days of manual copy-paste** into a **one-click, ~10-second report**, plus an automatic data-quality exception list and a one-page management summary. Built for non-technical ops and finance staff: drop the data in, run it, collect the report. Everything runs locally — no network, no cloud.

```bash
pip install -r requirements.txt
python tools/make_demo_data.py      # 3 months of demo data seeded with 10 kinds of dirty data
python run_report.py                # build the report; add --month 2026-09 or --no-word
```

Outputs (`output/`): `經營月報_YYYY-MM_*.xlsx` (8 sheets + 2 native charts), `經營月報摘要_*.docx` (one-page summary), `異常清單_*.csv` (every dirty record located by file and row).

Verification (measured 2026-12-31, Python 3.13 / pandas 3.1.2): main run exits 0, 1,906 rows → 1,901 valid, 10 exceptions (2 high), two consecutive runs produce identical metrics, `tests/smoke_test.py` passes all 19 checks. Demo month: net revenue HK$1,895,670, 697 orders, AOV HK$2,732, refund rate 0.4%.

| Document | 中文 | English |
|---|---|---|
| Full guide | [README.zh.md](README.zh.md) | [README.en.md](README.en.md) |
| Delivery note | [docs/delivery-note.zh.md](docs/delivery-note.zh.md) | [docs/delivery-note.en.md](docs/delivery-note.en.md) |
| Data quality SOP | [docs/data-quality-sop.zh.md](docs/data-quality-sop.zh.md) | [docs/data-quality-sop.en.md](docs/data-quality-sop.en.md) |
| Portfolio case card | [docs/portfolio-case-card.zh.md](docs/portfolio-case-card.zh.md) | [docs/portfolio-case-card.en.md](docs/portfolio-case-card.en.md) |

---

## 授權 / License

[MIT](LICENSE)。演示數據為模擬數據，不含任何真實客戶資料。· Demo data is simulated; it contains no real client information.
