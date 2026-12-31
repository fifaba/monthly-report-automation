# 月度經營報表自動化 · Monthly Ops Report Automation

**語言 / Language**：**中文**（本檔）｜[English](README.en.md)　·　[中英雙語首頁](README.md)

把門店月結從「手工複製貼上 1.5–2 個工作日」變成「一鍵 10 秒出表」，同時自動產出異常清單與給管理層的一頁摘要。

寫給**不懂編程**的運營／財務同事用：放數據 → 雙擊 → 收報表。全程在本機執行，不聯網、不上雲、不需要數據庫。

---

## 一、快速開始（3 步）

```bash
# 1. 安裝依賴（Python 3.10+）
pip install -r requirements.txt

# 2. 生成演示數據（3 個月的門店銷售 Excel，內含 10 類常見髒數據）
python tools/make_demo_data.py

# 3. 出報表
python run_report.py
```

也可以直接雙擊 `一鍵生成月報.bat`（Windows）或執行 `sh 一鍵生成月報.sh`（macOS / Linux）。

常用參數：

| 指令 | 作用 |
|---|---|
| `python run_report.py` | 自動取數據裡最新的月份 |
| `python run_report.py --month 2026-09` | 指定月份 |
| `python run_report.py --no-word` | 只出 Excel，不出 Word |

換成真實數據時：清空 `data/raw/`，把門店／POS 導出的明細放進去（`.xlsx` / `.xls` / `.csv`，可多檔多工作表），再跑一次即可。

---

## 二、輸出什麼（`output/`）

| 檔案 | 給誰 | 內容 |
|---|---|---|
| `經營月報_YYYY-MM_*.xlsx` | 老闆／運營 | 主報表，8 個工作表，含原生圖表 |
| `經營月報摘要_YYYY-MM_*.docx` | 管理層 | 一頁摘要＋4–6 條自動結論 |
| `異常清單_YYYY-MM_*.csv` | 錄入／財務 | 每條髒數據的位置、原值、建議處理 |
| `運行日誌_*.log` | 維護人 | 每次執行的完整記錄 |
| `_原始數據存檔/YYYY-MM/` | 歸檔 | 當月原始檔自動副本 |

Excel 的 8 個工作表：

| 工作表 | 給誰看 | 內容 |
|---|---|---|
| 封面 | 老闆 | 期間、數據處理量、4–6 條核心要點（自動生成） |
| 核心指標 | 老闆／運營 | 淨營收、營收總額、退款、訂單數、客單價、退款率、件數，含環比與同比 |
| 門店對比 | 運營 | 各店營收、客單價、退款率、環比、佔比、排名＋條形圖 |
| 品類結構 | 採購／運營 | 品類營收、佔比、客單價 |
| 日趨勢 | 運營 | 每日營收與訂單走勢圖，一眼看出異常日 |
| 異常清單 | 財務／錄入 | 按嚴重度（高／中／低）排序的髒數據清單 |
| 指標口徑 | 所有人 | 每個數字的計算方式，驗收與交接依據 |
| 數據來源 | 運營 | 讀了哪些檔、各自多少筆、跳過了什麼 |

---

## 三、專案結構

```
monthly-report-automation/
├── run_report.py            # 唯一入口
├── config.json              # 公司名、列名對應、異常閾值、目標
├── requirements.txt
├── 一鍵生成月報.bat / .sh    # 雙擊運行
├── core/
│   ├── config.py            # 配置讀取、繁簡異體字歸一化
│   ├── loader.py            # 掃描目錄、自動定位表頭（表頭可以在第 3 行）
│   ├── cleaner.py           # 類型轉換、髒數據識別、去重、退款標記
│   ├── metrics.py           # 指標計算與規則型結論
│   └── render.py            # Excel（openpyxl 原生圖表）與 Word（python-docx）
├── tools/make_demo_data.py  # 生成演示數據（客戶交付時可刪）
├── tests/smoke_test.py      # 端到端煙霧測試
├── data/raw/                # ← 每月把原始表放這裡
├── output/                  # ← 報表輸出、日誌、原始數據存檔
└── docs/                    # 交付說明、異常處理 SOP、作品集案例卡（中英對照）
```

---

## 四、驗證狀態（2026-12-31 實測）

| 檢查項 | 結果 |
|---|---|
| 環境 | Python 3.13.16 / pandas 3.1.2 / openpyxl 3.1.5 / python-docx |
| `python run_report.py` | 通過，退出碼 0，約 3 秒 |
| Excel 結構 | 8 個工作表、2 張原生圖表（門店條形圖、日趨勢折線圖） |
| 讀數與清洗 | 1,906 筆 → 有效 1,901 筆（排除合計行 1、空日期 1、文字金額 1、重複 2） |
| 異常捕獲 | 10 條，高優先級 2 條，全部定位到檔案＋行號 |
| 重跑一致性 | 連跑兩次，淨營收／訂單數／客單價完全一致 |
| 指定月份 | `--month 2026-09` 通過（淨營收 1,603,800） |
| 只出 Excel | `--no-word` 通過，不產生 docx |
| 錯誤處理 | 空輸入目錄、無數據月份均回中文提示並退出碼 1 |
| `tests/smoke_test.py` | 19 項全部通過 |

演示數據跑出的 2026-10 結果：淨營收 **HK$1,895,670**、697 單、客單價 **HK$2,732**、退款率 **0.4%**、異常 10 條（高 2 條）。

> 本次整理時修掉一個真實 bug：`tools/make_demo_data.py` 在 pandas 3 下把 Excel 日期序列號（float）寫進 datetime 欄位會拋 `TypeError`，已改為先 `astype(object)`，並補上 `tests/smoke_test.py` 防止回歸。

---

## 五、換一家公司只改 `config.json` 三個地方

1. `company`：改成客戶公司名。
2. `column_aliases`：把客戶實際的列名加進對應欄位（例如客戶寫「實收」而不是「實收金額」；繁簡、全角、空格差異系統會自動歸一化）。
3. `targets.monthly_revenue`：改成該客戶的月目標，用於算達成率。

其他不用動。門店叫「XX分店」而不是「門店」，也只要把「分店」加進 `column_aliases.store`。

---

## 六、常見問題

| 現象 | 原因 | 處理 |
|---|---|---|
| 提示「所有文件都沒識別出有效表頭」 | 列名跟預期不一致 | 在 `config.json → column_aliases` 加入實際列名 |
| 某個檔被「跳過」 | 該檔沒有「日期＋金額」兩列，或是空表 | 確認是不是把匯總表／說明表放進來了 |
| 數字明顯不對 | 高優先級異常未處理 | 打開異常清單，先處理「高」條目再重跑 |
| 打不開 `.xls` 老格式 | 缺 xlrd | 用 Excel 另存為 `.xlsx`，或 `pip install xlrd` |
| 中文亂碼（Windows 控制台） | 終端不是 UTF-8 | `set PYTHONUTF8=1` 或直接用 `.bat`（已設 `chcp 65001`） |

**任何時候都不要手工改報表裡的數字**——下次重跑會被覆蓋。要改就改 `config.json` 或源數據，然後重跑。

---

## 七、已知限制

- 只掃描 `data/raw/` 一層目錄，不遞歸子資料夾。
- 同一目錄放多個月份時，只按 `--month` 或最新月份出報告，不做多月合併。
- 輸出 Excel、Word、CSV，不直接產生 PDF（需要時自行用 Office「另存為 PDF」）。
- 退款率的預設口徑是「退款單數 ÷ 總訂單數」，如要改金額口徑請改 `core/metrics.py` 並同步「指標口徑」工作表。

---

## 八、文檔（中英對照）

| 中文 | English |
|---|---|
| [docs/delivery-note.zh.md](docs/delivery-note.zh.md) | [docs/delivery-note.en.md](docs/delivery-note.en.md) |
| [docs/data-quality-sop.zh.md](docs/data-quality-sop.zh.md) | [docs/data-quality-sop.en.md](docs/data-quality-sop.en.md) |
| [docs/portfolio-case-card.zh.md](docs/portfolio-case-card.zh.md) | [docs/portfolio-case-card.en.md](docs/portfolio-case-card.en.md) |

---

## 九、授權

[MIT](LICENSE)。演示數據為模擬數據，不含任何真實客戶資料。
