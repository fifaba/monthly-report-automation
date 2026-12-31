# data/raw — 放每月原始數據 · drop your raw exports here

**中文**：把門店／POS 導出的銷售明細放進這個資料夾，檔名隨意（建議 `門店銷售_2026-10.xlsx`）。同一個月可以放多個檔案（分店各導一份也行），腳本會自動合併。支援 `.xlsx` / `.xls` / `.csv`。

跑演示數據請在專案根目錄執行：`python tools/make_demo_data.py`（會在這裡生成 3 個月份共 3 個 Excel）。真實上線前請先清空本資料夾。

**English**: Put the store/POS sales exports in this folder; filenames are free-form (`store_sales_2026-10.xlsx` is a good pattern). Multiple files per month are merged automatically. Supported: `.xlsx` / `.xls` / `.csv`.

To try the demo, run `python tools/make_demo_data.py` from the project root — it writes three monthly Excel files here. Clear this folder before going live with real data.

> 二進位檔案（xlsx/csv）與 `output/` 已在 `.gitignore` 中排除，不會進版本庫。
> Binary files (xlsx/csv) and `output/` are excluded via `.gitignore` and are not committed.
