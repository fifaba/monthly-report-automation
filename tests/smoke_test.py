# -*- coding: utf-8 -*-
"""端到端煙霧測試：把專案複製到臨時目錄 → 生成演示數據 → 連跑兩次 → 校驗數字。

用法：
    python tests/smoke_test.py

退出碼 0 表示全部通過；任何一項失敗會印出實際值與期望值。
測試不會改動 repo 內的 data/raw 與 output/。
"""
import csv
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
COPY_ITEMS = [
    "run_report.py", "config.json", "core", "tools",
    "一鍵生成月報.bat", "一鍵生成月報.sh",
]

# 演示數據（tools/make_demo_data.py，隨機種子固定）跑出來的標準答案
EXPECT = {
    "讀取筆數": 1906,
    "有效筆數": 1901,
    "淨營收": 1895670,
    "訂單數": 697,
    "客單價": 2732,          # 顯示為整數，實際值 2731.86…
    "異常條目": 10,
    "高優先級": 2,
    "工作表數": 8,
}
EXPECT_SHEETS = ["封面", "核心指標", "門店對比", "品類結構", "日趨勢", "異常清單", "指標口徑", "數據來源"]

FAILS = []


def check(name, cond, detail=""):
    if cond:
        print(f"  PASS  {name}")
    else:
        print(f"  FAIL  {name}  {detail}")
        FAILS.append(name)


def run_py(cwd, *args):
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    return subprocess.run(
        [sys.executable, *args], cwd=str(cwd), capture_output=True,
        text=True, encoding="utf-8", errors="replace", env=env,
    )


def latest(pattern_dir, prefix, suffix):
    files = sorted(Path(pattern_dir).glob(f"{prefix}*{suffix}"))
    if not files:
        raise AssertionError(f"找不到輸出檔案：{prefix}*{suffix}（目錄 {pattern_dir}）")
    return files[-1]


def core_metrics(xlsx):
    """從「核心指標」工作表讀出關鍵數字（不依賴終端輸出格式）。"""
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    ws = wb["核心指標"]
    want = {"淨營收": "淨營收", "訂單數": "訂單數", "客單價": "客單價"}
    got = {}
    for r in range(4, ws.max_row + 1):
        label = str(ws.cell(r, 1).value or "")
        for key, token in want.items():
            if label.startswith(token) and key not in got:
                got[key] = ws.cell(r, 2).value
    return got, wb.sheetnames


def main():
    tmp = Path(tempfile.mkdtemp(prefix="monthly_report_smoke_"))
    pkg = tmp / "pkg"
    pkg.mkdir()
    for item in COPY_ITEMS:
        src = ROOT / item
        if src.is_dir():
            shutil.copytree(src, pkg / item)
        else:
            shutil.copy2(src, pkg / item)

    print(f"[1/5] 工作目錄：{pkg}")

    print("[2/5] 生成演示數據")
    r = run_py(pkg, "tools/make_demo_data.py")
    check("make_demo_data.py 執行成功", r.returncode == 0, (r.stderr or "")[-300:])
    check("生成 3 個原始 Excel", len(list((pkg / "data" / "raw").glob("*.xlsx"))) == 3)

    print("[3/5] 第一次生成月報")
    r1 = run_py(pkg, "run_report.py")
    check("run_report.py 執行成功", r1.returncode == 0, (r1.stderr or "")[-300:])
    xlsx1 = latest(pkg / "output", "經營月報_2026-10_", ".xlsx")
    docx1 = latest(pkg / "output", "經營月報摘要_2026-10_", ".docx")
    csv1 = latest(pkg / "output", "異常清單_2026-10_", ".csv")
    check("產出 Excel", xlsx1.is_file() and xlsx1.stat().st_size > 10000)
    check("產出 Word", docx1.is_file() and docx1.stat().st_size > 10000)

    m1, sheets = core_metrics(xlsx1)
    check("工作表數量 8 且順序正確", sheets == EXPECT_SHEETS, f"實際={sheets}")
    check("淨營收", float(m1.get("淨營收") or 0) == EXPECT["淨營收"], f"實際={m1.get('淨營收')}")
    check("訂單數", int(m1.get("訂單數") or 0) == EXPECT["訂單數"], f"實際={m1.get('訂單數')}")
    check("客單價", round(float(m1.get("客單價") or 0)) == EXPECT["客單價"], f"實際={m1.get('客單價')}")

    with open(csv1, encoding="utf-8-sig") as f:
        rows = list(csv.reader(f))[1:]
    check("異常清單 10 條", len(rows) == EXPECT["異常條目"], f"實際={len(rows)}")
    check("高優先級 2 條", sum(1 for x in rows if x[1] == "高") == EXPECT["高優先級"],
          f"實際={sum(1 for x in rows if x[1] == '高')}")

    wb = openpyxl.load_workbook(xlsx1, data_only=True)
    ws = wb["數據來源"]
    summary = {}
    for r_ in range(4, ws.max_row + 1):
        k, v = ws.cell(r_, 1).value, ws.cell(r_, 2).value
        if k in EXPECT:
            summary[k] = v
    check("讀取筆數 1906", summary.get("讀取筆數") == EXPECT["讀取筆數"], f"實際={summary.get('讀取筆數')}")
    check("有效筆數 1901（排除合計行/空日期/文字金額/重複）",
          summary.get("有效筆數") == EXPECT["有效筆數"], f"實際={summary.get('有效筆數')}")

    print("[4/5] 第二次生成（重跑一致性）")
    r2 = run_py(pkg, "run_report.py")
    check("重跑執行成功", r2.returncode == 0, (r2.stderr or "")[-300:])
    xlsx2 = latest(pkg / "output", "經營月報_2026-10_", ".xlsx")
    m2, _ = core_metrics(xlsx2)
    check("重跑指標完全一致", m1 == m2, f"第一次={m1} 第二次={m2}")

    print("[5/5] 指定月份與錯誤處理")
    r3 = run_py(pkg, "run_report.py", "--month", "2026-09")
    check("--month 2026-09 執行成功", r3.returncode == 0, (r3.stderr or "")[-300:])
    xlsx3 = latest(pkg / "output", "經營月報_2026-09_", ".xlsx")
    m3, _ = core_metrics(xlsx3)
    check("2026-09 淨營收 1,603,800", float(m3.get("淨營收") or 0) == 1603800, f"實際={m3.get('淨營收')}")

    empty = tmp / "empty_case"
    shutil.copytree(pkg, empty)
    for f in (empty / "data" / "raw").glob("*.xlsx"):
        f.unlink()
    r4 = run_py(empty, "run_report.py")
    check("空輸入目錄回傳非 0 並給出中文提示",
          r4.returncode != 0 and "沒有可讀文件" in (r4.stderr or ""),
          f"returncode={r4.returncode} stderr={(r4.stderr or '')[:200]}")

    shutil.rmtree(tmp, ignore_errors=True)
    print()
    if FAILS:
        print(f"共 {len(FAILS)} 項失敗：{', '.join(FAILS)}")
        return 1
    print("全部通過 ✔")
    return 0


if __name__ == "__main__":
    sys.exit(main())
