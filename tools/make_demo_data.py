# -*- coding: utf-8 -*-
"""生成演示用的「門店銷售」原始數據（含真實會遇到的髒數據）。
只為讓骨架可跑通；交付給客戶時把 data/raw 換成真表即可。
"""
import random
from pathlib import Path
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "data" / "raw"
OUT.mkdir(parents=True, exist_ok=True)

STORES = ["尖沙咀店", "沙田店", "旺角店", "銅鑼灣店"]
WEIGHTS = {"2025-10": [0.30, 0.28, 0.24, 0.18],
           "2026-09": [0.36, 0.30, 0.19, 0.15],
           "2026-10": [0.27, 0.33, 0.22, 0.18]}
CATS = [("電子產品", 3200, 0.30), ("美妝護理", 480, 0.34), ("食品飲料", 160, 0.24), ("家居用品", 750, 0.12)]


def gen(period, n, seed, prefix):
    random.seed(seed)
    rng = np.random.default_rng(seed)
    start = pd.Timestamp(period + "-01")
    end = start + pd.offsets.MonthEnd(0)
    days = rng.integers(1, end.day + 1, n)
    stores = rng.choice(STORES, n, p=WEIGHTS[period])
    cats = rng.choice([c[0] for c in CATS], n, p=[c[2] for c in CATS])
    price = {c[0]: c[1] for c in CATS}
    qty = rng.integers(1, 4, n)
    amt = [round(price[c] * q * rng.uniform(0.85, 1.15) / 10) * 10 for c, q in zip(cats, qty)]
    status = rng.choice(["完成", "完成", "完成", "已發貨"], n)
    ids = [f"{prefix}{i:05d}" for i in range(1, n + 1)]
    return pd.DataFrame({
        "訂單編號": ids,
        "交易日期": [pd.Timestamp(start.year, start.month, int(d)) for d in days],
        "門店": stores,
        "品類": cats,
        "數量": qty,
        "實收金額": amt,
        "狀態": status,
    })


def write(df, name, title):
    path = OUT / name
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="銷售明細", startrow=2, index=False)
        ws = w.sheets["銷售明細"]
        ws["A1"] = title
        ws["A2"] = "本表由門店 POS 導出，格式不保證一致"
        ws.column_dimensions["A"].width = 14
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 14
        ws.column_dimensions["D"].width = 14
    print(f"已生成 {path.name}：{len(df)} 筆")


base25 = gen("2025-10", 560, 11, "SO2510")
base26 = gen("2026-09", 640, 22, "SO2609")
cur = gen("2026-10", 700, 33, "SO2610")

# —— 在當月文件裡人為注入髒數據（真實門店表常見的幾類）——
# pandas 3 起不再自動把 datetime 欄位降級為 object，混格式寫入前必須先轉 object
cur["交易日期"] = cur["交易日期"].astype(object)
cur["實收金額"] = cur["實收金額"].astype(object)
for i in range(0, 90):                                  # 帶 HK$ 與千分位的文字金額
    v = cur.at[i, "實收金額"]
    cur.at[i, "實收金額"] = f"HK${v:,}.00"
for i in range(90, 130):                                # Excel 日期序列號（亂格式導出）
    d = cur.at[i, "交易日期"]
    cur.at[i, "交易日期"] = float((d - pd.Timestamp("1899-12-30")).days)
for i in range(130, 150):                               # 斜線日期
    d = cur.at[i, "交易日期"]
    cur.at[i, "交易日期"] = f"{d.year}/{d.month}/{d.day}"
for i in range(150, 165):                               # 點分隔日期
    d = cur.at[i, "交易日期"]
    cur.at[i, "交易日期"] = f"{d.year}.{d.month}.{d.day}"

cur.at[10, "交易日期"] = None                            # 日期空白
cur.at[11, "實收金額"] = "待確認"                          # 金額文字
cur.at[12, "門店"] = ""                                  # 缺門店
cur.at[13, "訂單編號"] = ""                              # 缺單號
cur.at[14, "品類"] = "美妝 "                              # 品類帶空格
cur.at[15, "數量"] = 9999                                # 數量異常
cur.at[16, "實收金額"] = 250000                          # 金額超閾值
cur.at[20, "門店"] = "海港城臨時櫃"                        # 新增臨時櫃位

# 重複兩行
dup = cur.iloc[[300, 301]].copy()
cur = pd.concat([cur, dup], ignore_index=True)

# 退款行（負金額 + 狀態）
refund = pd.DataFrame({
    "訂單編號": ["RT2610001", "RT2610002", "RT2610003"],
    "交易日期": [pd.Timestamp("2026-10-08"), pd.Timestamp("2026-10-17"), pd.Timestamp("2026-10-26")],
    "門店": ["尖沙咀店", "尖沙咀店", "旺角店"],
    "品類": ["電子產品", "電子產品", "美妝護理"],
    "數量": [1, 1, 1],
    "實收金額": [-3800, -5990, -480],
    "狀態": ["退款", "退貨", "退款"],
})
cur = pd.concat([cur, refund], ignore_index=True)

# 合計行（必須被自動排除）
total_row = pd.DataFrame({
    "訂單編號": ["", ], "交易日期": [None], "門店": ["合計"], "品類": [""],
    "數量": [None], "實收金額": [cur["實收金額"].map(lambda x: x if isinstance(x, (int, float)) else np.nan).sum()],
    "狀態": [""],
})
cur = pd.concat([cur, total_row], ignore_index=True)

write(base25, "門店銷售_2025-10.xlsx", "2025 年 10 月 門店銷售明細")
write(base26, "門店銷售_2026-09.xlsx", "2026 年 9 月 門店銷售明細")
write(cur, "門店銷售_2026-10.xlsx", "2026 年 10 月 門店銷售明細（POS 原始導出）")
print("完成。可直接執行：python run_report.py")
