# -*- coding: utf-8 -*-
"""清洗：類型轉換、髒數據識別、去重、退款標記，並輸出異常清單。"""
from dataclasses import dataclass, field
import re
import numpy as np
import pandas as pd
from .config import norm_key


@dataclass
class CleanResult:
    df: pd.DataFrame
    issues: pd.DataFrame
    summary: dict = field(default_factory=dict)


def _txt(v):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return ""
    return re.sub(r"\s+", " ", str(v).replace("\u3000", " ")).strip()


def parse_date(v):
    if v is None or (isinstance(v, float) and np.isnan(v)) or (isinstance(v, str) and not v.strip()):
        return pd.NaT
    if isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
        if 20000 <= float(v) <= 60000:          # Excel 日期序列號
            return pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v))
        return pd.NaT
    s = str(v).strip()
    s = s.replace("年", "-").replace("月", "-").replace("日", "")
    s = re.sub(r"[-/.]", "-", s)
    s = re.sub(r"^\s*(星期[一二三四五六日天])\s*", "", s)
    try:
        return pd.to_datetime(s, errors="coerce", dayfirst=False)
    except Exception:
        return pd.NaT


def parse_num(v):
    """金額/數量：處理 HK$、千分位、全角、括號負數、尾部負號、單位字。"""
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return np.nan
    if isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
        return float(v)
    s = str(v).replace("\u3000", " ").replace(" ", "").replace("\n", "")
    for token in ["HK$", "HKD", "港幣", "港币", "人民幣", "人民币", "¥", "￥", "$", "元", "RMB"]:
        s = s.replace(token, "")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    if s.endswith("-"):
        neg, s = True, s[:-1]
    s = s.replace(",", "").replace("，", "")
    try:
        val = float(s)
    except Exception:
        return np.nan
    return -val if neg else val


def clean(raw, cfg):
    refund_kw = [k.lower() for k in cfg.get("refund_keywords", [])]
    ex_store = [norm_key(x) for x in cfg.get("exclude_rows", {}).get("store", [])]
    ex_cat = [norm_key(x) for x in cfg.get("exclude_rows", {}).get("category", [])]
    out = cfg.get("outlier", {})

    df = raw.copy()
    n_raw = len(df)
    rows = []

    def add(kind, level, idx, col, value, advice, src=None):
        rows.append({
            "類型": kind, "嚴重度": level, "來源檔案": src or df.at[idx, "_source_file"],
            "原始行號": int(df.at[idx, "_header_row"]) + idx + 1,
            "欄位": col, "原值": _txt(value), "建議處理": advice
        })

    for c in ["date", "store", "amount", "order_id", "category", "qty", "status"]:
        if c not in df.columns:
            df[c] = np.nan

    # 1) 文字欄位清理
    for c in ["store", "category", "order_id", "status"]:
        df[c] = df[c].map(_txt)

    # 2) 合計行排除
    mask_total = df["store"].map(lambda s: norm_key(s) in ex_store) | \
                 df["category"].map(lambda s: norm_key(s) in ex_cat) | \
                 df["order_id"].map(lambda s: norm_key(s) in ex_store)
    n_total = int(mask_total.sum())
    if n_total:
        for idx in df.index[mask_total][:30]:
            if norm_key(df.at[idx, "store"]) in ex_store:
                field, value = "門店", df.at[idx, "store"]
            elif norm_key(df.at[idx, "category"]) in ex_cat:
                field, value = "品類", df.at[idx, "category"]
            else:
                field, value = "單號", df.at[idx, "order_id"]
            add("合計/匯總行", "低", idx, field, value, "系統已自動排除，不計入分析")
    df = df[~mask_total].copy()

    # 3) 日期
    df["date_parsed"] = df["date"].map(parse_date)
    bad_date = df["date_parsed"].isna()
    for idx in df.index[bad_date][:200]:
        add("日期缺失或無法解析", "高", idx, "日期", df.at[idx, "date"],
            "補齊日期或統一為 YYYY-MM-DD 後重跑；該筆已排除")
    df["_raw_date"] = df["date"]

    # 4) 金額
    df["amount_parsed"] = df["amount"].map(parse_num)
    bad_amt = df["amount_parsed"].isna()
    for idx in df.index[bad_amt][:200]:
        add("金額缺失或無法解析", "高", idx, "金額", df.at[idx, "amount"],
            "檢查是否有文字/單位/空白；該筆已排除")
    for idx in df.index[(~bad_amt) & (df["amount_parsed"].abs() > out.get("amount_max", 1e12))][:100]:
        add("金額超出閾值", "中", idx, "金額", df.at[idx, "amount"],
            f"超過 {out.get('amount_max')}，確認是否錄入錯誤或大額批單")

    # 5) 數量
    df["qty_parsed"] = df["qty"].map(parse_num)
    qty_bad = (df["qty_parsed"].notna()) & (df["qty_parsed"] > out.get("qty_max", 1e9))
    for idx in df.index[qty_bad][:50]:
        add("數量異常", "低", idx, "數量", df.at[idx, "qty"], "確認是否誤填件數；該筆不計入件數，金額仍保留")
    df.loc[qty_bad, "qty_parsed"] = np.nan

    # 6) 門店 / 單號 / 品類
    for idx in df.index[df["store"] == ""][:100]:
        add("缺少門店", "中", idx, "門店", "", "歸入「未填寫」；建議在源表設為必填")
    for idx in df.index[df["order_id"] == ""][:100]:
        add("缺少單號", "中", idx, "單號", "", "不計入訂單數，但仍計入營收")
    for idx in df.index[df["category"] == ""][:100]:
        add("缺少品類", "低", idx, "品類", "", "歸入「未分類」")

    df["store"] = df["store"].replace("", "未填寫")
    df["category"] = df["category"].replace("", "未分類")

    # 7) 丟棄無法解析的記錄
    df = df[~(bad_date | bad_amt)].copy()
    df["date"] = df["date_parsed"].dt.normalize()
    df["amount"] = df["amount_parsed"].astype(float)
    df["qty"] = pd.to_numeric(df["qty_parsed"], errors="coerce")

    # 8) 退款標記
    status_low = df["status"].str.lower()
    kw_mask = status_low.map(lambda s: any(k in s for k in refund_kw)) if refund_kw else False
    df["is_refund"] = (df["amount"] < 0) | kw_mask
    n_neg = int((df["amount"] < 0).sum())
    if n_neg:
        rows.append({"類型": "負金額（已按退款處理）", "嚴重度": "低", "來源檔案": "全部",
                     "原始行號": "", "欄位": "金額", "原值": f"{n_neg} 筆",
                     "建議處理": "系統已標記為退款並從營收中扣除，請確認是否為退貨/沖帳"})

    # 9) 去重
    key = df[["date", "store", "order_id", "amount", "category"]].astype(str).agg("|".join, axis=1)
    dup = df.duplicated(subset=["date", "store", "order_id", "amount", "category"], keep="first") & \
          (df["order_id"] != "")
    n_dup = int(dup.sum())
    if n_dup:
        for idx in df.index[dup][:100]:
            add("重複記錄", "低", idx, "整行", df.at[idx, "order_id"], "系統保留第一筆，刪除重複")
    df = df[~dup].copy()

    df = df.sort_values(["date", "store", "order_id"]).reset_index(drop=True)

    issues = pd.DataFrame(rows)
    summary = {
        "讀取筆數": n_raw, "有效筆數": len(df), "排除合計行": n_total,
        "排除無法解析": int((bad_date | bad_amt).sum()), "重複刪除": n_dup,
        "退款筆數": int(df["is_refund"].sum()),
        "異常條目": len(issues),
    }
    return CleanResult(df=df, issues=issues, summary=summary)
