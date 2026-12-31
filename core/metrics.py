# -*- coding: utf-8 -*-
"""指標計算：按統一口徑出核心指標、門店/品類/日趨勢，並生成規則型結論。"""
from dataclasses import dataclass
import numpy as np
import pandas as pd


@dataclass
class Metrics:
    month: str
    period_start: pd.Timestamp
    period_end: pd.Timestamp
    cur: dict
    prev: dict
    yoy: dict
    stores: pd.DataFrame
    categories: pd.DataFrame
    daily: pd.DataFrame
    target: float
    month_end: pd.Timestamp


def _month_bounds(ts):
    start = ts.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    end = start + pd.offsets.MonthEnd(0)
    return start, end


def _shift_month(ts, n):
    return (ts.replace(day=1) + pd.offsets.DateOffset(months=n)).replace(day=1)


def _agg(sub):
    """單期核心指標。"""
    if sub is None or len(sub) == 0:
        return {"net": 0.0, "gross": 0.0, "refund_amt": 0.0, "orders": 0,
                "refund_orders": 0, "valid_orders": 0, "aov": 0.0,
                "refund_rate": 0.0, "qty": 0.0, "rows": 0}
    sale = sub[~sub["is_refund"]]
    ref = sub[sub["is_refund"]]
    gross = float(sale["amount"].sum())
    refund_amt = float(abs(ref["amount"].sum()))
    net = gross - refund_amt

    oid = sale["order_id"].replace("", np.nan).dropna()
    rid = ref["order_id"].replace("", np.nan).dropna()
    orders = int(oid.nunique())
    refund_orders = int(rid.nunique() - len(set(rid) & set(oid)))
    valid_orders = max(orders - refund_orders, 0)
    aov = net / valid_orders if valid_orders else 0.0
    rate = refund_orders / max(orders, 1)
    return {"net": net, "gross": gross, "refund_amt": refund_amt,
            "orders": orders, "refund_orders": refund_orders,
            "valid_orders": valid_orders, "aov": aov, "refund_rate": rate,
            "qty": float(sub["qty"].sum(skipna=True)), "rows": int(len(sub))}


def _pct(cur, base):
    if base in (None, 0) or np.isnan(base):
        return None
    return (cur - base) / base


def build(df, cfg):
    if df.empty:
        raise ValueError("清洗後沒有有效記錄，無法生成月報")

    month_cfg = str(cfg.get("month", "auto"))
    latest = df["date"].max()
    if month_cfg.lower() in ("auto", "", "latest"):
        anchor = latest
    else:
        anchor = pd.to_datetime(month_cfg + "-01" if len(month_cfg) == 7 else month_cfg)
    start, end = _month_bounds(anchor)

    prev_start, prev_end = _month_bounds(_shift_month(start, -1))
    yoy_start, yoy_end = _month_bounds(_shift_month(start, -12))

    def win(s, e):
        return df[(df["date"] >= s) & (df["date"] <= e)]

    cur_df, prev_df, yoy_df = win(start, end), win(prev_start, prev_end), win(yoy_start, yoy_end)
    if cur_df.empty:
        raise ValueError(f"期間 {start.strftime('%Y-%m')} 沒有數據；如數據月份不同，請在 config.json 指定 month")

    cur, prev, yoy = _agg(cur_df), _agg(prev_df), _agg(yoy_df)

    # —— 門店表 ——
    def store_block(d):
        sale = d[~d["is_refund"]]
        g = sale.groupby("store").agg(net=("amount", "sum"), orders=("order_id", lambda s: s.replace("", np.nan).nunique()))
        r = d[d["is_refund"]].groupby("store").agg(refund=("amount", lambda s: abs(s.sum())))
        t = g.join(r, how="outer").fillna(0.0)
        t["net"] = t["net"] - t["refund"]
        t["aov"] = np.where(t["orders"] > 0, t["net"] / t["orders"], 0.0)
        return t

    st_cur, st_prev = store_block(cur_df), store_block(prev_df)
    st = st_cur.reset_index().rename(columns={"net": "本月淨營收", "orders": "訂單數",
                                              "refund": "退款金額", "aov": "客單價"})
    st["上月淨營收"] = st["store"].map(st_prev["net"]).fillna(0.0)
    st["環比"] = np.where(st["上月淨營收"] > 0,
                          (st["本月淨營收"] - st["上月淨營收"]) / st["上月淨營收"], np.nan)
    total_net = st["本月淨營收"].sum()
    st["佔比"] = np.where(total_net > 0, st["本月淨營收"] / total_net, 0.0)
    st = st.sort_values("本月淨營收", ascending=False).reset_index(drop=True)
    st["排名"] = np.arange(1, len(st) + 1)

    # —— 品類表 ——
    g = cur_df[~cur_df["is_refund"]].groupby("category").agg(
        營收=("amount", "sum"),
        訂單數=("order_id", lambda s: s.replace("", np.nan).nunique()))
    rf = cur_df[cur_df["is_refund"]].groupby("category").agg(
        退款=("amount", lambda s: abs(s.sum())))
    cat = g.join(rf, how="left").fillna(0.0)
    cat["淨營收"] = cat["營收"] - cat["退款"]
    cat = cat.reset_index()
    cat["佔比"] = np.where(total_net > 0, cat["淨營收"] / total_net, 0.0)
    cat["客單價"] = np.where(cat["訂單數"] > 0, cat["淨營收"] / cat["訂單數"], 0.0)
    cat = cat.sort_values("淨營收", ascending=False).reset_index(drop=True)

    # —— 日趨勢（含無交易的日期，補 0 便於看走勢）——
    daily = cur_df.groupby("date").agg(淨營收=("amount", "sum"),
                                      訂單數=("order_id", lambda s: s.replace("", np.nan).nunique()))
    idx = pd.date_range(start, end, freq="D")
    daily = daily.reindex(idx, fill_value=0).reset_index().rename(columns={"index": "日期"})
    daily["日期"] = daily["日期"].dt.strftime("%m-%d")

    return Metrics(month=start.strftime("%Y-%m"), period_start=start, period_end=end,
                   cur=cur, prev=prev, yoy=yoy, stores=st, categories=cat,
                   daily=daily, target=float(cfg.get("targets", {}).get("monthly_revenue", 0)),
                   month_end=end)


def _fmt_money(v):
    if v is None:
        return "—"
    if abs(v) >= 1e6:
        return f"{v/1e6:.2f} 百萬"
    if abs(v) >= 1e4:
        return f"{v/1e4:.1f} 萬"
    return f"{v:,.0f}"


def conclusions(m, issues=None):
    """規則型結論：不是漂亮的空話，每條都指向可執行動作。"""
    out = []
    c = m.cur
    # 1) 目標
    if m.target > 0:
        rate = c["net"] / m.target
        gap = m.target - c["net"]
        if gap > 0:
            out.append(f"目標達成率 {rate:.1%}，缺口 {_fmt_money(gap)}；"
                       f"按本月有效訂單 {c['valid_orders']} 張計，需多成交約 "
                       f"{int(np.ceil(gap / c['aov'])) if c['aov'] else '—'} 張才能補平。")
        else:
            out.append(f"目標達成率 {rate:.1%}，超額 {_fmt_money(-gap)}，本月可把資源轉向下一檔期備貨。")
    # 2) 環比 / 同比
    mom = _pct(c["net"], m.prev["net"])
    yoy = _pct(c["net"], m.yoy["net"])
    text = f"淨營收 {_fmt_money(c['net'])}"
    if mom is not None:
        text += f"，環比 {mom:+.1%}"
    if yoy is not None:
        text += f"，同比 {yoy:+.1%}"
    if mom is not None and mom < 0 and len(m.stores):
        worst = m.stores.dropna(subset=["環比"]).nsmallest(1, "環比")
        if len(worst) and worst.iloc[0]["環比"] < -0.05:
            r = worst.iloc[0]
            text += f"；降幅最大為 {r['store']}（{r['環比']:+.1%}），建議優先盤該店的人手排班與主推品"
    out.append(text + "。")
    # 3) 集中度
    if len(m.stores) >= 2 and m.stores["本月淨營收"].sum() > 0:
        top1 = m.stores.iloc[0]
        top3_share = m.stores.head(3)["佔比"].sum()
        note = f"營收集中度：{top1['store']} 佔 {top1['佔比']:.1%}"
        if len(m.stores) >= 3:
            note += f"，前三店合計 {top3_share:.1%}"
        if top3_share > 0.75 and len(m.stores) >= 4:
            note += "；單店依賴偏高，雞蛋風險集中，建議把新增客源測試放到中段門店"
        out.append(note + "。")
    # 4) 退款
    note = f"退款率 {c['refund_rate']:.1%}，退款金額 {_fmt_money(c['refund_amt'])}"
    if len(m.stores):
        hi = m.stores.sort_values("退款金額", ascending=False).iloc[0]
        if hi["退款金額"] > 0:
            hi_rate = hi["退款金額"] / (hi["本月淨營收"] + hi["退款金額"]) if (hi["本月淨營收"] + hi["退款金額"]) else 0
            note += f"；{hi['store']} 退款最多（{hi_rate:.1%}），建議查該店退貨原因分類"
    out.append(note + "。")
    # 5) 客單價
    if m.prev["aov"]:
        aov_mom = _pct(c["aov"], m.prev["aov"])
        if abs(aov_mom) >= 0.03:
            direction = "上升" if aov_mom > 0 else "下滑"
            out.append(f"客單價 {c['aov']:,.0f}，環比{direction} {abs(aov_mom):.1%}；"
                       f"{'客單價上升需確認是否靠單價拉動而非件數，留意毛利' if aov_mom > 0 else '優先檢查促銷力度與搭售組合是否失效'}")
    # 6) 數據異常
    if issues is not None and len(issues):
        high = int((issues["嚴重度"] == "高").sum())
        out.append(f"數據異常 {len(issues)} 條，其中高優先級 {high} 條；"
                   f"本月數字以此為準前，請先按「異常清單」處理高優先級條目")
    return out
