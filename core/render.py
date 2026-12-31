# -*- coding: utf-8 -*-
"""出表：Excel 經營月報（帶原生圖表，可交付給非技術同事）+ Word 摘要。"""
import math
from datetime import datetime
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

INK = "1F3864"
ACCENT = "C55A11"
LIGHT = "F2F2F2"
BORDER = Border(*([Side(style="thin", color="BFBFBF")] * 4))


def _hdr(ws, row, headers, widths, height=24):
    for i, (name, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=row, column=i, value=name)
        c.font = Font(bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=INK)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[row].height = height


def _row(ws, row, values, fmts=None, bold=False, fill=None):
    for i, v in enumerate(values, start=1):
        c = ws.cell(row=row, column=i, value=v)
        c.font = Font(bold=bold, size=10)
        c.border = BORDER
        if fmts and i - 1 < len(fmts) and fmts[i - 1]:
            c.number_format = fmts[i - 1]
        c.alignment = Alignment(horizontal="left" if i == 1 else "right", vertical="center")
        if fill:
            c.fill = PatternFill("solid", fgColor=fill)


def _title(ws, text, row=1, span=6, sub=None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(bold=True, size=16, color=INK)
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 28


def _cover(ws, cfg, m, conclusions, summary):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = cfg.get("company", "")
    c.font = Font(size=12, color="7F7F7F")
    ws["A2"] = m.period_end.strftime("%Y 年 %m 月")
    ws["A2"].font = Font(size=28, bold=True, color=ACCENT)
    ws.row_dimensions[2].height = 42
    ws["A3"] = cfg.get("report_title", "月度經營報表")
    ws["A3"].font = Font(size=18, bold=True, color=INK)
    ws.row_dimensions[3].height = 30
    ws["A5"] = "報告期間"
    ws["B5"] = f"{m.period_start:%Y-%m-%d} ~ {m.period_end:%Y-%m-%d}"
    ws["A6"] = "生成時間"
    ws["B6"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    ws["A7"] = "數據版本"
    ws["B7"] = "v1.0（自動生成，未經人工複核）"
    ws["A8"] = "數據處理"
    ws["B8"] = f"讀取 {summary['讀取筆數']} 筆 → 有效 {summary['有效筆數']} 筆；異常 {summary['異常條目']} 條"
    for cell in ["A5", "A6", "A7", "A8"]:
        ws[cell].font = Font(bold=True, size=10, color="404040")

    ws["A11"] = "本月要點"
    ws["A11"].font = Font(size=13, bold=True, color=INK)
    row = 12
    for i, t in enumerate(conclusions, start=1):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        c = ws.cell(row=row, column=1, value=f"{i}. {t}")
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.font = Font(size=11)
        ws.row_dimensions[row].height = 18 * max(1, math.ceil(len(t) / 62)) + 8
        row += 1

    row += 1
    ws.cell(row=row, column=1,
            value="使用提示：本檔案所有數字與圖表由腳本生成，重跑即可更新；請勿手工改數，"
                  "如需改口徑請修改 config.json 後重新生成。").font = Font(size=9, italic=True, color="7F7F7F")
    for col, w in zip("ABCDEF", [18, 20, 20, 18, 14, 10]):
        ws.column_dimensions[col].width = w


def _core(ws, m):
    _title(ws, "核心指標", span=7)
    _hdr(ws, 3, ["指標", "本月", "上月", "環比", "去年同期", "同比", "口徑"], [20, 15, 15, 11, 15, 11, 46])

    c, p, y = m.cur, m.prev, m.yoy

    def pct(a, b):
        return (a - b) / b if b else None

    defs = [
        ("淨營收（營收-退款）", "net", "#,##0", "經營成果主指標，對外匯報用此數"),
        ("營收總額", "gross", "#,##0", "退款前的銷售合計"),
        ("退款金額", "refund_amt", "#,##0", "負金額記錄或狀態含退款/退貨"),
        ("訂單數", "orders", "#,##0", "按單號去重，缺單號不計"),
        ("有效訂單", "valid_orders", "#,##0", "扣除全額退款單"),
        ("客單價", "aov", "#,##0", "淨營收 ÷ 有效訂單"),
        ("退款率", "refund_rate", "0.0%", "退款單 ÷ 總訂單（單數口徑）"),
        ("銷售件數", "qty", "#,##0", "數量欄合計"),
    ]
    r = 4
    for name, key, fmt, note in defs:
        a, b, yy = c[key], p[key], y[key]
        _row(ws, r, [name, a, b, pct(a, b), yy, pct(a, yy), note],
             [None, fmt, fmt, "0.0%", fmt, "0.0%", None], fill=LIGHT if r % 2 == 0 else None)
        ws.cell(row=r, column=7).font = Font(size=9, color="595959")
        r += 1

    r += 1
    _row(ws, r, ["目標淨營收", m.target, "—", "—", "—", "—", "config.json → targets.monthly_revenue"],
         [None, "#,##0", None, None, None, None, None], bold=True, fill="FFF2CC")
    ws.cell(row=r, column=7).font = Font(size=9, color="595959")
    _row(ws, r + 1, ["目標達成率", (m.cur["net"] / m.target if m.target else None), "—", "—", "—", "—",
                     "淨營收 ÷ 目標淨營收"], [None, "0.0%"], bold=True, fill="FFF2CC")
    ws.cell(row=r + 1, column=7).font = Font(size=9, color="595959")


def _stores(ws, m):
    _title(ws, "門店對比", span=10)
    _hdr(ws, 3, ["排名", "門店", "淨營收", "營收總額", "退款金額", "訂單數", "客單價", "退款率", "環比", "佔比"],
         [6, 16, 14, 14, 12, 10, 12, 10, 10, 9])
    fmts = [None, None, "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "0.0%", "+0.0%;-0.0%", "0.0%"]
    r = 4
    for _, x in m.stores.iterrows():
        denom = x["本月淨營收"] + x["退款金額"]
        _row(ws, r, [int(x["排名"]), x["store"], x["本月淨營收"], denom, x["退款金額"],
                     int(x["訂單數"]), x["客單價"], x["退款金額"] / denom if denom else 0,
                     x["環比"] if pd.notna(x["環比"]) else None, x["佔比"]],
             fmts, fill=LIGHT if r % 2 == 0 else None)
        r += 1
    _row(ws, r, ["", "合計", m.cur["net"], m.cur["gross"], m.cur["refund_amt"], m.cur["orders"],
                 m.cur["aov"], m.cur["refund_rate"], None, 1.0], fmts, bold=True, fill="DDEBF7")

    if len(m.stores):
        ch = BarChart()
        ch.type = "bar"
        ch.style = 10
        ch.title = "各門店淨營收"
        ch.legend = None
        data = Reference(ws, min_col=3, min_row=3, max_row=3 + len(m.stores))
        cats = Reference(ws, min_col=2, min_row=4, max_row=3 + len(m.stores))
        ch.add_data(data, titles_from_data=True)
        ch.set_categories(cats)
        ch.height, ch.width = 9, 17
        ws.add_chart(ch, f"A{r + 3}")


def _categories(ws, m):
    _title(ws, "品類結構", span=6)
    _hdr(ws, 3, ["品類", "淨營收", "佔比", "訂單數", "客單價", "備註"], [22, 16, 10, 10, 14, 34])
    r = 4
    for _, x in m.categories.iterrows():
        note = "佔比過高，存在品類集中風險" if x["佔比"] >= 0.4 else ""
        _row(ws, r, [x["category"], x["淨營收"], x["佔比"], int(x["訂單數"]), x["客單價"], note],
             [None, "#,##0", "0.0%", "#,##0", "#,##0", None], fill=LIGHT if r % 2 == 0 else None)
        r += 1
    _row(ws, r, ["合計", m.cur["net"], 1.0, m.cur["orders"], m.cur["aov"], ""],
         [None, "#,##0", "0.0%", "#,##0", "#,##0", None], bold=True, fill="DDEBF7")


def _daily(ws, m):
    _title(ws, "日趨勢", span=4)
    _hdr(ws, 3, ["日期", "淨營收", "訂單數"], [12, 14, 10])
    r = 4
    ws.column_dimensions["D"].hidden = True
    for _, x in m.daily.iterrows():
        _row(ws, r, [x["日期"], float(x["淨營收"]), int(x["訂單數"]),
                     str(x["日期"]).split("-")[-1]], [None, "#,##0", "#,##0", None])
        ws.cell(row=r, column=4).font = Font(size=8, color="BFBFBF")
        r += 1

    ch = LineChart()
    ch.title = "每日淨營收走勢"
    ch.style = 12
    ch.legend = None
    data = Reference(ws, min_col=2, min_row=3, max_row=3 + len(m.daily))
    cats = Reference(ws, min_col=4, min_row=4, max_row=3 + len(m.daily))
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    ch.height, ch.width = 9, 20
    ch.x_axis.tickLblSkip = 1
    ws.add_chart(ch, "F3")


def _issues(ws, issues):
    _title(ws, "異常清單（數據複核用）", span=8)
    high = int((issues["嚴重度"] == "高").sum()) if len(issues) else 0
    mid = int((issues["嚴重度"] == "中").sum()) if len(issues) else 0
    low = int((issues["嚴重度"] == "低").sum()) if len(issues) else 0
    ws.cell(row=2, column=1,
            value=f"共 {len(issues)} 條：高 {high} / 中 {mid} / 低 {low}。"
                  f"高優先級未處理前，營收數字不可直接用於對外匯報。").font = Font(size=9, color="C00000")
    _hdr(ws, 3, ["嚴重度", "類型", "來源檔案", "原始行號", "欄位", "原值", "建議處理", "系統處理"],
         [8, 20, 26, 8, 10, 16, 42, 9])
    if not len(issues):
        ws.cell(row=4, column=1, value="本期未發現數據異常。").font = Font(size=10, color="375623")
        return
    order = {"高": 0, "中": 1, "低": 2}
    sorted_issues = issues.assign(_o=issues["嚴重度"].map(order)).sort_values(["_o", "類型"]).head(300)
    r = 4
    for _, x in sorted_issues.iterrows():
        fill = {"高": "FCE4E4", "中": "FFF2CC"}.get(x["嚴重度"])
        _row(ws, r, [x["嚴重度"], x["類型"], x["來源檔案"], x["原始行號"], x["欄位"], x["原值"],
                     x["建議處理"], "已排除" if x["嚴重度"] == "高" else "已處理"], fill=fill)
        if isinstance(x["原始行號"], (int, np.integer)):
            ws.cell(row=r, column=4).number_format = "0"
        for col in (2, 5, 6, 7):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 28
        r += 1


def _definitions(ws):
    _title(ws, "指標口徑（交接與驗收依據）", span=3)
    _hdr(ws, 3, ["指標", "計算方式", "備註"], [22, 62, 40])
    items = [
        ("淨營收", "營收總額 − 退款金額", "對外匯報一律用淨營收"),
        ("營收總額", "非退款記錄的金額合計", "含稅"),
        ("退款金額", "負金額記錄 + 狀態含退款/退貨/取消的記錄，取絕對值", "兩種識別方式任一命中"),
        ("訂單數", "單號去重計數", "缺單號的記錄不計入訂單數"),
        ("有效訂單", "訂單數 − 全額退款單數", "用於客單價"),
        ("客單價", "淨營收 ÷ 有效訂單", "保留整數"),
        ("退款率", "退款單數 ÷ 總訂單數", "單數口徑，不是金額口徑"),
        ("環比", "（本月 − 上月）÷ 上月", "上月無數據顯示為空"),
        ("同比", "（本月 − 去年同月）÷ 去年同月", "需提供去年同月數據文件"),
        ("合計行", "門店/品類為「合計/總計/小計」的行", "自動排除，避免重複計算"),
    ]
    r = 4
    for a, b, c in items:
        _row(ws, r, [a, b, c], fill=LIGHT if r % 2 == 0 else None)
        for col in (2, 3):
            ws.cell(row=r, column=col).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 30
        r += 1


def _sources(ws, notes, summary):
    _title(ws, "數據來源與處理記錄", span=3)
    _hdr(ws, 3, ["檔案", "結果", "說明"], [34, 20, 72])
    r = 4
    for x in notes:
        _row(ws, r, [x["檔案"], x["結果"], x["說明"]], fill=LIGHT if r % 2 == 0 else None)
        ws.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="center")
        r += 1
    r += 1
    for k, v in summary.items():
        _row(ws, r, [k, v, ""])
        ws.cell(row=r, column=1).font = Font(bold=True, size=10)
        r += 1


def _page(ws, portrait=False):
    ws.page_setup.orientation = "portrait" if portrait else "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.4


def build_excel(path, cfg, m, issues, conclusions, notes, summary):
    wb = Workbook()
    ws = wb.active
    ws.title = "封面"
    _cover(ws, cfg, m, conclusions, summary)
    _core(wb.create_sheet("核心指標"), m)
    _stores(wb.create_sheet("門店對比"), m)
    _categories(wb.create_sheet("品類結構"), m)
    _daily(wb.create_sheet("日趨勢"), m)
    _issues(wb.create_sheet("異常清單"), issues)
    _definitions(wb.create_sheet("指標口徑"))
    _sources(wb.create_sheet("數據來源"), notes, summary)

    for sh in wb.worksheets:
        sh.sheet_properties.tabColor = INK if sh.title != "異常清單" else "C00000"
        _page(sh, portrait=(sh.title == "封面"))
    wb.save(path)
    return path


def build_word(path, cfg, m, conclusions, issues, summary):
    from docx import Document
    from docx.shared import Pt, RGBColor, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = Cm(2.2)

    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = t.add_run(f"{cfg.get('company', '')}\n{m.period_end:%Y 年 %m 月}　{cfg.get('report_title', '月度經營報表')}")
    run.font.size = Pt(20)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r0 = p.add_run(f"報告期間：{m.period_start:%Y-%m-%d} ~ {m.period_end:%Y-%m-%d}　|　"
                   f"生成時間：{datetime.now():%Y-%m-%d %H:%M}　|　版本 v1.0")
    r0.font.size = Pt(9)
    r0.font.color.rgb = RGBColor(0x7F, 0x7F, 0x7F)

    doc.add_heading("一、核心指標", level=1)

    def money(v):
        return "—" if v is None else f"{v:,.0f}"

    def rate(v):
        return "—" if v is None else f"{v:.1%}"

    def chg(a, b):
        return "—" if (b in (None, 0)) else f"{(a - b) / b:+.1%}"

    rows = [
        ("淨營收", money(m.cur["net"]), money(m.prev["net"]), chg(m.cur["net"], m.prev["net"]),
         money(m.yoy["net"]), chg(m.cur["net"], m.yoy["net"])),
        ("訂單數", money(m.cur["orders"]), money(m.prev["orders"]), chg(m.cur["orders"], m.prev["orders"]),
         money(m.yoy["orders"]), chg(m.cur["orders"], m.yoy["orders"])),
        ("客單價", money(m.cur["aov"]), money(m.prev["aov"]), chg(m.cur["aov"], m.prev["aov"]),
         money(m.yoy["aov"]), chg(m.cur["aov"], m.yoy["aov"])),
        ("退款率", rate(m.cur["refund_rate"]), rate(m.prev["refund_rate"]),
         chg(m.cur["refund_rate"], m.prev["refund_rate"]), rate(m.yoy["refund_rate"]),
         chg(m.cur["refund_rate"], m.yoy["refund_rate"])),
        ("目標淨營收", money(m.target), "—", "—", "—", "—"),
        ("目標達成率", rate(m.cur["net"] / m.target if m.target else None), "—", "—", "—", "—"),
    ]
    table = doc.add_table(rows=len(rows) + 1, cols=6)
    table.style = "Light Grid Accent 1"
    for i, row in enumerate([("指標", "本月", "上月", "環比", "去年同期", "同比")] + rows):
        for j, v in enumerate(row):
            cell = table.cell(i, j)
            cell.text = str(v)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT if j else WD_ALIGN_PARAGRAPH.LEFT
            for rr in cell.paragraphs[0].runs:
                rr.font.size = Pt(9)

    doc.add_heading("二、本月要點", level=1)
    for c_ in conclusions:
        para = doc.add_paragraph(c_, style="List Bullet")
        para.paragraph_format.space_after = Pt(3)

    doc.add_heading("三、數據說明", level=1)
    doc.add_paragraph(
        f"讀取 {summary['讀取筆數']} 筆，有效 {summary['有效筆數']} 筆；排除合計行 {summary['排除合計行']} 筆、"
        f"無法解析 {summary['排除無法解析']} 筆、重複 {summary['重複刪除']} 筆；異常清單共 {len(issues)} 條"
        f"（高 {int((issues['嚴重度']=='高').sum()) if len(issues) else 0} 條）。")
    doc.add_paragraph("本報告由腳本自動生成，數字以「指標口徑」工作表為準；如需修改口徑或更換數據源，"
                      "請修改 config.json 後重新運行，不要手工改數。")

    doc.add_paragraph()
    foot = doc.add_paragraph("本報告僅供企業內部經營決策參考，不構成審計或稅務意見。")
    foot.runs[0].font.size = Pt(8)
    foot.runs[0].font.color.rgb = RGBColor(0x7F, 0x7F, 0x7F)
    doc.save(path)
    return path
