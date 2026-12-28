"""Excel 出力。見た目は「そのまま上司や取引先に渡せる」ことを目標にする。

数式は使わず、計算済みの値を書き込む（開いた瞬間に正しい数字が見える）。
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .aggregate import GroupRow, Summary
from .validate import LEVEL_FIX, Issue, OrderRecord

FONT = "Meiryo UI"
NAVY = "1F3864"
LIGHT = "D9E2F3"
FIX_FILL = PatternFill("solid", fgColor="F8CBAD")
CHECK_FILL = PatternFill("solid", fgColor="FFF2CC")
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
KPI_FILL = PatternFill("solid", fgColor=LIGHT)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
YEN = '"¥"#,##0'
INT = "#,##0"
PCT = "0.0%"


def _font(**kw) -> Font:
    return Font(name=FONT, **kw)


def _header(ws, row: int, col: int, labels: list[str]) -> None:
    for i, label in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=label)
        c.font = _font(bold=True, color="FFFFFF")
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER


def _body(cell, fmt: str | None = None, fill: PatternFill | None = None, wrap: bool = False) -> None:
    cell.font = _font()
    cell.border = BORDER
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=wrap, vertical="center")


def _widths(ws, widths: dict[str, float]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def _group_table(ws, top: int, left: int, title: str, key_label: str, rows: list[GroupRow]) -> tuple[int, int]:
    """集計表を書き、(データ先頭行, データ最終行) を返す。最終行の次に合計行を置く。"""
    t = ws.cell(row=top, column=left, value=title)
    t.font = _font(bold=True, size=12, color=NAVY)
    _header(ws, top + 1, left, [key_label, "件数", "数量", "売上金額", "構成比"])
    r = top + 2
    for g in rows:
        values = [g.key, g.count, g.quantity, g.amount, g.share]
        fmts = [None, INT, INT, YEN, PCT]
        for j, (v, f) in enumerate(zip(values, fmts)):
            _body(ws.cell(row=r, column=left + j, value=v), f)
        r += 1
    totals = ["合計", sum(g.count for g in rows), sum(g.quantity for g in rows),
              sum(g.amount for g in rows), 1.0 if rows else 0.0]
    for j, (v, f) in enumerate(zip(totals, [None, INT, INT, YEN, PCT])):
        c = ws.cell(row=r, column=left + j, value=v)
        _body(c, f, KPI_FILL)
        c.font = _font(bold=True)
    return top + 2, r - 1


def _bar_chart(ws, title: str, cats_col: int, val_col: int, first: int, last: int, anchor: str,
               horizontal: bool = False) -> None:
    if last < first:
        return
    chart = BarChart()
    chart.type = "bar" if horizontal else "col"
    chart.title = title
    chart.style = 10
    chart.legend = None
    chart.y_axis.numFmt = '#,##0'
    chart.y_axis.majorGridlines = None
    data = Reference(ws, min_col=val_col, min_row=first, max_row=last)
    cats = Reference(ws, min_col=cats_col, min_row=first, max_row=last)
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.solidFill = "2F5597"
    if horizontal:
        chart.x_axis.scaling.orientation = "maxMin"
    chart.height, chart.width = 7.5, 15
    ws.add_chart(chart, anchor)


def _summary_sheet(wb: Workbook, s: Summary, source_name: str) -> None:
    ws = wb.active
    ws.title = "サマリー"
    ws.sheet_view.showGridLines = False
    ws["B2"] = "受注データ 集計レポート"
    ws["B2"].font = _font(bold=True, size=18, color=NAVY)
    ws["B3"] = f"対象データ: {source_name}　／　期間: {s.period_from} 〜 {s.period_to}　／　作成: {datetime.now():%Y-%m-%d %H:%M}"
    ws["B3"].font = _font(color="595959")

    kpis = [
        ("売上合計", s.total_amount, YEN),
        ("集計対象", s.valid_rows, '#,##0" 件"'),
        ("平均受注額", s.average_amount, YEN),
        ("要修正（集計外）", s.fix_rows, '#,##0" 件"'),
        ("要確認", s.check_rows, '#,##0" 件"'),
    ]
    for i, (label, value, fmt) in enumerate(kpis):
        col = 2 + i * 2
        lab = ws.cell(row=5, column=col, value=label)
        val = ws.cell(row=6, column=col, value=value)
        ws.merge_cells(start_row=5, start_column=col, end_row=5, end_column=col + 1)
        ws.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col + 1)
        for c in (lab, val):
            c.fill = KPI_FILL
            c.alignment = Alignment(horizontal="center", vertical="center")
        lab.font = _font(size=10, color="595959")
        alert = label.startswith("要修正") and value > 0
        val.font = _font(bold=True, size=16, color="C00000" if alert else NAVY)
        val.number_format = fmt
    ws.row_dimensions[6].height = 30
    note = ws.cell(row=7, column=2,
                   value=f"読み込み {s.total_rows:,} 行のうち、要修正 {s.fix_rows:,} 行は集計から外しています。"
                         "詳細は「要確認リスト」シートを参照してください。")
    note.font = _font(size=9, color="595959")

    first, last = _group_table(ws, 9, 2, "月別売上", "月", s.monthly)
    _bar_chart(ws, "月別売上", 2, 5, first, last, "H9")
    top = max(last + 3, 26)
    first, last = _group_table(ws, top, 2, "カテゴリ別売上", "カテゴリ", s.by_category)
    _bar_chart(ws, "カテゴリ別売上", 2, 5, first, last, f"H{top}", horizontal=True)
    _widths(ws, {"A": 2, "B": 16, "C": 9, "D": 9, "E": 15, "F": 9, "G": 3,
                 "H": 12, "I": 12, "J": 12, "K": 12})


def _breakdown_sheet(wb: Workbook, s: Summary) -> None:
    ws = wb.create_sheet("内訳")
    ws.sheet_view.showGridLines = False
    _, last = _group_table(ws, 2, 2, "担当者別", "担当者", s.by_staff)
    _, last = _group_table(ws, last + 4, 2, "顧客別", "顧客", s.by_customer)
    _, last = _group_table(ws, last + 4, 2, "商品別", "商品", s.by_product)
    _widths(ws, {"A": 2, "B": 30, "C": 9, "D": 9, "E": 15, "F": 9})


def _detail_sheet(wb: Workbook, records: list[OrderRecord]) -> None:
    ws = wb.create_sheet("明細")
    cols = ["CSV行", "受注ID", "受注日", "顧客コード", "顧客名", "地域", "担当者",
            "商品コード", "商品名", "カテゴリ", "数量", "単価", "金額", "要確認項目"]
    _header(ws, 1, 1, cols)
    for i, r in enumerate(records, start=2):
        values = [r.row_no, r.order_id, r.order_date, r.customer_code, r.customer_name, r.region,
                  r.staff, r.product_code, r.product_name, r.category, r.quantity, r.unit_price,
                  r.amount, "、".join(dict.fromkeys(r.flags))]
        fmts = [None, None, "yyyy-mm-dd", None, None, None, None, None, None, None, INT, YEN, YEN, None]
        fill = CHECK_FILL if r.flags else None
        for j, (v, f) in enumerate(zip(values, fmts), start=1):
            _body(ws.cell(row=i, column=j, value=v), f, fill)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{max(len(records) + 1, 2)}"
    _widths(ws, {"A": 7, "B": 12, "C": 12, "D": 11, "E": 22, "F": 8, "G": 10, "H": 11,
                 "I": 24, "J": 11, "K": 8, "L": 11, "M": 13, "N": 16})


def _issue_sheet(wb: Workbook, issues: list[Issue]) -> None:
    ws = wb.create_sheet("要確認リスト")
    cols = ["区分", "CSV行", "受注ID", "項目", "入力値", "内容", "対応のめやす", "対応状況", "メモ"]
    _header(ws, 1, 1, cols)
    for i, it in enumerate(issues, start=2):
        fill = FIX_FILL if it.level == LEVEL_FIX else CHECK_FILL
        values = [it.level, it.row_no, it.order_id, it.item, it.value, it.message, it.action, "未対応", ""]
        for j, v in enumerate(values, start=1):
            c = ws.cell(row=i, column=j, value=v)
            if isinstance(v, str):
                c.data_type = "s"  # "=" で始まる入力値も数式にせず文字として残す
            _body(c, fill=fill if j <= 4 else None, wrap=j in (6, 7, 9))
    if issues:
        dv = DataValidation(type="list", formula1='"未対応,対応中,対応済,問題なし"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"H2:H{len(issues) + 1}")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:I{max(len(issues) + 1, 2)}"
    _widths(ws, {"A": 9, "B": 7, "C": 12, "D": 11, "E": 14, "F": 46, "G": 46, "H": 11, "I": 24})


def _log_sheet(wb: Workbook, log: list[tuple[str, str]]) -> None:
    ws = wb.create_sheet("処理ログ")
    _header(ws, 1, 1, ["項目", "内容"])
    for i, (k, v) in enumerate(log, start=2):
        _body(ws.cell(row=i, column=1, value=k))
        c = ws.cell(row=i, column=2, value=v)
        c.data_type = "s"
        _body(c)
    _widths(ws, {"A": 22, "B": 70})


def write_report(path: str | Path, summary: Summary, records: list[OrderRecord], issues: list[Issue],
                 log: list[tuple[str, str]], source_name: str) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    _summary_sheet(wb, summary, source_name)
    _breakdown_sheet(wb, summary)
    _detail_sheet(wb, records)
    _issue_sheet(wb, issues)
    _log_sheet(wb, log)
    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb["サマリー"].page_setup.fitToHeight = 1  # サマリーは 1 枚に収める
    wb["要確認リスト"].sheet_properties.tabColor = "C00000"
    wb.save(path)
    return path
