"""Write the workbook: cleaned data, monthly / store summaries, review list, log.

Totals are live Excel formulas (SUM / SUBTOTAL) so the file stays editable.
"""
from __future__ import annotations

import unicodedata
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .aggregate import summarize
from .reader import COLUMNS

FONT = "Yu Gothic"
HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
REVIEW_FILL = PatternFill("solid", fgColor="C00000")
TOTAL_FILL = PatternFill("solid", fgColor="DDEBF7")
BAND_FILL = PatternFill("solid", fgColor="F5F9FC")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
YEN = '#,##0;[Red]-#,##0'

LABELS = {"date": "日付", "store": "店舗", "person": "担当者", "code": "商品コード",
          "name": "商品名", "qty": "数量", "price": "単価", "amount": "金額"}


def _width(text) -> int:
    """Display width: full-width characters count double."""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(text))


def _autofit(ws, minimum=8, maximum=60):
    widths = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is None or (isinstance(c.value, str) and c.value.startswith("=")):
                w = 12 if c.value else 0
            elif hasattr(c.value, "year"):
                w = 12
            elif isinstance(c.value, (int, float)):
                w = len(f"{c.value:,}") + 2
            else:
                w = max(_width(line) for line in str(c.value).split("\n")) + 2
            widths[c.column] = max(widths.get(c.column, 0), w)
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = max(minimum, min(maximum, w))


def _header(ws, row, labels, fill=HEAD_FILL):
    for j, text in enumerate(labels, 1):
        c = ws.cell(row=row, column=j, value=text)
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDER
    ws.row_dimensions[row].height = 22


def _body_font(cell, bold=False):
    cell.font = Font(name=FONT, bold=bold)
    cell.border = BORDER


def write_workbook(result, path: Path, title: str = "売上集計"):
    s = summarize(result.clean)
    wb = Workbook()

    # ---- 概要
    ws = wb.active
    ws.title = "概要"
    ws["A1"] = title
    ws["A1"].font = Font(name=FONT, bold=True, size=16)
    if s["period"]:
        ws["A2"] = f"対象期間: {s['period'][0]:%Y/%m/%d} 〜 {s['period'][1]:%Y/%m/%d}"
    ws["A2"].font = Font(name=FONT, color="595959")
    ws["A4"] = "入力ファイルごとの結果"
    ws["A4"].font = Font(name=FONT, bold=True)
    _header(ws, 5, ["ファイル", "文字コード", "データ行", "整形済み", "要確認", "除外（空行・合計・重複）"])
    r = 6
    for f in result.files:
        for j, v in enumerate([f["file"], f["encoding"], f["rows"], f["clean"], f["review"], f["removed"]], 1):
            c = ws.cell(row=r, column=j, value=v)
            _body_font(c)
            if j >= 3:
                c.number_format = "#,##0"
        r += 1
    ws.cell(row=r, column=1, value="合計")
    for j in range(3, 7):
        col = get_column_letter(j)
        ws.cell(row=r, column=j, value=f"=SUM({col}6:{col}{r - 1})").number_format = "#,##0"
    for j in range(1, 7):
        c = ws.cell(row=r, column=j)
        _body_font(c, bold=True)
        c.fill = TOTAL_FILL
    ws.cell(row=r + 2, column=1, value="「要確認」シートの行は集計に入っていません。確認して元データを直し、もう一度実行してください。").font = Font(name=FONT, color="C00000")
    _autofit(ws)
    ws.column_dimensions["A"].width = 30

    # ---- 整形済みデータ
    ws = wb.create_sheet("整形済みデータ")
    cols = ["date", "store", "person", "code", "name", "qty", "price", "amount"]
    _header(ws, 1, [LABELS[c] for c in cols] + ["元ファイル", "元の行"])
    for i, rec in enumerate(result.clean, 2):
        for j, k in enumerate(cols, 1):
            c = ws.cell(row=i, column=j, value=rec[k])
            _body_font(c)
            if k == "date":
                c.number_format = "yyyy/mm/dd"
                c.alignment = Alignment(horizontal="center")
            elif k == "code":
                c.number_format = "@"  # keep leading zeros
                c.alignment = Alignment(horizontal="center")
            elif k in ("qty",):
                c.number_format = "#,##0;[Red]-#,##0"
            elif k in ("price", "amount"):
                c.number_format = YEN
        src = f"{rec['file']}" + (f" / {rec['sheet']}" if rec["sheet"] else "")
        for j, v in ((9, src), (10, rec["row"])):
            c = ws.cell(row=i, column=j, value=v)
            _body_font(c)
            c.font = Font(name=FONT, color="7F7F7F")
        if i % 2 == 1:
            for j in range(1, 11):
                ws.cell(row=i, column=j).fill = BAND_FILL
    last = len(result.clean) + 1
    tot = last + 1
    ws.cell(row=tot, column=1, value="合計（絞り込みに連動）")
    ws.cell(row=tot, column=6, value=f"=SUBTOTAL(109,F2:F{last})").number_format = "#,##0;[Red]-#,##0"
    ws.cell(row=tot, column=8, value=f"=SUBTOTAL(109,H2:H{last})").number_format = YEN
    for j in range(1, 11):
        c = ws.cell(row=tot, column=j)
        _body_font(c, bold=True)
        c.fill = TOTAL_FILL
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:J{last}"
    _autofit(ws)
    ws.column_dimensions["A"].width = 22

    # ---- 月別集計 (month x store)
    ws = wb.create_sheet("月別集計")
    _header(ws, 1, ["月"] + s["stores"] + ["合計"])
    for i, m in enumerate(s["months"], 2):
        ws.cell(row=i, column=1, value=m)
        for j, st in enumerate(s["stores"], 2):
            ws.cell(row=i, column=j, value=s["matrix"][m][st]).number_format = YEN
        end = get_column_letter(len(s["stores"]) + 1)
        ws.cell(row=i, column=len(s["stores"]) + 2, value=f"=SUM(B{i}:{end}{i})").number_format = YEN
    tr = len(s["months"]) + 2
    ws.cell(row=tr, column=1, value="合計")
    for j in range(2, len(s["stores"]) + 3):
        col = get_column_letter(j)
        ws.cell(row=tr, column=j, value=f"=SUM({col}2:{col}{tr - 1})").number_format = YEN
    for i in range(2, tr + 1):
        for j in range(1, len(s["stores"]) + 3):
            c = ws.cell(row=i, column=j)
            _body_font(c, bold=(i == tr or j == len(s["stores"]) + 2))
            if i == tr or j == len(s["stores"]) + 2:
                c.fill = TOTAL_FILL
    ws.cell(row=tr + 2, column=1, value="単位: 円。金額は「整形済みデータ」の金額の合計。").font = Font(name=FONT, color="595959")
    ws.freeze_panes = "B2"
    _autofit(ws, minimum=12)

    # ---- 店舗別集計
    ws = wb.create_sheet("店舗別集計")
    _header(ws, 1, ["店舗", "件数", "数量", "金額", "構成比"])
    n = len(s["stores"])
    for i, st in enumerate(s["stores"], 2):
        d = s["by_store"][st]
        for j, v in enumerate([st, d["count"], d["qty"], d["amount"], f"=D{i}/$D${n + 2}"], 1):
            c = ws.cell(row=i, column=j, value=v)
            _body_font(c)
        ws.cell(row=i, column=2).number_format = "#,##0"
        ws.cell(row=i, column=3).number_format = "#,##0;[Red]-#,##0"
        ws.cell(row=i, column=4).number_format = YEN
        ws.cell(row=i, column=5).number_format = "0.0%"
    tr = n + 2
    ws.cell(row=tr, column=1, value="合計")
    for j, fmt in ((2, "#,##0"), (3, "#,##0;[Red]-#,##0"), (4, YEN)):
        col = get_column_letter(j)
        ws.cell(row=tr, column=j, value=f"=SUM({col}2:{col}{tr - 1})").number_format = fmt
    ws.cell(row=tr, column=5, value=f"=SUM(E2:E{tr - 1})").number_format = "0.0%"
    for j in range(1, 6):
        c = ws.cell(row=tr, column=j)
        _body_font(c, bold=True)
        c.fill = TOTAL_FILL
    ws.freeze_panes = "A2"
    _autofit(ws, minimum=12)

    # ---- 要確認
    ws = wb.create_sheet("要確認")
    _header(ws, 1, ["元ファイル", "シート", "行", "理由"] + [f"元の値: {LABELS[c]}" for c in COLUMNS], fill=REVIEW_FILL)
    for i, rv in enumerate(result.review, 2):
        vals = [rv["file"], rv["sheet"], rv["row"], rv["reason"]] + [rv[c] for c in COLUMNS]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row=i, column=j, value=v)
            _body_font(c)
            c.alignment = Alignment(vertical="top", wrap_text=(j == 4))
            if j > 4:
                c.number_format = "@"
    if not result.review:
        ws["A2"] = "要確認の行はありません。"
    ws.freeze_panes = "A2"
    _autofit(ws)
    ws.column_dimensions["D"].width = 60

    # ---- 除外ログ
    ws = wb.create_sheet("除外ログ")
    _header(ws, 1, ["元ファイル", "シート", "行", "理由", "内容"])
    for i, rm in enumerate(result.removed, 2):
        for j, v in enumerate([rm["file"], rm["sheet"], rm["row"], rm["reason"], rm["detail"]], 1):
            _body_font(ws.cell(row=i, column=j, value=v))
    ws.freeze_panes = "A2"
    _autofit(ws)

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path
