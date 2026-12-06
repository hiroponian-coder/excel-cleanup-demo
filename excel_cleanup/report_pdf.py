"""One-page A4 PDF report (reportlab).  The IPAex Gothic font is bundled in
excel_cleanup/fonts so Japanese text renders the same on every machine."""
from __future__ import annotations

from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Table, TableStyle

from .aggregate import summarize

FONT_NAME = "IPAexGothic"
FONT_FILE = Path(__file__).parent / "fonts" / "ipaexg.ttf"
NAVY = colors.HexColor("#1F4E79")
LIGHT = colors.HexColor("#DDEBF7")
GRID = colors.HexColor("#BFBFBF")


def _register_font():
    if FONT_NAME not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont(FONT_NAME, str(FONT_FILE)))


def _yen(n) -> str:
    return f"{n:,}"


def _table(data, col_widths, total_row=True, right_from=1):
    t = Table(data, colWidths=col_widths)
    style = [
        ("FONT", (0, 0), (-1, -1), FONT_NAME, 8),
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("ALIGN", (right_from, 1), (-1, -1), "RIGHT"),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.4, GRID),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]
    if total_row:
        style += [("BACKGROUND", (0, -1), (-1, -1), LIGHT)]
    t.setStyle(TableStyle(style))
    return t


def write_pdf(result, path: Path, title: str = "売上集計レポート", note: str = ""):
    _register_font()
    s = summarize(result.clean)
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setTitle(title)
    W, H = A4
    left, right = 15 * 2.835, W - 15 * 2.835
    width = right - left
    y = H - 18 * 2.835

    c.setFillColor(NAVY)
    c.setFont(FONT_NAME, 18)
    c.drawString(left, y, title)
    y -= 15
    c.setFillColor(colors.HexColor("#595959"))
    c.setFont(FONT_NAME, 9)
    if s["period"]:
        c.drawString(left, y, f"対象期間: {s['period'][0]:%Y/%m/%d} 〜 {s['period'][1]:%Y/%m/%d}   店舗数: {len(s['stores'])}")
    y -= 8
    c.setStrokeColor(NAVY)
    c.setLineWidth(1.2)
    c.line(left, y, right, y)

    # KPI boxes
    y -= 12
    box_h = 46
    kpis = [("売上合計（円）", _yen(s["total_amount"])),
            ("整形済みの行数", _yen(len(result.clean))),
            ("要確認の行数", _yen(len(result.review))),
            ("除外した行数", _yen(len(result.removed)))]
    gap = 8
    bw = (width - gap * 3) / 4
    for i, (label, val) in enumerate(kpis):
        x = left + i * (bw + gap)
        c.setFillColor(LIGHT if i < 2 else colors.HexColor("#FDECEA" if i == 2 else "#F2F2F2"))
        c.setStrokeColor(GRID)
        c.roundRect(x, y - box_h, bw, box_h, 4, fill=1, stroke=1)
        c.setFillColor(colors.HexColor("#404040"))
        c.setFont(FONT_NAME, 8)
        c.drawString(x + 8, y - 14, label)
        c.setFillColor(colors.HexColor("#C00000") if i == 2 and result.review else NAVY)
        c.setFont(FONT_NAME, 17)
        c.drawString(x + 8, y - 36, val)
    y -= box_h + 18

    # monthly x store matrix
    c.setFillColor(NAVY)
    c.setFont(FONT_NAME, 11)
    c.drawString(left, y, "月別・店舗別の売上（円）")
    y -= 6
    data = [["月"] + s["stores"] + ["合計"]]
    for m in s["months"]:
        row = [s["matrix"][m][st] for st in s["stores"]]
        data.append([m] + [_yen(v) if v else "-" for v in row] + [_yen(sum(row))])
    col_tot = [sum(s["matrix"][m][st] for m in s["months"]) for st in s["stores"]]
    data.append(["合計"] + [_yen(v) for v in col_tot] + [_yen(sum(col_tot))])
    n = len(s["stores"]) + 2
    first = 52
    cw = [first] + [(width - first) / (n - 1)] * (n - 1)
    t = _table(data, cw)
    tw, th = t.wrap(width, 400)
    t.drawOn(c, left, y - th)
    y -= th + 22

    # per-store table + bars
    c.setFillColor(NAVY)
    c.setFont(FONT_NAME, 11)
    c.drawString(left, y, "店舗別の売上")
    y -= 6
    ranked = sorted(s["stores"], key=lambda st: -s["by_store"][st]["amount"])
    data = [["店舗", "件数", "数量", "金額（円）", "構成比"]]
    for st in ranked:
        d = s["by_store"][st]
        share = d["amount"] / s["total_amount"] * 100 if s["total_amount"] else 0
        data.append([st, _yen(d["count"]), _yen(d["qty"]), _yen(d["amount"]), f"{share:.1f}%"])
    data.append(["合計", _yen(len(result.clean)), _yen(s["total_qty"]), _yen(s["total_amount"]), "100.0%"])
    t = _table(data, [60, 38, 38, 66, 44])
    tw, th = t.wrap(300, 400)
    t.drawOn(c, left, y - th)

    # bar chart (drawn with plain rectangles, no extra library)
    cx = left + 270
    cwid = right - cx
    top = y
    c.setFillColor(colors.HexColor("#404040"))
    c.setFont(FONT_NAME, 8)
    c.drawString(cx, top - 10, "金額の比較")
    mx = max((s["by_store"][st]["amount"] for st in ranked), default=1) or 1
    bar_h, step = 13, 22
    label_w = 44
    for i, st in enumerate(ranked):
        by = top - 28 - i * step
        c.setFillColor(colors.HexColor("#404040"))
        c.setFont(FONT_NAME, 8)
        c.drawString(cx, by + 3, st)
        bl = (cwid - label_w - 4) * s["by_store"][st]["amount"] / mx
        c.setFillColor(NAVY)
        c.rect(cx + label_w, by, max(bl, 0), bar_h, fill=1, stroke=0)
    y -= max(th, 28 + len(ranked) * 22) + 14

    # top products (table) + monthly totals (bars)
    c.setFillColor(NAVY)
    c.setFont(FONT_NAME, 11)
    c.drawString(left, y, "商品別の売上（上位 8 件）")
    c.drawString(left + 330, y, "月別の売上合計")
    y -= 6
    top = sorted(s["by_product"].items(), key=lambda kv: -kv[1]["amount"])[:8]
    data = [["コード", "商品名", "数量", "金額（円）"]]
    for code, d in top:
        data.append([code, d["name"], _yen(d["qty"]), _yen(d["amount"])])
    t = _table(data, [40, 130, 36, 62], total_row=False, right_from=2)
    tw, th = t.wrap(300, 400)
    t.drawOn(c, left, y - th)
    mx = max((v["amount"] for v in s["by_month"].values()), default=1) or 1
    cx2 = left + 330
    for i, m in enumerate(s["months"]):
        by = y - 22 - i * 30
        c.setFillColor(colors.HexColor("#404040"))
        c.setFont(FONT_NAME, 8)
        c.drawString(cx2, by + 3, m)
        v = s["by_month"][m]["amount"]
        bl = (right - cx2 - 50 - 60) * v / mx
        c.setFillColor(NAVY)
        c.rect(cx2 + 50, by, max(bl, 0), 14, fill=1, stroke=0)
        c.setFillColor(colors.HexColor("#404040"))
        c.drawString(cx2 + 54 + max(bl, 0), by + 3, _yen(v))
    y -= max(th, 22 + len(s["months"]) * 30) + 18

    # top persons
    c.setFillColor(NAVY)
    c.setFont(FONT_NAME, 11)
    c.drawString(left, y, "担当者別の売上（上位 6 名）")
    y -= 6
    people = sorted(s["by_person"].items(), key=lambda kv: -kv[1]["amount"])[:6]
    data = [["担当者", "店舗", "件数", "金額（円）"]]
    for (store, person), d in people:
        data.append([person, store, _yen(d["count"]), _yen(d["amount"])])
    t = _table(data, [90, 70, 36, 72], total_row=False, right_from=2)
    tw, th = t.wrap(300, 400)
    t.drawOn(c, left, y - th)
    y -= th + 18

    # review notice
    c.setFillColor(colors.HexColor("#C00000"))
    c.setFont(FONT_NAME, 9)
    if result.review:
        c.drawString(left, y, f"※ 要確認 {len(result.review)} 行は、この集計に含まれていません。理由は xlsx の「要確認」シートにあります。")
    else:
        c.setFillColor(colors.HexColor("#404040"))
        c.drawString(left, y, "要確認の行はありません。")
    y -= 12
    c.setFillColor(colors.HexColor("#404040"))
    c.setFont(FONT_NAME, 8)
    c.drawString(left, y, f"空行・合計行・重複として除外した {len(result.removed)} 行は、xlsx の「除外ログ」シートにあります。")

    if note:
        c.setFillColor(colors.HexColor("#7F7F7F"))
        c.setFont(FONT_NAME, 8)
        c.drawString(left, 14 * 2.835, note)
    c.showPage()
    c.save()
    return path
