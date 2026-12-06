"""Make the README images in docs/ from the real sample input/output.

  python tools/make_docs_images.py      (needs matplotlib and pymupdf)

before.png     : excerpts of the messy input files (decoded the way Excel would
                 show them, plus one file opened with the wrong encoding)
after_xlsx.png : cells of sample/output/sales_clean.xlsx drawn as a table
                 (a rendering of the file's contents, not an Excel screenshot)
after_pdf.png  : page 1 of sample/output/sales_report.pdf
"""
import csv
import io
import re
import sys
import unicodedata
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pymupdf
from matplotlib import font_manager
from matplotlib.patches import Rectangle
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from excel_cleanup.reader import decode_bytes  # noqa: E402

FONT = ROOT / "excel_cleanup" / "fonts" / "ipaexg.ttf"
font_manager.fontManager.addfont(str(FONT))
plt.rcParams["font.family"] = "IPAexGothic"
NAVY, RED, REDBG, GRID = "#1F4E79", "#C00000", "#FDE2E0", "#BFBFBF"


def w(text):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(text))


def draw_grid(ax, x0, y0, header, rows, highlight=None, hfill=NAVY, unit=7.5, rh=20, total_from=None):
    """Draw a table; returns the y just below it.  y grows downward."""
    highlight = highlight or (lambda r, c, v: False)
    widths = [max(w(header[j]), *(w(r[j]) for r in rows)) + 2 for j in range(len(header))]
    x = x0
    xs = []
    for wd in widths:
        xs.append(x)
        x += wd * unit
    for j, h in enumerate(header):
        ax.add_patch(Rectangle((xs[j], y0), widths[j] * unit, rh, fc=hfill, ec=GRID, lw=0.5))
        ax.text(xs[j] + 6, y0 + rh / 2, h, color="white", va="center", ha="left", fontsize=8.5, weight="bold")
    for i, row in enumerate(rows):
        y = y0 + rh * (i + 1)
        is_total = total_from is not None and i >= total_from
        for j, v in enumerate(row):
            bad = highlight(i, j, v)
            fc = "#DDEBF7" if is_total else (REDBG if bad else "white")
            ax.add_patch(Rectangle((xs[j], y), widths[j] * unit, rh, fc=fc, ec=GRID, lw=0.5))
            num = isinstance(v, (int, float)) or re.fullmatch(r"[\d,]+", str(v) or "x")
            ha = "right" if (num and j > 0 and not is_total) else "left"
            tx = xs[j] + widths[j] * unit - 6 if ha == "right" else xs[j] + 6
            ax.text(tx, y + rh / 2, v, va="center", ha=ha, fontsize=8.5, weight="bold" if is_total else None,
                    color=RED if bad else "black")
    return y0 + rh * (len(rows) + 1), x


def fig_canvas(wid, hei):
    fig = plt.figure(figsize=(wid, hei), dpi=110)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, wid * 110)   # pixel coordinates (dpi 110)
    ax.set_ylim(hei * 110, 0)
    ax.axis("off")
    return fig, ax


def caption(ax, x, y, text, color="#222", size=10, weight="bold"):
    ax.text(x, y, text, fontsize=size, color=color, weight=weight, va="center")


def csv_rows(path):
    text, enc = decode_bytes(path.read_bytes())
    return list(csv.reader(io.StringIO(text, newline=""))), enc


# --------------------------------------------------------------------- before
_FT = font_manager.get_font(str(FONT))


def renderable(text):
    return "".join(c if _FT.get_char_index(ord(c)) or c == " " else "□" for c in text)


def before():
    inp = ROOT / "sample" / "input"
    L, R = 20, 900
    fig, ax = fig_canvas(16, 5.3)
    ax.text(L, 30, "Before: six files from six stores, each laid out differently  /  入力: 店舗ごとに書式がばらばらの 6 ファイル（すべて架空）",
            fontsize=13, weight="bold", color=NAVY, va="center")
    isdate = lambda v: bool(re.fullmatch(r"\d{4}/\d\d/\d\d", v))

    # (a) shibuya: UTF-8 with BOM
    rows, enc = csv_rows(inp / "shibuya_2026-11.csv")
    caption(ax, L, 70, f"shibuya_2026-11.csv  ({enc})")
    sel = rows[1:5] + [rows[10]] + [rows[15]] + [rows[-1]]
    y, _ = draw_grid(ax, L, 85, rows[0], sel, lambda r, c, v: (c == 3 and 0 < len(v) < 5) or r in (4, 6, 7))
    ax.text(L, y + 12, "red: leading zeros lost in the code / blank row / duplicate row / total row mixed in", fontsize=8.5, color=RED, va="center")

    # (b) umeda opened with the wrong encoding
    caption(ax, L, 290, "umeda_202612.csv  (Shift_JIS) opened as UTF-8  /  文字コードを間違えて開くと")
    lines = (inp / "umeda_202612.csv").read_bytes().decode("utf-8", errors="replace").splitlines()[:4]
    ax.add_patch(Rectangle((L, 305), 840, 80, fc="#F7F7F7", ec=GRID, lw=0.6))
    for i, ln in enumerate(lines):
        ax.text(L + 6, 320 + i * 17, renderable(ln)[:80], fontsize=8.5, color=RED, va="center")

    # (c) the same file decoded correctly
    rows, enc = csv_rows(inp / "umeda_202612.csv")
    caption(ax, L, 410, f"same file read correctly  ({enc})")
    sel = rows[1:6]
    hl = lambda r, c, v: (c == 0 and not isdate(v)) or (c == 1 and "本店" in v) or (c in (5, 6, 7) and not (v.isascii() and v.isdigit()))
    y, _ = draw_grid(ax, L, 425, rows[0], sel, hl)
    ax.text(L, y + 12, "red: Reiwa dates (R8.12.1) / store name variant / full-width digits / ￥ and 円 inside numbers", fontsize=8.5, color=RED, va="center")

    # (d) tenjin
    rows, enc = csv_rows(inp / "tenjin_2026-11-12.csv")
    caption(ax, R, 70, f"tenjin_2026-11-12.csv  ({enc})")
    cols = [0, 1, 3, 5, 6, 7]
    sel = [[rows[i][c] for c in cols] for i in (1, 2, 3, 6, 9, 12, 14, 17)]
    hdr = [rows[0][c] for c in cols]

    def hl2(r, c, v):
        if c == 0:
            return not isdate(v)
        if c == 1:
            return v != "天神店"
        if c == 5:
            return not v.replace(",", "").isdigit()
        return False
    y, _ = draw_grid(ax, R, 85, hdr, sel, hl2)
    ax.text(R, y + 12, "red: full-width / 年月日 / no-year dates, 福岡天神店 vs 天神店, △ negative, empty amount", fontsize=8.5, color=RED, va="center")

    # (e) sakae
    wb = load_workbook(inp / "sakae_2026.xlsx", data_only=True)
    ws = wb["11月"]
    caption(ax, R, 320, "sakae_2026.xlsx  (xlsx, one sheet per month)")
    vals = [[("" if c is None else (f"{c:%Y/%m/%d}" if hasattr(c, "year") else str(c))) for c in r]
            for r in ws.iter_rows(min_row=1, max_row=17, max_col=7, values_only=True)]
    for i in range(2):
        ax.text(R + 4, 345 + i * 16, vals[i][0], fontsize=8.5, color=RED, va="center")
    nodate = [r for r in vals[4:] if re.fullmatch(r"\d+月\d+日", r[0])][:1]
    sel = vals[4:7] + nodate
    y, _ = draw_grid(ax, R, 380, vals[3], sel, lambda r, c, v: (c == 2 and v.isdigit() and len(v) < 5) or (c == 0 and not isdate(v)))
    ax.text(R, y + 12, "red: title rows above the table, store name outside the table (no store column),", fontsize=8.5, color=RED, va="center")
    ax.text(R, y + 28, "date without a year, product codes stored as numbers (zeros gone)", fontsize=8.5, color=RED, va="center")
    fig.savefig(ROOT / "docs" / "before.png")
    plt.close(fig)


# ----------------------------------------------------------------- after xlsx
def fmt(v):
    if hasattr(v, "year"):
        return f"{v:%Y/%m/%d}"
    if isinstance(v, int):
        return f"{v:,}"
    return "" if v is None else str(v)


def after_xlsx():
    wb = load_workbook(ROOT / "sample" / "output" / "sales_clean.xlsx")
    fig, ax = fig_canvas(16, 6.2)
    ax.text(20, 30, "After: sales_clean.xlsx  /  出力: 整形済みの 1 つの表 + 集計 + 要確認シート（ファイルのセルの中身を描画した図）",
            fontsize=13, weight="bold", color=NAVY, va="center")
    x = 20
    for name in wb.sheetnames:
        wd = w(name) * 7 + 24
        ax.add_patch(Rectangle((x, 50), wd, 22, fc="#DDEBF7" if name in ("整形済みデータ", "月別集計", "要確認") else "#F2F2F2", ec=GRID, lw=0.6))
        ax.text(x + wd / 2, 61, name, ha="center", va="center", fontsize=8.5, color=RED if name == "要確認" else "black")
        x += wd + 4

    ws = wb["整形済みデータ"]
    data = [[fmt(c.value) for c in r][:8] for r in ws.iter_rows(min_row=1, max_row=11)]
    n = ws.max_row - 2
    tot_q = sum(r.value for r in ws["F"][1:n + 1])
    tot_a = sum(r.value for r in ws["H"][1:n + 1])
    caption(ax, 20, 95, "整形済みデータ  (filter, frozen header, totals row that follows the filter)")
    rows = data[1:] + [["合計（絞り込みに連動）", "", "", "", "", f"{tot_q:,}", "", f"{tot_a:,}"]]
    y, xe = draw_grid(ax, 20, 108, data[0], rows, total_from=len(rows) - 1)

    ws = wb["月別集計"]
    mdata = [[fmt(c.value) for c in r] for r in ws.iter_rows(min_row=1, max_row=ws.max_row - 2)]
    body = mdata[1:-1]
    for r in body:
        r[-1] = f"{sum(int(v.replace(',', '')) for v in r[1:-1]):,}"
    tot = ["合計"] + [f"{sum(int(r[j].replace(',', '')) for r in body):,}" for j in range(1, len(mdata[0]) - 1)]
    tot.append(f"{sum(int(v.replace(',', '')) for v in tot[1:]):,}")
    caption(ax, 20, y + 28, "月別集計  (month x store, SUM totals)")
    y2, _ = draw_grid(ax, 20, y + 41, mdata[0], body + [tot], total_from=len(body))

    ws = wb["要確認"]
    caption(ax, 20, y2 + 28, "要確認  (nothing guessed: reason + the original value, so the source can be fixed)", color=RED)
    rr = [[fmt(c.value) for c in r] for r in ws.iter_rows(min_row=1, max_row=ws.max_row)]
    rr = [[r[0], r[2], r[3], r[4], r[11]] for r in rr]
    rr[0] = ["元ファイル", "行", "理由", "元の値: 日付", "元の値: 金額"]
    draw_grid(ax, 20, y2 + 41, rr[0], rr[1:], hfill=RED)
    fig.savefig(ROOT / "docs" / "after_xlsx.png")
    plt.close(fig)


def after_pdf():
    doc = pymupdf.open(ROOT / "sample" / "output" / "sales_report.pdf")
    doc[0].get_pixmap(dpi=110).save(ROOT / "docs" / "after_pdf.png")


if __name__ == "__main__":
    (ROOT / "docs").mkdir(exist_ok=True)
    before()
    after_xlsx()
    after_pdf()
    print("docs images written")
