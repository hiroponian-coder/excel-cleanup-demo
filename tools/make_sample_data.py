"""Generate the FICTIONAL sample input in sample/input (deterministic).

Six files, each from a different 'store' with its own layout and quirks: encodings,
full/half-width, date styles, lost leading zeros, duplicates, blank rows and
total rows.  Run:  python tools/make_sample_data.py
"""
import csv
import datetime as dt
import io
import random
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "sample" / "input"
OUT.mkdir(parents=True, exist_ok=True)

PRODUCTS = [  # code, name, unit price (all fictional)
    ("00101", "ブレンドコーヒー豆 200g", 1080),
    ("00102", "浅煎りコーヒー豆 200g", 1280),
    ("00103", "ドリップバッグ 10個入", 980),
    ("00205", "マグカップ 白", 1650),
    ("00206", "タンブラー 480ml", 2480),
    ("00310", "ドリップケトル", 4800),
    ("00311", "手挽きコーヒーミル", 5500),
    ("00412", "ギフトセット A", 3300),
]
PRICE = {c: p for c, _, p in PRODUCTS}
NAME = {c: n for c, n, _ in PRODUCTS}
rng = random.Random(7)


def rows(start, end, persons, n):
    """n random sales between two dates: (date, person, code, qty)."""
    days = (end - start).days
    out, seen = [], set()
    while len(out) < n:
        d = start + dt.timedelta(days=rng.randint(0, days))
        code = rng.choice(PRODUCTS)[0]
        row = (d, rng.choice(persons), code, rng.choice([1, 1, 1, 2, 2, 3, 4]))
        if row[:3] in seen:  # keep the only duplicates the deliberate ones
            continue
        seen.add(row[:3])
        out.append(row)
    out.sort(key=lambda r: r[0])
    return out


def amt(code, qty):
    return PRICE[code] * qty


def d(y, m, dd):
    return dt.date(y, m, dd)


def write_csv(name, header, body, encoding, bom=False):
    buf = io.StringIO(newline="")
    w = csv.writer(buf, lineterminator="\r\n")
    w.writerow(header)
    w.writerows(body)
    data = buf.getvalue().encode(encoding)
    (OUT / name).write_bytes((b"\xef\xbb\xbf" if bom else b"") + data)


def jp_era(date):
    return f"R{date.year - 2018}.{date.month}.{date.day}"


def fw(s):  # to full-width digits
    return "".join(chr(ord(c) + 0xFEE0) if c.isdigit() else c for c in str(s))


# ---- 1. Shibuya: UTF-8 with BOM.  Zeros lost in codes, blank row, duplicate, total row.
P = ["青木 一郎", "伊藤 美咲", "上田 健"]
data = rows(d(2026, 11, 2), d(2026, 12, 3), P, 28)
body = []
for i, (dd, who, code, q) in enumerate(data):
    c = str(int(code)) if i % 3 else code  # Excel drops the leading zeros
    body.append([f"{dd.year}/{dd.month}/{dd.day}", "渋谷店", who, c, NAME[code], q, PRICE[code], f"{amt(code, q):,}"])
body.insert(9, [""] * 8)
body.insert(14, list(body[4]))  # the same line pasted twice
body.append(["合計", "", "", "", "", sum(r[3] for r in data), "", f"{sum(amt(r[2], r[3]) for r in data):,}"])
write_csv("shibuya_2026-11.csv", ["日付", "店舗", "担当者", "商品コード", "商品名", "数量", "単価", "金額"], body, "utf-8", bom=True)

# ---- 2. Umeda: Shift_JIS.  Reiwa dates, full-width digits, yen signs, half-width kana, store alias.
P = ["岡本 直子", "加藤 誠", "木村 彩"]
data = rows(d(2026, 12, 1), d(2026, 12, 15), P, 25)
body = []
for i, (dd, who, code, q) in enumerate(data):
    date_txt = [jp_era(dd), f"令和8年{dd.month}月{dd.day}日", f"{dd.year}/{dd.month:02d}/{dd.day:02d}"][i % 3]
    name = NAME[code].replace("コーヒー", "ｺｰﾋｰ") if i % 4 == 0 else NAME[code]
    body.append([date_txt, "梅田本店" if i % 2 else "梅田店", who.replace(" ", "　"), code, name,
                 fw(q), f"￥{PRICE[code]:,}", f"{amt(code, q):,}円"])
body.insert(7, list(body[2]))
body.insert(8, list(body[3]))
body.append(["", "", "", "", "", "", "", ""])
write_csv("umeda_202612.csv", ["売上日", "店舗名", "担当", "コード", "品名", "個数", "価格", "売上金額"], body, "cp932")

# ---- 3. Sakae: xlsx, title block + store name above the table, one sheet per month.
P = ["工藤 大輔", "小林 真由"]
wb = Workbook()
wb.remove(wb.active)
for month, (a, b) in {11: (d(2026, 11, 5), d(2026, 11, 30)), 12: (d(2026, 12, 1), d(2026, 12, 10))}.items():
    ws = wb.create_sheet(f"{month}月")
    ws["A1"] = f"サンプル珈琲 栄店 売上表（{month}月）"
    ws["A2"] = "店舗名：栄店"
    ws.append([])
    ws.append(["日にち", "担当者", "品番", "商品名", "数", "単価", "金額"])
    data = rows(a, b, P, 13)
    for i, (dd, who, code, q) in enumerate(data):
        if i in (3, 8):  # typed without a year
            cell = f"{dd.month}月{dd.day}日"
        else:
            cell = dt.datetime(dd.year, dd.month, dd.day)
        ws.append([cell, who, int(code), NAME[code], q, PRICE[code], amt(code, q)])
        if not isinstance(cell, str):
            ws.cell(row=ws.max_row, column=1).number_format = "yyyy/m/d"
    ws.append(["合計", None, None, None, sum(r[3] for r in data), None, sum(amt(r[2], r[3]) for r in data)])
wb.save(OUT / "sakae_2026.xlsx")

# ---- 4. Tenjin: Shift_JIS.  Full-width dates, a return (△), unknown code, impossible date, empty amount.
P = ["斉藤 亮", "清水 結衣", "杉山 翼"]
data = rows(d(2026, 11, 20), d(2026, 12, 10), P, 22)
body = []
for i, (dd, who, code, q) in enumerate(data):
    date_txt = [fw(f"{dd.year}／{dd.month:02d}／{dd.day:02d}"), f"{dd.year}年{dd.month}月{dd.day}日", f"{dd.month}月{dd.day}日"][i % 3]
    body.append([date_txt, "福岡天神店" if i % 4 == 0 else "天神店", who, code, NAME[code], q, PRICE[code], f"{amt(code, q):,}円"])
body[5] = [body[5][0], "天神店", P[0], "00103", NAME["00103"], "-1", 980, "△980"]  # return
body[8][3] = "00999"  # not in the product master
body[11][0] = "2026/11/31"  # no such day
body[14][7] = ""  # amount missing
body[17][7] = f"{PRICE[body[17][3]] * int(body[17][5]) + 100:,}円"  # amount does not match
write_csv("tenjin_2026-11-12.csv", ["日付", "店舗", "担当者", "商品コード", "商品名", "数量", "単価", "金額"], body, "cp932")

# ---- 5. Odori: xlsx, columns in another order, mixed date types, codes formatted as 00000, blank rows, duplicate.
P = ["高橋 優", "田中 恵"]
wb = Workbook()
ws = wb.active
ws.title = "売上"
ws.append(["担当者", "日付", "商品コード", "商品名", "単価", "数量", "金額", "店舗"])
data = rows(d(2026, 11, 25), d(2026, 12, 12), P, 20)
for i, (dd, who, code, q) in enumerate(data):
    cell = [dt.datetime(dd.year, dd.month, dd.day), f"{dd.year}-{dd.month:02d}-{dd.day:02d}", f"{dd.year}{dd.month:02d}{dd.day:02d}"][i % 3]
    ws.append([who, cell, int(code), NAME[code], PRICE[code], q, amt(code, q), "大通 店" if i % 5 == 0 else "大通店"])
    r = ws.max_row
    ws.cell(row=r, column=3).number_format = "00000"  # shows 00101, stored as 101
    if not isinstance(cell, str):
        ws.cell(row=r, column=2).number_format = "yyyy/m/d"
ws.insert_rows(6)
ws.insert_rows(15)
ws.append([c.value for c in ws[8]])  # duplicate of an earlier line
ws.cell(row=ws.max_row, column=2).number_format = ws.cell(row=8, column=2).number_format
ws.cell(row=ws.max_row, column=3).number_format = "00000"
ws.cell(row=10, column=7).value = ws.cell(row=10, column=7).value + 500  # wrong amount
wb.save(OUT / "odori_sales.xlsx")

# ---- 6. Minato: UTF-8 without BOM.  Header with spaces, Reiwa/dotted dates, units in cells, blank person.
P = ["中村 悠", "西村 莉子"]
data = rows(d(2026, 12, 1), d(2026, 12, 14), P, 20)
body = []
for i, (dd, who, code, q) in enumerate(data):
    date_txt = [f"令和8年{dd.month}月{dd.day}日", f"{dd.year}.{dd.month:02d}.{dd.day:02d}", f"{dd.month}月{dd.day}日"][i % 3]
    body.append([date_txt, "港町　店", who, code, NAME[code], f"{q}個", f"{PRICE[code]:,}", f"{amt(code, q):,}"])
body[6][2] = ""  # person not filled in
write_csv("minato_dec.csv", ["　日付　", "店舗", "担当者", " 商品コード ", "商品名", "数量", "単価", "金額"], body, "utf-8")

# ---- master + aliases
with open(ROOT / "sample" / "products.csv", "w", encoding="utf-8", newline="") as f:
    w = csv.writer(f, lineterminator="\n")
    w.writerow(["code", "name", "price"])
    for c, n, p in PRODUCTS:
        w.writerow([c, n, p])
(ROOT / "sample" / "aliases.json").write_text(
    '{\n  "stores": {\n    "梅田本店": "梅田店",\n    "福岡天神店": "天神店"\n  }\n}\n', encoding="utf-8")
print("written to", OUT)
