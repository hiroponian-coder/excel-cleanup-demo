"""Turn raw rows into: clean rows / rows needing review / removed rows.

Rules (nothing is guessed):
* empty rows and total rows (合計・小計 ...) are removed and listed in the log
* a row is "clean" only if date, store, person, product code, quantity, unit
  price and amount are all readable and amount == quantity * unit price
* anything else goes to the review list with the reason(s)
* exact duplicates of a clean row are removed and listed in the log
"""
from __future__ import annotations

import datetime as dt
import json
import re
from dataclasses import dataclass, field
from pathlib import Path

from .normalize import (is_empty, norm_label, norm_text, parse_code, parse_date,
                        parse_number)
from .reader import COLUMNS, RawRow, find_input_files, read_file

_TOTAL_RE = re.compile(r"^(総?合計|小計|総計|計|total|subtotal|grand ?total)\b.{0,8}$", re.IGNORECASE)


@dataclass
class Config:
    default_year: int | None = None
    code_width: int = 5
    products: dict = field(default_factory=dict)  # code -> {"name":, "price":}
    store_aliases: dict = field(default_factory=dict)  # variant -> canonical
    keep_duplicates: bool = False


@dataclass
class Result:
    clean: list = field(default_factory=list)  # dicts
    review: list = field(default_factory=list)  # dicts
    removed: list = field(default_factory=list)  # dicts
    files: list = field(default_factory=list)  # per-file stats


def load_products(path: Path) -> dict:
    """products.csv: code,name,price (UTF-8 or Shift_JIS)."""
    import csv
    import io

    from .reader import decode_bytes

    text, _ = decode_bytes(Path(path).read_bytes())
    out = {}
    for row in csv.DictReader(io.StringIO(text, newline="")):
        code, _ = parse_code(row.get("code") or row.get("コード") or row.get("商品コード"))
        name = norm_label(row.get("name") or row.get("商品名") or "")
        if code:
            out[code] = {"name": name}
    return out


def load_aliases(path: Path) -> dict:
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    return {norm_label(k): norm_label(v) for k, v in data.get("stores", {}).items()}


def _blank(row: RawRow) -> bool:
    return all(is_empty(v) for v in row.cells.values())


def _is_total(row: RawRow) -> bool:
    if not is_empty(row.cells["code"]):
        return False
    return any(_TOTAL_RE.match(norm_text(v).replace(" ", "")) for v in row.cells.values() if not is_empty(v))


def clean_row(row: RawRow, cfg: Config):
    """Return (record | None, [reasons])."""
    reasons = []
    c = row.cells

    date, why = parse_date(c["date"], cfg.default_year)
    if why:
        reasons.append("日付: " + why)

    store = norm_label(c["store"]) if not is_empty(c["store"]) else norm_label(row.store_hint)
    if not store:
        reasons.append("店舗: 空欄（表の上にも店舗名の記載なし）")
    store = cfg.store_aliases.get(store, store)

    person = norm_label(c["person"])
    if not person:
        reasons.append("担当者: 空欄")

    code, why = parse_code(c["code"], cfg.code_width)
    if why:
        reasons.append(why)
    elif cfg.products and code not in cfg.products:
        reasons.append(f"商品コード: 商品マスターに無い（{code}）")

    name = cfg.products[code]["name"] if code in cfg.products else norm_label(c["name"])

    qty, why = parse_number(c["qty"])
    if why:
        reasons.append("数量: " + why)
    elif not isinstance(qty, int) or qty == 0:
        reasons.append(f"数量: 0以外の整数でない（{qty}）")

    price, why = parse_number(c["price"])
    if why:
        reasons.append("単価: " + why)
    elif not isinstance(price, int) or price < 0:
        reasons.append(f"単価: 0以上の整数でない（{price}）")

    amount, why = parse_number(c["amount"])
    if why:
        reasons.append("金額: " + why)
    elif not isinstance(amount, int):
        reasons.append(f"金額: 整数でない（{amount}）")

    if (not reasons and amount != qty * price):
        reasons.append(f"金額が 数量×単価 と合わない（{amount} ≠ {qty}×{price}={qty * price}）")

    if reasons:
        return None, reasons
    return {"date": date, "store": store, "person": person, "code": code, "name": name,
            "qty": qty, "price": price, "amount": amount}, []


def _raw_text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S") if (v.hour or v.minute or v.second) else v.strftime("%Y-%m-%d")
    return str(v)


def run(input_dir: Path, cfg: Config) -> Result:
    res = Result()
    seen = {}  # dedupe key -> "file:row"
    for path in find_input_files(Path(input_dir)):
        rd = read_file(path)
        stat = {"file": rd.file, "encoding": rd.encoding or "-", "rows": 0, "clean": 0,
                "review": 0, "removed": 0}
        for sheet, msg in rd.problems:
            stat["review"] += 1
            res.review.append({"file": rd.file, "sheet": sheet, "row": "", "reason": msg,
                               **{c: "" for c in COLUMNS}})
        for row in rd.rows:
            where = f"{row.file}{'/' + row.sheet if row.sheet else ''}:{row.rownum}行目"
            if _blank(row):
                stat["removed"] += 1
                res.removed.append({"file": row.file, "sheet": row.sheet, "row": row.rownum,
                                    "reason": "空行", "detail": ""})
                continue
            stat["rows"] += 1
            if _is_total(row):
                stat["rows"] -= 1
                stat["removed"] += 1
                res.removed.append({"file": row.file, "sheet": row.sheet, "row": row.rownum,
                                    "reason": "合計行", "detail": " / ".join(
                                        norm_text(v) for v in row.cells.values() if not is_empty(v))})
                continue
            rec, reasons = clean_row(row, cfg)
            if reasons:
                stat["review"] += 1
                res.review.append({"file": row.file, "sheet": row.sheet, "row": row.rownum,
                                   "reason": " / ".join(reasons),
                                   **{c: _raw_text(row.cells[c]) for c in COLUMNS}})
                continue
            key = tuple(rec[k] for k in ("date", "store", "person", "code", "qty", "price", "amount"))
            if key in seen and not cfg.keep_duplicates:
                stat["removed"] += 1
                stat["rows"] -= 1
                res.removed.append({"file": row.file, "sheet": row.sheet, "row": row.rownum,
                                    "reason": "重複", "detail": f"{seen[key]} と同じ内容"})
                continue
            seen.setdefault(key, where)
            rec.update(file=row.file, sheet=row.sheet, row=row.rownum)
            res.clean.append(rec)
            stat["clean"] += 1
        res.files.append(stat)
    res.clean.sort(key=lambda r: (r["date"], r["store"], r["file"], r["row"]))
    return res
