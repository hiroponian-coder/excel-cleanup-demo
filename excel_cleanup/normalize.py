"""Normalisation of single values: text, numbers, dates, product codes.

Every function either returns a clean value or a reason (in Japanese) why the
value could not be read.  Nothing here guesses: if a value is ambiguous it is
reported, never filled in.
"""
from __future__ import annotations

import datetime as dt
import re
import unicodedata

_INVISIBLE = dict.fromkeys(map(ord, "﻿​‌‍⁠"), None)

# Era start years: year_in_era + OFFSET = Gregorian year
_ERA_OFFSET = {"令和": 2018, "R": 2018, "平成": 1988, "H": 1988, "昭和": 1925, "S": 1925}


def is_empty(value) -> bool:
    """None, '' and whitespace-only strings (incl. full-width spaces) are empty."""
    return value is None or norm_text(value) == ""


def norm_text(value) -> str:
    """NFKC (full-width -> half-width alnum, half-width kana -> full-width),
    remove invisible characters, collapse whitespace."""
    if value is None:
        return ""
    s = str(value).translate(_INVISIBLE)
    s = unicodedata.normalize("NFKC", s)
    return re.sub(r"\s+", " ", s).strip()


def norm_label(value) -> str:
    """Like norm_text but for names: spaces between Japanese characters are
    removed, so '山田 太郎' / '山田　太郎' / '山田太郎' become the same string."""
    s = norm_text(value)
    return re.sub(r"(?<=[^\x00-\x7f]) (?=[^\x00-\x7f])", "", s)


def header_key(value) -> str:
    """Key used to match column headers: no spaces, lower case."""
    return norm_text(value).replace(" ", "").lower()


# ---------------------------------------------------------------- numbers
def parse_number(value):
    """Return (number, reason).  Handles ¥ / ￥ / 円 / 個 / commas / full-width
    digits, and negatives written as -1, △1, ▲1 or (1)."""
    if value is None:
        return None, "空欄"
    if isinstance(value, bool):
        return None, "数値として読めない"
    if isinstance(value, (int, float)):
        n = value
        return (int(n) if float(n).is_integer() else n), ""
    s = norm_text(value)
    if s == "":
        return None, "空欄"
    neg = False
    if s[0] in "△▲" or s.startswith("-") or s.startswith("−"):
        neg, s = True, s[1:]
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    s = re.sub(r"[¥\円個点枚本袋台pcs,\s]", "", s, flags=re.IGNORECASE)
    if not re.fullmatch(r"\d+(\.\d+)?", s):
        return None, f"数値として読めない（{norm_text(value)}）"
    n = float(s)
    n = int(n) if n.is_integer() else n
    return (-n if neg else n), ""


# ------------------------------------------------------------------ codes
def parse_code(value, width: int = 5):
    """Product code -> (code, reason).  Digit-only codes that lost their
    leading zeros (Excel does that) are padded back to `width` digits."""
    if value is None:
        return "", "商品コードが空"
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = norm_text(value).upper().replace(" ", "").lstrip("'")
    if s == "":
        return "", "商品コードが空"
    m = re.fullmatch(r"(\d+)(\.0+)?", s)
    if m:
        digits = m.group(1)
        if len(digits) > width:
            return "", f"商品コードが{width}桁を超えている（{digits}）"
        return digits.zfill(width), ""
    return s, ""


# ------------------------------------------------------------------ dates
_TIME_TAIL = re.compile(r"[ T]+\d{1,2}:\d{2}(:\d{2})?(\.\d+)?$")


def _make_date(y: int, m: int, d: int, raw: str):
    try:
        return dt.date(y, m, d), ""
    except ValueError:
        return None, f"存在しない日付（{raw}）"


def parse_date(value, default_year: int | None = None):
    """Return (datetime.date | None, reason).

    Supported: real Excel dates / Excel serial numbers (numeric cells),
    2026/12/1  2026-12-01  2026.12.1  2026年12月1日  20261201 (also full-width),
    R8.12.1  令和8年12月1日  H30.4.1  平成30年4月1日  令和元年5月1日,
    12月1日 / 12/1 (only when default_year is given).
    """
    if value is None:
        return None, "空欄"
    if isinstance(value, dt.datetime):
        return value.date(), ""
    if isinstance(value, dt.date):
        return value, ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        # numeric cell that is not formatted as a date: Excel serial number
        if 20000 <= value <= 80000:
            from openpyxl.utils.datetime import from_excel

            return from_excel(value).date(), ""
        return None, f"日付の書式を判別できない（{value}）"

    raw = norm_text(value)
    if raw == "":
        return None, "空欄"
    s = _TIME_TAIL.sub("", raw)
    s = re.sub(r"[年月./\-]", "/", s).replace("日", "").strip("/ ")

    m = re.fullmatch(r"(令和|平成|昭和|[RHSrhs])\s*(元|\d{1,2})/(\d{1,2})/(\d{1,2})", s)
    if m:
        era = m.group(1)
        era = era if era in _ERA_OFFSET else era.upper()
        n = 1 if m.group(2) == "元" else int(m.group(2))
        return _make_date(_ERA_OFFSET[era] + n, int(m.group(3)), int(m.group(4)), raw)
    m = re.fullmatch(r"(\d{4})/(\d{1,2})/(\d{1,2})", s)
    if m:
        return _make_date(int(m.group(1)), int(m.group(2)), int(m.group(3)), raw)
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        return _make_date(int(m.group(1)), int(m.group(2)), int(m.group(3)), raw)
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})", s)
    if m:
        if default_year is None:
            return None, f"年が書かれていない（{raw}）。--default-year で年を指定すると読める"
        return _make_date(default_year, int(m.group(1)), int(m.group(2)), raw)
    return None, f"日付の書式を判別できない（{raw}）"
