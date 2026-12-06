"""Read CSV / xlsx files into raw rows, without changing any value.

* CSV encoding is detected (UTF-8 with/without BOM, UTF-16 with BOM, else
  Shift_JIS / cp932) and the delimiter (comma, tab, semicolon).
* The header row is found by looking for known column names, so title lines
  above the table are skipped.  Column order and header spelling may differ.
* Cells are returned as they are (strings for CSV, typed values for xlsx).
"""
from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from pathlib import Path

from .normalize import header_key, is_empty, norm_text

# canonical column -> accepted header spellings (compared with header_key)
HEADER_ALIASES = {
    "date": ["日付", "売上日", "日にち", "年月日", "日", "date"],
    "store": ["店舗", "店舗名", "店名", "store"],
    "person": ["担当", "担当者", "担当者名", "営業担当", "staff"],
    "code": ["商品コード", "コード", "品番", "商品番号", "code"],
    "name": ["商品名", "品名", "商品", "name"],
    "qty": ["数量", "個数", "数", "qty"],
    "price": ["単価", "価格", "price"],
    "amount": ["金額", "売上金額", "売上", "amount"],
}
_LOOKUP = {header_key(a): k for k, v in HEADER_ALIASES.items() for a in v}
COLUMNS = list(HEADER_ALIASES)


@dataclass
class RawRow:
    file: str
    sheet: str  # "" for CSV
    rownum: int  # 1-based row number in the source
    cells: dict  # canonical column -> raw value
    store_hint: str = ""  # store written above the table (title block)


@dataclass
class ReadResult:
    file: str
    kind: str  # "csv" / "xlsx"
    encoding: str = ""
    rows: list = field(default_factory=list)
    problems: list = field(default_factory=list)  # (sheet, message)


def decode_bytes(data: bytes):
    """Return (text, encoding label)."""
    if data.startswith(b"\xef\xbb\xbf"):
        return data[3:].decode("utf-8"), "UTF-8 (BOM)"
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16"), "UTF-16"
    try:
        return data.decode("utf-8"), "UTF-8"
    except UnicodeDecodeError:
        pass
    try:
        return data.decode("cp932"), "Shift_JIS (cp932)"
    except UnicodeDecodeError:
        return data.decode("cp932", errors="replace"), "unknown (cp932, some bytes replaced)"


def _delimiter(text: str) -> str:
    head = "\n".join(text.splitlines()[:8])
    return max([",", "\t", ";"], key=head.count)


_STORE_RE = re.compile(r"^(?:店舗名|店舗|店名)\s*[:：]\s*(.+)$")


def _find_header(grid):
    """grid: list of lists of raw cells.  Return (index, {col_index: canonical},
    store_hint) or None."""
    for i, row in enumerate(grid[:20]):
        mapping = {}
        for j, cell in enumerate(row):
            key = _LOOKUP.get(header_key(cell)) if not is_empty(cell) else None
            if key and key not in mapping.values():
                mapping[j] = key
        found = set(mapping.values())
        if len(found) >= 4 and "date" in found and "amount" in found:
            return i, mapping, _store_hint(grid[:i])
    return None


def _store_hint(rows_above):
    for row in rows_above:
        texts = [norm_text(c) for c in row if not is_empty(c)]
        if not texts:
            continue
        m = _STORE_RE.match(texts[0])
        if m:
            return m.group(1).strip()
        if texts[0] in ("店舗", "店舗名", "店名") and len(texts) > 1:
            return texts[1]
    return ""


def _grid_to_rows(grid, file, sheet, result):
    found = _find_header(grid)
    if not found:
        result.problems.append((sheet, "見出し行（日付・金額など）が見つからない"))
        return
    hi, mapping, hint = found
    for i in range(hi + 1, len(grid)):
        row = grid[i]
        cells = {c: (row[j] if j < len(row) else None) for j, c in mapping.items()}
        for c in COLUMNS:
            cells.setdefault(c, None)
        result.rows.append(RawRow(file, sheet, i + 1, cells, hint))


def read_csv(path: Path) -> ReadResult:
    res = ReadResult(path.name, "csv")
    text, res.encoding = decode_bytes(path.read_bytes())
    grid = list(csv.reader(io.StringIO(text, newline=""), delimiter=_delimiter(text)))
    _grid_to_rows(grid, path.name, "", res)
    return res


def read_xlsx(path: Path) -> ReadResult:
    from openpyxl import load_workbook

    res = ReadResult(path.name, "xlsx")
    wb = load_workbook(path, data_only=True, read_only=False)
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        grid = [list(r) for r in ws.iter_rows(values_only=True)]
        if not any(any(not is_empty(c) for c in r) for r in grid):
            continue  # empty sheet
        _grid_to_rows(grid, path.name, ws.title, res)
    return res


def read_file(path: Path) -> ReadResult:
    ext = path.suffix.lower()
    if ext in (".csv", ".txt", ".tsv"):
        return read_csv(path)
    if ext in (".xlsx", ".xlsm"):
        return read_xlsx(path)
    res = ReadResult(path.name, ext.lstrip("."))
    res.problems.append(("", f"未対応の形式（{ext}）"))
    return res


def find_input_files(folder: Path):
    exts = {".csv", ".txt", ".tsv", ".xlsx", ".xlsm", ".xls"}
    return sorted(p for p in folder.iterdir() if p.suffix.lower() in exts and not p.name.startswith(("~$", ".")))
