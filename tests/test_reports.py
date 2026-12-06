import csv
import datetime as dt

import pytest
from openpyxl import load_workbook

from conftest import SAMPLE
from excel_cleanup.cli import main
from excel_cleanup.pipeline import Config, load_aliases, load_products, run


@pytest.fixture(scope="module")
def out(tmp_path_factory):
    d = tmp_path_factory.mktemp("out")
    code = main(["-i", str(SAMPLE / "input"), "-o", str(d), "--products", str(SAMPLE / "products.csv"),
                 "--aliases", str(SAMPLE / "aliases.json"), "--default-year", "2026",
                 "--note", "All data is fictional"])
    assert code == 0
    return d


@pytest.fixture(scope="module")
def result():
    return run(SAMPLE / "input", Config(2026, 5, load_products(SAMPLE / "products.csv"),
                                        load_aliases(SAMPLE / "aliases.json")))


def test_outputs_exist(out):
    for name in ("sales_clean.xlsx", "sales_report.pdf", "sales_clean.csv"):
        assert (out / name).stat().st_size > 1000


def test_workbook_sheets(out):
    wb = load_workbook(out / "sales_clean.xlsx")
    assert wb.sheetnames == ["概要", "整形済みデータ", "月別集計", "店舗別集計", "要確認", "除外ログ"]


def test_data_sheet_formats(out, result):
    ws = load_workbook(out / "sales_clean.xlsx")["整形済みデータ"]
    assert ws.max_row == len(result.clean) + 2          # header + rows + total
    assert ws.freeze_panes == "A2" and ws.auto_filter.ref
    first = [c.value for c in ws[2]]
    assert isinstance(first[0], dt.datetime) and ws["A2"].number_format == "yyyy/mm/dd"
    assert isinstance(first[3], str) and len(first[3]) == 5   # code kept as text
    assert ws["D2"].number_format == "@"
    assert ws["H2"].number_format.startswith("#,##0")
    assert ws.column_dimensions["E"].width >= 20          # long product names fit
    assert ws.cell(row=ws.max_row, column=8).value.startswith("=SUBTOTAL(109,")


def test_summary_sheets_add_up(out, result):
    wb = load_workbook(out / "sales_clean.xlsx")
    total = sum(r["amount"] for r in result.clean)
    ws = wb["月別集計"]
    stores = [c.value for c in ws[1]][1:-1]
    grid = [[ws.cell(row=i, column=j).value for j in range(2, len(stores) + 2)] for i in range(2, ws.max_row)
            if ws.cell(row=i, column=1).value and ws.cell(row=i, column=1).value[:2] == "20"]
    assert sum(sum(r) for r in grid) == total
    assert ws.cell(row=len(grid) + 2, column=len(stores) + 2).value.startswith("=SUM(")
    ws = wb["店舗別集計"]
    assert sum(ws.cell(row=i, column=4).value for i in range(2, 2 + len(stores))) == total


def test_review_sheet_lists_reason_and_original_values(out, result):
    ws = load_workbook(out / "sales_clean.xlsx")["要確認"]
    assert ws.max_row == len(result.review) + 1
    rows = {(ws.cell(row=i, column=1).value, ws.cell(row=i, column=3).value): i for i in range(2, ws.max_row + 1)}
    i = rows[("tenjin_2026-11-12.csv", 13)]
    assert ws.cell(row=i, column=5).value == "2026/11/31"
    assert "存在しない日付" in ws.cell(row=i, column=4).value


def test_csv_is_utf8_with_bom_and_readable(out, result):
    raw = (out / "sales_clean.csv").read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")
    rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
    assert rows[0][0] == "日付" and len(rows) == len(result.clean) + 1
    assert rows[1][3].isdigit() and len(rows[1][3]) == 5


def test_pdf_is_one_page_with_japanese_text(out):
    fitz = pytest.importorskip("fitz")
    doc = fitz.open(out / "sales_report.pdf")
    assert doc.page_count == 1
    text = doc[0].get_text()
    for word in ("売上集計レポート", "月別・店舗別の売上", "渋谷店", "All data is fictional", "要確認 6 行"):
        assert word in text
    assert any("IPAex" in f[3] for f in doc.get_page_fonts(0))   # font is embedded


def test_cli_errors(tmp_path):
    assert main(["-i", str(tmp_path / "nope"), "-o", str(tmp_path)]) == 2


def test_no_readable_input_warns_and_fails(tmp_path, capsys):
    empty = tmp_path / "in"
    empty.mkdir()
    out = tmp_path / "out"
    assert main(["-i", str(empty), "-o", str(out)]) == 1
    assert "no readable rows" in capsys.readouterr().err
    assert not (out / "sales_report.pdf").exists()


def test_files_without_usable_rows_also_fail(tmp_path):
    (tmp_path / "a.csv").write_text("a,b,c\n1,2,3\n", encoding="utf-8")
    assert main(["-i", str(tmp_path), "-o", str(tmp_path / "out")]) == 1
