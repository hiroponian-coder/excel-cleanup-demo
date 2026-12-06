import datetime as dt

from openpyxl import Workbook

from excel_cleanup.reader import decode_bytes, read_file

CSV = "日付,店舗,担当者,商品コード,数量,単価,金額\n2026/12/1,渋谷店,青木一郎,00101,2,1080,2160\n"


def test_encoding_detection():
    assert decode_bytes(CSV.encode("utf-8"))[1] == "UTF-8"
    assert decode_bytes(b"\xef\xbb\xbf" + CSV.encode("utf-8"))[1] == "UTF-8 (BOM)"
    text, enc = decode_bytes(CSV.encode("cp932"))
    assert enc == "Shift_JIS (cp932)" and text == CSV
    assert decode_bytes(CSV.encode("utf-16"))[0] == CSV


def test_csv_all_encodings_give_same_rows(tmp_path):
    seen = []
    for name, data in {"a.csv": CSV.encode("utf-8"), "b.csv": CSV.encode("cp932"),
                       "c.csv": b"\xef\xbb\xbf" + CSV.encode("utf-8")}.items():
        (tmp_path / name).write_bytes(data)
        rows = read_file(tmp_path / name).rows
        seen.append([r.cells["store"] for r in rows])
    assert seen == [["渋谷店"]] * 3


def test_csv_keeps_leading_zeros_as_text(tmp_path):
    (tmp_path / "a.csv").write_text(CSV, encoding="utf-8")
    assert read_file(tmp_path / "a.csv").rows[0].cells["code"] == "00101"


def test_tab_separated(tmp_path):
    (tmp_path / "a.csv").write_text(CSV.replace(",", "\t"), encoding="utf-8")
    assert read_file(tmp_path / "a.csv").rows[0].cells["amount"] == "2160"


def test_header_with_title_rows_and_other_names(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "栄店 売上表"
    ws["A2"] = "店舗名：栄店"
    ws.append([])
    ws.append(["日にち", "担当者", "品番", "数", "単価", "金額"])
    ws.append([dt.datetime(2026, 12, 1), "工藤", 101, 1, 1080, 1080])
    wb.save(tmp_path / "a.xlsx")
    rr = read_file(tmp_path / "a.xlsx")
    assert rr.rows[0].store_hint == "栄店"
    assert rr.rows[0].cells["code"] == 101 and rr.rows[0].cells["store"] is None


def test_file_without_header_is_reported(tmp_path):
    (tmp_path / "a.csv").write_text("a,b,c\n1,2,3\n", encoding="utf-8")
    rr = read_file(tmp_path / "a.csv")
    assert rr.rows == [] and rr.problems


def test_unsupported_extension(tmp_path):
    (tmp_path / "old.xls").write_bytes(b"x")
    assert read_file(tmp_path / "old.xls").problems
