"""One test per kind of 'variation' in the input."""
import datetime as dt

import pytest

from excel_cleanup.normalize import (norm_label, norm_text, parse_code, parse_date,
                                     parse_number)

D = dt.date(2026, 12, 1)


# ------------------------------------------------------------------ dates
@pytest.mark.parametrize("text", [
    "2026/12/1", "2026/12/01", "2026-12-01", "2026.12.01", "2026年12月1日",
    "20261201", "２０２６／１２／０１", "２０２６年１２月１日", "2026/12/1 10:23",
    "R8.12.1", "r8.12.1", "令和8年12月1日", "令和８年１２月１日", "R08/12/01",
])
def test_date_formats(text):
    assert parse_date(text) == (D, "")


def test_date_other_eras():
    assert parse_date("H30.4.1")[0] == dt.date(2018, 4, 1)
    assert parse_date("平成30年4月1日")[0] == dt.date(2018, 4, 1)
    assert parse_date("令和元年5月1日")[0] == dt.date(2019, 5, 1)
    assert parse_date("S64.1.7")[0] == dt.date(1989, 1, 7)


def test_date_without_year_needs_default_year():
    d, why = parse_date("12月1日")
    assert d is None and "年が書かれていない" in why
    assert parse_date("12月1日", default_year=2026)[0] == D
    assert parse_date("12/1", default_year=2026)[0] == D


def test_date_excel_values():
    assert parse_date(dt.datetime(2026, 12, 1, 0, 0)) == (D, "")
    assert parse_date(dt.date(2026, 12, 1)) == (D, "")
    assert parse_date(46357)[0] == D  # Excel serial number


@pytest.mark.parametrize("text", ["2026/11/31", "2026/2/30", "令和8年13月1日"])
def test_date_impossible_goes_to_review(text):
    d, why = parse_date(text)
    assert d is None and "存在しない日付" in why


@pytest.mark.parametrize("text", ["", "   ", "先週", "26/12/1", "12-1-2026x"])
def test_date_unreadable(text):
    assert parse_date(text, 2026)[0] is None


# ---------------------------------------------------------------- numbers
@pytest.mark.parametrize("text,expected", [
    ("1080", 1080), ("1,080", 1080), ("￥1,080", 1080), ("¥1,080", 1080),
    ("1,080円", 1080), ("１，０８０", 1080), ("３個", 3), ("3 点", 3),
    ("△600", -600), ("▲600", -600), ("-600", -600), ("(600)", -600),
    (1080, 1080), (1080.0, 1080),
])
def test_numbers(text, expected):
    assert parse_number(text) == (expected, "")


@pytest.mark.parametrize("text", ["", " ", "abc", "1,0a0", None])
def test_number_unreadable(text):
    assert parse_number(text)[0] is None


# ------------------------------------------------------------------ codes
@pytest.mark.parametrize("value,expected", [
    ("00101", "00101"), ("101", "00101"), (101, "00101"), (101.0, "00101"),
    ("００１０１", "00101"), (" 101 ", "00101"), ("'00101", "00101"), ("a-12", "A-12"),
])
def test_codes_leading_zeros_restored(value, expected):
    assert parse_code(value) == (expected, "")


def test_code_too_long_or_empty():
    assert parse_code("1234567")[0] == ""
    assert parse_code("")[1] and parse_code(None)[1]


# ------------------------------------------------------------------- text
def test_text_width_and_kana():
    assert norm_text("ＡＢＣ１２３") == "ABC123"          # full-width alnum
    assert norm_text("ｺｰﾋｰ豆") == "コーヒー豆"            # half-width kana
    assert norm_text("a　 b") == "a b"                  # full-width space
    assert norm_text("﻿abc​") == "abc"            # BOM / zero-width


def test_labels_ignore_spaces_between_japanese_chars():
    assert norm_label("山田 太郎") == norm_label("山田　太郎") == norm_label("山田太郎") == "山田太郎"
    assert norm_label("John  Smith") == "John Smith"
