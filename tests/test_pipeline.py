"""End to end on the fictional sample input."""
import datetime as dt
from pathlib import Path

import pytest

from conftest import SAMPLE
from excel_cleanup.pipeline import Config, load_aliases, load_products, run


def cfg(**kw):
    base = dict(default_year=2026, products=load_products(SAMPLE / "products.csv"),
                store_aliases=load_aliases(SAMPLE / "aliases.json"))
    base.update(kw)
    return Config(**base)


@pytest.fixture(scope="module")
def result():
    return run(SAMPLE / "input", cfg())


def test_counts(result):
    assert (len(result.clean), len(result.review), len(result.removed)) == (135, 6, 11)
    assert len(result.files) == 6


def test_every_input_row_is_accounted_for(result):
    for f in result.files:
        assert f["rows"] == f["clean"] + f["review"], f


def test_stores_are_unified(result):
    assert {r["store"] for r in result.clean} == {"渋谷店", "梅田店", "栄店", "天神店", "大通店", "港町店"}


def test_persons_have_no_spaces(result):
    assert all(" " not in r["person"] and "　" not in r["person"] for r in result.clean)


def test_codes_are_5_digit_text(result):
    assert all(len(r["code"]) == 5 and r["code"].isdigit() for r in result.clean)
    assert any(r["code"].startswith("00") for r in result.clean)


def test_names_come_from_master(result):
    assert all("ｺ" not in r["name"] for r in result.clean)  # half-width kana gone
    assert {r["name"] for r in result.clean if r["code"] == "00101"} == {"ブレンドコーヒー豆 200g"}


def test_amount_is_qty_times_price(result):
    assert all(r["amount"] == r["qty"] * r["price"] for r in result.clean)


def test_dates_all_parsed_and_in_range(result):
    assert min(r["date"] for r in result.clean) >= dt.date(2026, 11, 1)
    assert max(r["date"] for r in result.clean) <= dt.date(2026, 12, 31)


def test_return_row_is_kept_as_negative(result):
    neg = [r for r in result.clean if r["qty"] < 0]
    assert len(neg) == 1 and neg[0]["amount"] == -980 and neg[0]["store"] == "天神店"


def test_review_reasons(result):
    reasons = {(r["file"], r["row"]): r["reason"] for r in result.review}
    assert "担当者: 空欄" in reasons[("minato_dec.csv", 8)]
    assert "商品マスターに無い" in reasons[("tenjin_2026-11-12.csv", 10)]
    assert "存在しない日付" in reasons[("tenjin_2026-11-12.csv", 13)]
    assert "金額: 空欄" in reasons[("tenjin_2026-11-12.csv", 16)]
    assert "合わない" in reasons[("tenjin_2026-11-12.csv", 19)]
    assert "合わない" in reasons[("odori_sales.xlsx", 10)]


def test_review_keeps_original_values_untouched(result):
    row = next(r for r in result.review if r["file"] == "tenjin_2026-11-12.csv" and r["row"] == 13)
    assert row["date"] == "2026/11/31"


def test_removed_kinds(result):
    kinds = [r["reason"] for r in result.removed]
    assert {k: kinds.count(k) for k in set(kinds)} == {"空行": 4, "合計行": 3, "重複": 4}


def test_duplicate_log_points_to_the_first_occurrence(result):
    dup = next(r for r in result.removed if r["reason"] == "重複" and r["file"] == "shibuya_2026-11.csv")
    assert "shibuya_2026-11.csv:" in dup["detail"]


def test_rows_without_year_go_to_review_without_default_year():
    r = run(SAMPLE / "input", cfg(default_year=None))
    assert len(r.review) > 6
    assert any("年が書かれていない" in x["reason"] for x in r.review)


def test_keep_duplicates_option():
    r = run(SAMPLE / "input", cfg(keep_duplicates=True))
    assert len(r.clean) == 135 + 4


def test_without_master_names_are_normalised_instead():
    r = run(SAMPLE / "input", cfg(products={}))
    assert not any("ｺｰﾋｰ" in x["name"] for x in r.clean)
    assert not any("商品マスター" in x["reason"] for x in r.review)


def test_store_alias_is_optional():
    r = run(SAMPLE / "input", cfg(store_aliases={}))
    assert "梅田本店" in {x["store"] for x in r.clean}
