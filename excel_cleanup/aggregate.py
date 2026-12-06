"""Summaries used by both the xlsx and the PDF report."""
from __future__ import annotations

from collections import defaultdict


def month_label(d) -> str:
    return f"{d.year}-{d.month:02d}"


def summarize(clean: list) -> dict:
    stores = sorted({r["store"] for r in clean})
    months = sorted({month_label(r["date"]) for r in clean})
    matrix = {m: {s: 0 for s in stores} for m in months}
    by_store = {s: {"count": 0, "qty": 0, "amount": 0} for s in stores}
    by_month = {m: {"count": 0, "qty": 0, "amount": 0} for m in months}
    for r in clean:
        m = month_label(r["date"])
        matrix[m][r["store"]] += r["amount"]
        for d, k in ((by_store, r["store"]), (by_month, m)):
            d[k]["count"] += 1
            d[k]["qty"] += r["qty"]
            d[k]["amount"] += r["amount"]
    by_product = {}
    for r in clean:
        d = by_product.setdefault(r["code"], {"name": r["name"], "qty": 0, "amount": 0})
        d["qty"] += r["qty"]
        d["amount"] += r["amount"]
    by_person = {}
    for r in clean:
        d = by_person.setdefault((r["store"], r["person"]), {"count": 0, "amount": 0})
        d["count"] += 1
        d["amount"] += r["amount"]
    return {
        "by_person": by_person,
        "by_product": by_product,
        "stores": stores,
        "months": months,
        "matrix": matrix,
        "by_store": by_store,
        "by_month": by_month,
        "total_amount": sum(r["amount"] for r in clean),
        "total_qty": sum(r["qty"] for r in clean),
        "period": (min(r["date"] for r in clean), max(r["date"] for r in clean)) if clean else None,
    }
