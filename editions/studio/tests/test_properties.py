"""Property-based tests using Hypothesis verifying canonical, parsing, and filter invariants."""
from __future__ import annotations

from decimal import Decimal

from hypothesis import given, strategies as st

from reconcilia_studio.core.canonical import bh, encode_cell_r2, is_formula_injection, parse_date_strict, parse_decimal_strict
from reconcilia_studio.core.filters import evaluate_filter_expression, parse_filter_expression


@given(st.decimals(min_value=Decimal("-1000000000"), max_value=Decimal("1000000000"), places=2, allow_nan=False, allow_infinity=False))
def test_decimal_parse_roundtrip(val: Decimal) -> None:
    ok, parsed = parse_decimal_strict(str(val))
    assert ok and parsed == (Decimal("0") if val == 0 else val)
    enc = encode_cell_r2("NUMBER", parsed)
    assert enc.startswith("N:")


@given(st.dates(min_value=__import__("datetime").date(1990, 1, 1), max_value=__import__("datetime").date(2035, 12, 31)))
def test_tr_date_parse_roundtrip(d: __import__("datetime").date) -> None:
    tr_str = f"{d.day:02d}.{d.month:02d}.{d.year:04d}"
    ok, parsed = parse_date_strict(tr_str)
    assert ok and parsed == d


@given(st.text(alphabet="abcçdefgğhıijklmnoöprsştuüvyzABCÇDEFGĞHIİJKLMNOÖPRSŞTUÜVYZ ", min_size=0, max_size=40))
def test_turkish_folding_idempotent(txt: str) -> None:
    once = bh(txt)
    assert bh(once) == once


@given(st.sampled_from(["=", "+", "-", "@"]), st.text(alphabet=" \t\u00a0", min_size=0, max_size=4), st.text(min_size=1, max_size=20))
def test_formula_injection_always_flagged(trigger: str, pad: str, tail: str) -> None:
    assert is_formula_injection(f"{pad}{trigger}{tail}")


@given(st.integers(min_value=1, max_value=9999))
def test_between_filter_bounds(x: int) -> None:
    clauses = parse_filter_expression("100..500")
    assert evaluate_filter_expression(x, clauses) == (100 <= x <= 500)
