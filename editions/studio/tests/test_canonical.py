"""Canonical vector, strict parser, and K21 security tests for Reconcilia Studio."""
from __future__ import annotations

import decimal
import json
from decimal import Decimal
from pathlib import Path

from reconcilia_studio.core.canonical import (
    bh,
    encode_cell_r2,
    escape_excel_text,
    is_dangerous_formula,
    is_formula_injection,
    normalize,
    parse_date_strict,
    parse_decimal_strict,
    sha256_cjson,
    sha256_utf8,
)

REPO_ROOT = Path(__file__).resolve().parents[3]


def test_canonical_hash_vectors() -> None:
    vec_path = REPO_ROOT / "contracts" / "vectors" / "canonical_hash_vectors.json"
    vectors = json.loads(vec_path.read_text(encoding="utf-8"))
    for v in vectors["cell_vectors"]:
        enc = encode_cell_r2(v["kind"], v["input"])
        assert enc == v["canonical_encoding"], v["id"]
        assert sha256_utf8(enc) == v["sha256"], v["id"]
    for v in vectors["cjson_vectors"]:
        assert sha256_cjson(v["input"]) == v["sha256"], v["id"]


def test_turkish_folding_and_strict_parsers() -> None:
    assert bh("istanbul şğüöç İı") == "ISTANBUL SGUOC II"
    assert normalize("Poliçe No.") == "POLICENO"

    assert parse_decimal_strict("1.234,56") == (True, Decimal("1234.56"))
    assert parse_decimal_strict("1,234.56") == (True, Decimal("1234.56"))
    assert parse_decimal_strict("0.125") == (True, Decimal("0.125"))
    # Ambiguous 3 decimal digits rejected
    assert parse_decimal_strict("1.234") == (False, None)
    assert parse_decimal_strict("1,234") == (False, None)
    # Excel errors / booleans / dates / sci notation rejected
    for bad in (True, False, "#DIV/0!", "1e5", "2026-09-01", "1.200 TL"):
        assert parse_decimal_strict(bad) == (False, None), bad

    assert parse_date_strict("01.09.2026")[0] is True
    assert parse_date_strict("2026-09-01")[0] is True
    # Serial 60 (1900 leap bug) rejected
    assert parse_date_strict(60) == (False, None)
    assert parse_date_strict("31.02.2026") == (False, None)


def test_k21_formula_security() -> None:
    assert is_formula_injection("=SUM(A1:A5)")
    assert is_formula_injection("\u00a0=CMD|calc")
    assert is_formula_injection("\t+1+1")
    assert escape_excel_text("\u00a0=CMD|calc") == "'\u00a0=CMD|calc"

    assert not is_dangerous_formula("=RC[-3]*2")
    assert is_dangerous_formula("='C:\\[Book.xlsx]Sheet1'!A1")
    assert is_dangerous_formula('=WEBSERVICE("https://example.com")')
    assert is_dangerous_formula("=cmd|'/c calc'!A0")


def test_f02_high_precision_decimal_no_context_collision() -> None:
    a = "12345678901234567890123456789"
    b = "12345678901234567890123456788"
    for prec in (28, 6):
        with decimal.localcontext() as ctx:
            ctx.prec = prec
            enc_a = encode_cell_r2("NUMBER", a)
            enc_b = encode_cell_r2("NUMBER", b)
            assert enc_a == f"N:{a}"
            assert enc_b == f"N:{b}"
            assert enc_a != enc_b
            assert sha256_utf8(enc_a) != sha256_utf8(enc_b)

    assert encode_cell_r2("NUMBER", "100.00") == "N:100"
    assert encode_cell_r2("NUMBER", Decimal("1E+2")) == "N:100"
    assert encode_cell_r2("NUMBER", "-0.00") == "N:0"
    assert encode_cell_r2("NUMBER", "448750.5000") == "N:448750.5"
    import pytest
    with pytest.raises(ValueError):
        encode_cell_r2("NUMBER", Decimal("1E+5000"))
