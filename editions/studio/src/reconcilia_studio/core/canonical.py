"""Canonical serialization, strict parsing, Turkish normalization, and K21 checks for Reconcilia Studio."""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import math
import re
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable

EXCEL_ERRORS = frozenset({
    "#N/A",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#NULL!",
    "#GETTING_DATA",
})
_EXCEL_EPOCH = dt.date(1899, 12, 30)
_LEADING_STRIP_CHARS = " \t\r\n\v\f\u00a0\u200b\ufeff"
_DANGEROUS_FORMULA_RE = re.compile(
    r"(?i)(?:=\s*(?:cmd|exec|powershell|wscript|cscript|mshta|regsvr32|rundll32)\s*\||"
    r"\b(?:WEBSERVICE|FILTERXML|HYPERLINK|RTD)\s*\(|"
    r"\[[^\]]+\.(?:xlsx?|xlsm|xlsb|csv)\])"
)

_TR_UPPER_MAP = str.maketrans({
    "i": "I",
    "ı": "I",
    "İ": "I",
    "ş": "S",
    "Ş": "S",
    "ğ": "G",
    "Ğ": "G",
    "ü": "U",
    "Ü": "U",
    "ö": "O",
    "Ö": "O",
    "ç": "C",
    "Ç": "C",
})


def bh(text: Any) -> str:
    """Turkish-aware uppercase folding matching M02_Yardimci.BH and Reference Oracle."""
    if text is None:
        return ""
    s = str(text).replace("\u0307", "")
    return s.translate(_TR_UPPER_MAP).upper()


def normalize(text: Any) -> str:
    """Fold case and strip non-alphanumeric separators for header matching."""
    return re.sub(r"[^A-Z0-9]+", "", bh(text))


def is_excel_error(val: Any) -> bool:
    return isinstance(val, str) and val.strip().upper() in EXCEL_ERRORS


_MAX_EXACT_DECIMAL_EXP = 1000


def _decimal_to_canonical_str(d: Decimal) -> str:
    if not d.is_finite():
        raise ValueError(f"Non-finite Decimal cannot be canonicalized: {d!r}")
    if d == 0:
        return "0"
    tup = d.as_tuple()
    exp = tup.exponent
    if not isinstance(exp, int) or abs(d.adjusted()) > _MAX_EXACT_DECIMAL_EXP or abs(exp) > _MAX_EXACT_DECIMAL_EXP:
        raise ValueError(f"Decimal outside exact canonical exponent bounds: {d!r}")
    s = format(d, "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return "0" if s in ("", "-0") else s


def parse_decimal_strict(val: Any) -> tuple[bool, Decimal | None]:
    """Strict financial decimal parser: rejects bool, date, Excel errors, sci-notation, and ambiguous 3dp."""
    if val is None or isinstance(val, (bool, dt.date, dt.datetime)):
        return False, None
    if isinstance(val, Decimal):
        if not val.is_finite():
            return False, None
        return True, (Decimal("0") if val == 0 else val)
    if isinstance(val, int):
        return True, Decimal(val)
    if isinstance(val, float):
        if not math.isfinite(val):
            return False, None
        d = Decimal(str(val))
        return True, (Decimal("0") if d == 0 else d)
    if not isinstance(val, str):
        return False, None

    s = val.strip()
    if not s or is_excel_error(s):
        return False, None
    if re.search(r"[eE()$€£₺%\s]", s):
        return False, None

    sign = ""
    if s[0] in "+-":
        if s[0] == "-":
            sign = "-"
        s = s[1:]
    if not s or not re.fullmatch(r"[0-9.,]+", s):
        return False, None

    dots = s.count(".")
    commas = s.count(",")
    if dots == 0 and commas == 0:
        normalized = s
    elif dots > 0 and commas > 0:
        last_dot = s.rfind(".")
        last_comma = s.rfind(",")
        dec_sep = "." if last_dot > last_comma else ","
        grp_sep = "," if dec_sep == "." else "."
        parts = s.split(dec_sep)
        if len(parts) != 2 or not parts[0] or not parts[1] or grp_sep in parts[1]:
            return False, None
        grp_parts = parts[0].split(grp_sep)
        if len(grp_parts[0]) < 1 or len(grp_parts[0]) > 3 or any(len(g) != 3 for g in grp_parts[1:]):
            return False, None
        normalized = "".join(grp_parts) + "." + parts[1]
    else:
        sep = "." if dots > 0 else ","
        cnt = dots if dots > 0 else commas
        parts = s.split(sep)
        if cnt > 1:
            if len(parts[0]) < 1 or len(parts[0]) > 3 or any(len(g) != 3 for g in parts[1:]):
                return False, None
            normalized = "".join(parts)
        else:
            int_part, frac_part = parts[0], parts[1]
            if not int_part or not frac_part:
                return False, None
            if len(frac_part) == 3 and 1 <= len(int_part) <= 3 and int_part != "0":
                return False, None
            normalized = f"{int_part}.{frac_part}"

    try:
        d = Decimal(sign + normalized)
    except InvalidOperation:
        return False, None
    if not d.is_finite():
        return False, None
    return True, (Decimal("0") if d == 0 else d)


def parse_date_strict(val: Any) -> tuple[bool, dt.date | None]:
    """Strict calendar date parser supporting ISO, TR dd.mm.yyyy, and Excel serials (rejecting serial 60)."""
    if val is None or isinstance(val, bool):
        return False, None
    if isinstance(val, dt.datetime):
        return True, val.date()
    if isinstance(val, dt.date):
        return True, val
    if isinstance(val, (int, float)):
        if isinstance(val, float) and not math.isfinite(val):
            return False, None
        serial = int(math.floor(val))
        if serial < 1 or serial > 2958465 or serial == 60:
            return False, None
        return True, _EXCEL_EPOCH + dt.timedelta(days=serial)
    if not isinstance(val, str):
        return False, None

    s = val.strip()
    if not s or is_excel_error(s):
        return False, None

    m_iso = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s]\d{2}:\d{2}(?::\d{2})?)?", s)
    if m_iso:
        y, mo, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        try:
            return True, dt.date(y, mo, d)
        except ValueError:
            return False, None

    m_tr = re.fullmatch(r"(\d{1,2})[./](\d{1,2})[./](\d{4})", s)
    if m_tr:
        d, mo, y = int(m_tr.group(1)), int(m_tr.group(2)), int(m_tr.group(3))
        if y < 1900 or y > 9999:
            return False, None
        try:
            return True, dt.date(y, mo, d)
        except ValueError:
            return False, None

    return False, None


def is_formula_injection(val: Any) -> bool:
    """Returns True if string starts with =, +, -, @ after stripping leading whitespace/tabs/CR/LF/NBSP."""
    if not isinstance(val, str):
        return False
    stripped = val.lstrip(_LEADING_STRIP_CHARS)
    return bool(stripped) and stripped[0] in "=+-@"


def escape_excel_text(val: Any) -> str:
    """Neutralize formula triggers by prepending apostrophe if injection trigger detected."""
    if val is None:
        return ""
    s = str(val)
    if is_formula_injection(s):
        return "'" + s
    return s


def is_dangerous_formula(formula: Any) -> bool:
    """Detects DDE payloads, external workbook links, and risky web/hyperlink functions."""
    if not isinstance(formula, str):
        return False
    s = formula.lstrip(_LEADING_STRIP_CHARS)
    if not s.startswith("="):
        return False
    return bool(_DANGEROUS_FORMULA_RE.search(s))


def encode_cell_r2(kind: str, value: Any) -> str:
    """R2-CELL-v1 canonical cell encoding matching contracts/vectors/canonical_hash_vectors.json."""
    if kind == "EMPTY":
        return "E:"
    if kind == "BOOLEAN":
        return "B:1" if bool(value) else "B:0"
    if kind == "ERROR":
        return f"X:{str(value).strip().upper()}"
    if kind == "DATE":
        if isinstance(value, dt.datetime):
            if value.hour == 0 and value.minute == 0 and value.second == 0:
                return f"D:{value.date().isoformat()}"
            return f"D:{value.replace(microsecond=0).isoformat()}"
        if isinstance(value, dt.date):
            return f"D:{value.isoformat()}"
        return f"D:{str(value).strip()}"
    if kind == "NUMBER":
        ok, d = parse_decimal_strict(value)
        if not ok or d is None:
            raise ValueError(f"Invalid NUMBER for R2-CELL-v1: {value!r}")
        return f"N:{_decimal_to_canonical_str(d)}"
    if kind == "TEXT":
        raw = str(value)
        return f"T:{len(raw.encode('utf-8'))}:{raw}"
    if kind == "FORMULA":
        raw = str(value)
        return f"F:{len(raw.encode('utf-8'))}:{raw}"
    raise ValueError(f"Unsupported R2-CELL-v1 kind: {kind!r}")


def encode_auto_cell_r2(val: Any, is_formula: bool = False) -> str:
    # Exact-type fast paths for the dominant reader output types. They produce byte-identical
    # output to the general dispatch below (verified against canonical vectors and randomized tests).
    tp = type(val)
    if not is_formula:
        if tp is str:
            if val.strip().upper() in EXCEL_ERRORS:
                return f"X:{val.strip().upper()}"
            return f"T:{len(val.encode('utf-8'))}:{val}"
        if val is None:
            return "E:"
        if tp is float:
            if not math.isfinite(val):
                raise ValueError(f"Invalid NUMBER for R2-CELL-v1: {val!r}")
            return f"N:{_decimal_to_canonical_str(Decimal(str(val)))}"
        if tp is int:
            return f"N:{_decimal_to_canonical_str(Decimal(val))}"
    return _encode_auto_cell_r2_general(val, is_formula)


def _encode_auto_cell_r2_general(val: Any, is_formula: bool = False) -> str:
    if is_formula and isinstance(val, str):
        return encode_cell_r2("FORMULA", val)
    if val is None:
        return encode_cell_r2("EMPTY", None)
    if isinstance(val, bool):
        return encode_cell_r2("BOOLEAN", val)
    if isinstance(val, (dt.date, dt.datetime)):
        return encode_cell_r2("DATE", val)
    if is_excel_error(val):
        return encode_cell_r2("ERROR", val)
    if isinstance(val, (int, float, Decimal)):
        return encode_cell_r2("NUMBER", val)
    return encode_cell_r2("TEXT", str(val))


def sha256_utf8(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def sha256_file(path: str | Any) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        while True:
            chunk = fh.read(1024 * 1024)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def cjson_r2(obj: Any) -> str:
    return json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def sha256_cjson(obj: Any) -> str:
    return sha256_utf8(cjson_r2(obj))


def hash_records_r2(rows: Iterable[Iterable[Any]]) -> str:
    """Hash an ordered table of rows using R2-CELL-v1 cell encoding."""
    h = hashlib.sha256()
    for r_idx, row in enumerate(rows):
        if r_idx > 0:
            h.update(b"\n")
        encoded_cells = [encode_auto_cell_r2(c) for c in row]
        h.update("|".join(encoded_cells).encode("utf-8"))
    return h.hexdigest()
