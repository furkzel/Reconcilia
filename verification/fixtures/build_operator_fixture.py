"""Create disposable monthly workbook inputs for the Stage 2 operator exercise."""
from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

import xlsxwriter


HEADERS = ("POLNO", "HASAR", "IHBAR", "TUTAR", "SIRKET", "BRANS", "CCY")
MONTHS = (
    (1, (("000001", 12_025), ("000002", 2_000), ("000003", 7_550))),
    (2, (("000004", 5_525), ("000005", 9_975))),
)


def make_workbook(path: Path, sheet: str, month: int, rows: tuple[tuple[str, int], ...]) -> None:
    with xlsxwriter.Workbook(path) as workbook:
        page = workbook.add_worksheet(sheet)
        code_format = workbook.add_format({"num_format": "@"})
        date_format = workbook.add_format({"num_format": "yyyy-mm-dd"})
        amount_format = workbook.add_format({"num_format": "0.00"})
        page.write_row(0, 0, HEADERS)
        for index, (policy, cents) in enumerate(rows, start=1):
            page.write_string(index, 0, policy, code_format)
            page.write_datetime(index, 1, datetime(2026, month, index), date_format)
            page.write_datetime(index, 2, datetime(2026, month, index + 1), date_format)
            page.write_number(index, 3, cents / 100, amount_format)
            page.write_string(index, 4, "SYNTHETIC")
            page.write_string(index, 5, "BRANCH_A")
            page.write_string(index, 6, "TRY")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("destination", type=Path, help="A new local fixture directory")
    args = parser.parse_args()
    args.destination.mkdir(parents=True, exist_ok=False)
    make_workbook(args.destination / "target.xlsx", "Ana", 1, ())
    for month, rows in MONTHS:
        make_workbook(args.destination / f"source_2026_{month:02}.xlsx", "Veri", month, rows)


if __name__ == "__main__":
    main()
