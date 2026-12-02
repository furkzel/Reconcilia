# Independent Reference Oracle (`verification/oracle/`)

This directory will house the pure Python stdlib Reference Oracle implemented in Master Prompt II (`WP-01`).

Design requirements:
- Zero dependency on `polars`, `fastexcel`, `openpyxl`, `XlsxWriter`, or Excel COM.
- Uses `csv`, `json`, `decimal.Decimal` (`prec=28`), `datetime.date`, and `hashlib.sha256`.
- Serves as the independent mathematical and control-logic truth source for three-way parity (`Oracle == Studio == Excel`).
