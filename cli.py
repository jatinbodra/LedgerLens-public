#!/usr/bin/env python3
"""
Convert a Prosperity Bank statement PDF into an Excel file with separate
Credits and Debits sheets.

Usage:
    python cli.py statement.pdf
    python cli.py statement.pdf -o report.xlsx
"""

import argparse
import os
import sys

from statement_parser import parse_statement
from exporter import write_workbook


def main():
    ap = argparse.ArgumentParser(description="Split a bank statement PDF into credit/debit Excel sheets.")
    ap.add_argument("pdf", help="Path to the statement PDF")
    ap.add_argument("-o", "--output", help="Output .xlsx path")
    ap.add_argument("--strict", action="store_true",
                    help="Exit with error if reconciliation against the statement summary fails")
    args = ap.parse_args()

    if not os.path.isfile(args.pdf):
        sys.exit(f"File not found: {args.pdf}")

    out = args.output or os.path.splitext(args.pdf)[0] + "_credits_debits.xlsx"

    parsed = parse_statement(args.pdf)
    rec = parsed.reconciliation()
    c, d = rec["credits"], rec["debits"]

    def fmt(x):
        return "n/a" if x is None else f"${x:,.2f}"

    print(f"Statement date : {parsed.statement_date or 'unknown'}")
    print(f"Credits        : {c['parsed_count']} entries, {fmt(c['parsed_total'])} "
          f"(summary: {c['expected_count']} / {fmt(c['expected_total'])}) "
          f"{'OK' if c['count_ok'] and c['total_ok'] else 'MISMATCH'}")
    print(f"Debits         : {d['parsed_count']} entries, {fmt(d['parsed_total'])} "
          f"(summary: {d['expected_count']} / {fmt(d['expected_total'])}) "
          f"{'OK' if d['count_ok'] and d['total_ok'] else 'MISMATCH'}")

    write_workbook(parsed, out)
    print(f"Wrote          : {out}")

    if args.strict and not rec["all_ok"]:
        sys.exit("Reconciliation failed (--strict).")


if __name__ == "__main__":
    main()
