# Statement Splitter

Upload a **Prosperity Bank** business-checking statement PDF and get an Excel
workbook with two sheets — **Credits (Deposits)** and **Debits (Checks / Other
Debits)** — each ending in a total. Every run reconciles the parsed entries
against the statement's own summary line, so you know immediately whether
anything was missed or miscounted.

## What's inside

| File | Purpose |
|------|---------|
| `statement_parser.py` | Core engine: PDF → structured credits/debits + reconciliation |
| `exporter.py` | Writes the styled `.xlsx` (Credits + Debits sheets, SUM totals) |
| `cli.py` | Command-line: `python cli.py statement.pdf` |
| `app.py` | Drag-and-drop web UI (Streamlit) |
| `requirements.txt` | Dependencies |

## Setup

```bash
python -m venv .venv && source .venv/bin/activate      # optional
pip install -r requirements.txt
```

## Use it — web app (upload & download)

```bash
streamlit run app.py
```

Opens in your browser. Drag in a PDF, see the credit/debit tables and the
reconciliation status, then click **Download Excel report**.

## Use it — command line

```bash
python cli.py sample_statement.pdf
# writes sample_statement_credits_debits.xlsx

python cli.py statement.pdf -o september.xlsx     # choose output name
python cli.py statement.pdf --strict              # fail if reconciliation is off
```

Example output:

```
Statement date : 9/30/2099
Credits        : 6 entries, $10,000.00 (summary: 6 / $10,000.00) OK
Debits         : 7 entries, $4,862.00 (summary: 7 / $4,862.00) OK
Wrote          : sample_statement_credits_debits.xlsx
```

## Use it — from your own code

```python
from statement_parser import parse_statement
from exporter import write_workbook

parsed = parse_statement("statement.pdf")
print(parsed.reconciliation()["all_ok"])     # True if it ties to the summary
write_workbook(parsed, "out.xlsx")
```

## How the reconciliation works

The statement summary states the expected number of deposits/credits and
checks/debits and their totals. The parser extracts those expected figures and
compares them to what it actually pulled from the transaction tables. If counts
or totals differ, the web app shows a warning and the `--strict` CLI flag exits
non-zero — your signal to eyeball the entries before trusting them.

## Scope & notes

- Tuned to the **Prosperity Bank** statement layout (DEPOSITS/OTHER CREDITS,
  CHECKS, OTHER DEBITS sections). Other banks' layouts will need their own
  section rules.
- Checks are listed by their clearing date with the check number kept in the
  description, then merged ahead of the other debits on the Debits sheet.
- **Descriptions** are taken from the PDF's embedded text, which can carry minor
  OCR-style artifacts (stray characters in reference numbers). Amounts, counts,
  and dates are validated by the reconciliation; description strings are not.
- The total cells are live `=SUM(...)` formulas, so the workbook recalculates if
  you edit rows in Excel.

## Sample data

`sample_output.xlsx` and the example output above use invented transactions.
They do not come from a real bank statement.
