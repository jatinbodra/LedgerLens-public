"""
Prosperity Bank statement parser.

Extracts deposits/credits and checks/other-debits from a Prosperity Bank
business-checking PDF statement and reconciles the parsed entries against the
statement's own summary totals.

Public API:
    parse_statement(pdf_path) -> ParsedStatement
"""

import re
from collections import defaultdict
from dataclasses import dataclass, field

import pdfplumber

DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{4}$")
MONEY_RE = re.compile(r"-?\$?-?[\d,]+\.\d{2}")
CHECK_TOKEN_RE = re.compile(
    r"(\d{3,6})\*?\s+(\d{2}-\d{2})\s+(\$?[\d,]+\.\d{2})"
)
SUMMARY_CREDITS_RE = re.compile(r"(\d+)\s+Deposits/Other Credits.*?\$([\d,]+\.\d{2})")
SUMMARY_DEBITS_RE = re.compile(r"(\d+)\s+Checks/Other Debits.*?\$([\d,]+\.\d{2})")
STMT_DATE_RE = re.compile(r"Statement Date\s+(\d{1,2}/\d{1,2}/\d{4})")
# Internet transfer rows (e.g. "Internet Trf Deposit INTERNET XFR FRM CHECKG" on
# the credit side, "Internet Trf W/D INTERNET XFR TO CHECKG" on the debit side).
TRANSFER_RE = re.compile(r"INTERNET\s+XFR", re.IGNORECASE)

# Lines we never treat as transactions.
NOISE_SUBSTR = (
    "MEMBER FDIC", "NYSE Symbol", "Page ", "Account No", "Statement Date",
    "Date Description Amount", "Check Number", "Beginning Balance",
    "Deposits/Other Credits", "Checks/Other Debits", "Ending Balance",
    "Days in Statement Period", "Total Enclosures", "DAILY ENDING BALANCE",
    "TOTAL OVERDRAFT FEES", "Total Overdraft Fees", "Total Return Item Fees",
    "Total For This Period", "Total Year-to-Date", "STATEMENT SUMMARY",
)

# Section state machine
SEC_NONE, SEC_CREDITS, SEC_CHECKS, SEC_DEBITS = range(4)


@dataclass
class Entry:
    date: str
    description: str
    amount: float


@dataclass
class ParsedStatement:
    credits: list = field(default_factory=list)
    debits: list = field(default_factory=list)
    credit_transfers: list = field(default_factory=list)
    debit_transfers: list = field(default_factory=list)
    checks: list = field(default_factory=list)
    statement_date: str = ""
    expected_credit_count: int = None
    expected_credit_total: float = None
    expected_debit_count: int = None
    expected_debit_total: float = None

    @property
    def credit_total(self):
        return round(sum(e.amount for e in self.credits), 2)

    @property
    def debit_total(self):
        return round(sum(e.amount for e in self.debits), 2)

    @property
    def credit_transfer_total(self):
        return round(sum(e.amount for e in self.credit_transfers), 2)

    @property
    def debit_transfer_total(self):
        return round(sum(e.amount for e in self.debit_transfers), 2)

    @property
    def check_total(self):
        return round(sum(e.amount for e in self.checks), 2)

    def reconciliation(self):
        """Return a dict describing whether parsed data matches the summary."""
        def cmp(parsed_n, parsed_sum, exp_n, exp_sum):
            return {
                "parsed_count": parsed_n,
                "expected_count": exp_n,
                "count_ok": exp_n is None or parsed_n == exp_n,
                "parsed_total": parsed_sum,
                "expected_total": exp_sum,
                "total_ok": exp_sum is None or abs(parsed_sum - exp_sum) < 0.005,
            }
        c = cmp(len(self.credits), self.credit_total,
                self.expected_credit_count, self.expected_credit_total)
        d = cmp(len(self.debits), self.debit_total,
                self.expected_debit_count, self.expected_debit_total)
        return {
            "credits": c,
            "debits": d,
            "all_ok": c["count_ok"] and c["total_ok"]
            and d["count_ok"] and d["total_ok"],
        }


def _money(tok):
    return float(tok.replace("$", "").replace(",", ""))


def _lines(page, tol=3):
    """Cluster words into visual lines using their top coordinate."""
    words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
    buckets = defaultdict(list)
    for w in words:
        buckets[round(w["top"] / tol)].append(w)
    out = []
    for k in sorted(buckets):
        row = sorted(buckets[k], key=lambda w: w["x0"])
        out.append(" ".join(w["text"] for w in row).strip())
    return out


def _is_noise(line):
    return any(s in line for s in NOISE_SUBSTR)


def _parse_txn_line(line):
    """Parse a 'date  description  amount' transaction row.

    Tolerates left-margin barcode/junk tokens that occasionally share a
    horizontal band with a real row (e.g. '0000 09/02/2025 ACH Deposit ...').
    """
    parts = line.split()
    # find the first token that is a full date; ignore anything before it
    date_idx = next((i for i, p in enumerate(parts) if DATE_RE.match(p)), None)
    if date_idx is None:
        return None
    parts = parts[date_idx:]
    money_tokens = [p for p in parts if MONEY_RE.fullmatch(p)]
    if not money_tokens:
        return None
    amount = _money(money_tokens[-1])
    last_amt_idx = len(parts) - 1 - parts[::-1].index(money_tokens[-1])
    desc = " ".join(parts[1:last_amt_idx]).strip()
    return Entry(parts[0], desc, amount)


def _parse_check_line(line, year):
    """Parse a CHECKS row that may hold up to three check entries."""
    out = []
    for num, md, amt in CHECK_TOKEN_RE.findall(line):
        mm, dd = md.split("-")
        out.append(Entry(f"{mm}/{dd}/{year}", f"Check {num}", _money(amt)))
    return out


def parse_statement(pdf_path):
    result = ParsedStatement()
    section = SEC_NONE
    year = "2025"

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            for line in _lines(page):
                if not line:
                    continue

                m = STMT_DATE_RE.search(line)
                if m and not result.statement_date:
                    result.statement_date = m.group(1)
                    year = m.group(1).split("/")[-1]

                mc = SUMMARY_CREDITS_RE.search(line)
                if mc:
                    result.expected_credit_count = int(mc.group(1))
                    result.expected_credit_total = _money(mc.group(2))
                md = SUMMARY_DEBITS_RE.search(line)
                if md:
                    result.expected_debit_count = int(md.group(1))
                    result.expected_debit_total = _money(md.group(2))

                # Section switches
                if "DEPOSITS/OTHER CREDITS" in line:
                    section = SEC_CREDITS
                    continue
                if line.strip() == "CHECKS" or line.startswith("CHECKS "):
                    section = SEC_CHECKS
                    continue
                if "OTHER DEBITS" in line:
                    section = SEC_DEBITS
                    continue
                if "DAILY ENDING BALANCE" in line or "TOTAL OVERDRAFT FEES" in line:
                    section = SEC_NONE
                    continue

                if _is_noise(line):
                    continue

                if section == SEC_CREDITS:
                    e = _parse_txn_line(line)
                    if e:
                        # Credits tab holds ALL deposits; transfers also get their own list.
                        result.credits.append(e)
                        if TRANSFER_RE.search(e.description):
                            result.credit_transfers.append(e)
                elif section == SEC_CHECKS:
                    # Checks tab holds ALL checks; they also stay in debits.
                    parsed_checks = _parse_check_line(line, year)
                    result.debits.extend(parsed_checks)
                    result.checks.extend(parsed_checks)
                elif section == SEC_DEBITS:
                    e = _parse_txn_line(line)
                    if e:
                        # Debits tab holds ALL debits; transfers also get their own list.
                        result.debits.append(e)
                        if TRANSFER_RE.search(e.description):
                            result.debit_transfers.append(e)

    return result
