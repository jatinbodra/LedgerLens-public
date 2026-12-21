"""Write a ParsedStatement to an .xlsx with separate Credits and Debits sheets."""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

MONEY_FMT = "$#,##0.00"


def _styles():
    thin = Side(style="thin", color="BFBFBF")
    return {
        "border": Border(left=thin, right=thin, top=thin, bottom=thin),
        "hdr_fill": PatternFill("solid", start_color="1F4E78"),
        "hdr_font": Font(name="Arial", bold=True, color="FFFFFF", size=11),
        "total_fill": PatternFill("solid", start_color="DDEBF7"),
        "total_font": Font(name="Arial", bold=True, size=11),
        "title_font": Font(name="Arial", bold=True, size=13),
        "base_font": Font(name="Arial", size=10),
        "warn_font": Font(name="Arial", bold=True, size=10, color="C00000"),
    }


def _build_sheet(ws, entries, title, amount_header, s):
    ws["A1"] = title
    ws["A1"].font = s["title_font"]
    ws.merge_cells("A1:C1")

    for col, head in enumerate(["Date", "Description", amount_header], 1):
        c = ws.cell(row=3, column=col, value=head)
        c.font = s["hdr_font"]
        c.fill = s["hdr_fill"]
        c.border = s["border"]
        c.alignment = Alignment(
            horizontal="left" if col == 2 else "center", vertical="center"
        )

    r = 4
    for e in entries:
        ws.cell(row=r, column=1, value=e.date).font = s["base_font"]
        ws.cell(row=r, column=2, value=e.description).font = s["base_font"]
        amt = ws.cell(row=r, column=3, value=e.amount)
        amt.font = s["base_font"]
        amt.number_format = MONEY_FMT
        for col in range(1, 4):
            ws.cell(row=r, column=col).border = s["border"]
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
        r += 1

    last = r - 1
    tc = ws.cell(row=r, column=2, value="TOTAL")
    tc.font = s["total_font"]
    tc.fill = s["total_fill"]
    tc.alignment = Alignment(horizontal="right")
    sc = ws.cell(row=r, column=3, value=f"=SUM(C4:C{last})" if last >= 4 else 0)
    sc.font = s["total_font"]
    sc.fill = s["total_fill"]
    sc.number_format = MONEY_FMT
    ws.cell(row=r, column=1).fill = s["total_fill"]
    for col in range(1, 4):
        ws.cell(row=r, column=col).border = s["border"]

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 62
    ws.column_dimensions["C"].width = 16
    ws.freeze_panes = "A4"


def write_workbook(parsed, out_path):
    s = _styles()
    wb = Workbook()
    suffix = f" — {parsed.statement_date}" if parsed.statement_date else ""

    ws1 = wb.active
    ws1.title = "Credits (Deposits)"
    _build_sheet(ws1, parsed.credits,
                 f"DEPOSITS / OTHER CREDITS{suffix}", "Credit Amount", s)

    ws2 = wb.create_sheet("Debits")
    _build_sheet(ws2, parsed.debits,
                 f"CHECKS / OTHER DEBITS{suffix}", "Debit Amount", s)

    ws3 = wb.create_sheet("Credit Transfers")
    _build_sheet(ws3, parsed.credit_transfers,
                 f"CREDIT TRANSFERS{suffix}", "Credit Amount", s)

    ws4 = wb.create_sheet("Debit Transfers")
    _build_sheet(ws4, parsed.debit_transfers,
                 f"DEBIT TRANSFERS{suffix}", "Debit Amount", s)

    ws5 = wb.create_sheet("Checks")
    _build_sheet(ws5, parsed.checks,
                 f"CHECKS{suffix}", "Debit Amount", s)

    wb.save(out_path)
    return out_path
