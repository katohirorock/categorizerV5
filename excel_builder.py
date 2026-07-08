"""
Excel workbook builders for business and personal accounts.
"""

import io
from datetime import datetime
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
SECTION_FONT = Font(bold=True, size=12, color="FFFFFF")
SECTION_FILL_INC = PatternFill("solid", fgColor="2E7D32")
SECTION_FILL_EXP = PatternFill("solid", fgColor="C62828")
CAPITAL_FILL = PatternFill("solid", fgColor="6A1B9A")
SUB_HEADER_FILL = PatternFill("solid", fgColor="D1C4E9")
TOTAL_FONT = Font(bold=True)
TOTAL_FILL = PatternFill("solid", fgColor="FFE082")
NET_FILL = PatternFill("solid", fgColor="BBDEFB")
CENTER = Alignment(horizontal="center", vertical="center")
BORDER = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)

MONEY_FMT = '"$"#,##0.00'
MONEY_SIGNED_FMT = '"$"#,##0.00;[Red]-"$"#,##0.00'


def _sorted_period_key(period_label):
    try:
        return datetime.strptime(period_label, "%B %Y")
    except ValueError:
        return datetime.max


def _add_month_sheet(wb, period_label, transactions, capital_cats):
    sheet_name = period_label[:31]
    ws = wb.create_sheet(title=sheet_name)
    ws["A1"] = period_label
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:F1")

    for col, h in enumerate(["Date", "Description", "Category", "Income", "Expense", "Capital"], 1):
        c = ws.cell(row=3, column=col, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER

    capital_row_fill = PatternFill("solid", fgColor="EDE7F6")

    row = 4
    sorted_txs = sorted(
        transactions,
        key=lambda t: (t["date"] or datetime(1900, 1, 1).date(), t["section"]),
    )
    for tx in sorted_txs:
        ws.cell(row=row, column=1, value=tx["date"].strftime("%m/%d/%Y") if tx["date"] else tx["date_str"])
        ws.cell(row=row, column=2, value=tx["description"][:200])
        ws.cell(row=row, column=3, value=tx["category"])
        is_capital = tx["category"] in capital_cats
        if is_capital:
            amt = tx["amount"] if tx["type"] == "income" else -tx["amount"]
            cell = ws.cell(row=row, column=6, value=amt)
            cell.number_format = MONEY_SIGNED_FMT
            for cc in range(1, 7):
                ws.cell(row=row, column=cc).fill = capital_row_fill
        elif tx["type"] == "income":
            ws.cell(row=row, column=4, value=tx["amount"]).number_format = MONEY_FMT
        else:
            ws.cell(row=row, column=5, value=tx["amount"]).number_format = MONEY_FMT
        row += 1

    total_row = row + 1
    ws.cell(row=total_row, column=3, value="TOTAL").font = TOTAL_FONT
    ws.cell(row=total_row, column=3).fill = TOTAL_FILL
    ws.cell(row=total_row, column=4, value=f"=SUM(D4:D{row-1})").number_format = MONEY_FMT
    ws.cell(row=total_row, column=4).font = TOTAL_FONT
    ws.cell(row=total_row, column=4).fill = TOTAL_FILL
    ws.cell(row=total_row, column=5, value=f"=SUM(E4:E{row-1})").number_format = MONEY_FMT
    ws.cell(row=total_row, column=5).font = TOTAL_FONT
    ws.cell(row=total_row, column=5).fill = TOTAL_FILL
    ws.cell(row=total_row, column=6, value=f"=SUM(F4:F{row-1})").number_format = MONEY_SIGNED_FMT
    ws.cell(row=total_row, column=6).font = TOTAL_FONT
    ws.cell(row=total_row, column=6).fill = TOTAL_FILL

    net_row = total_row + 1
    ws.cell(row=net_row, column=3, value="NET OPERATING (Income - Expense)").font = TOTAL_FONT
    ws.cell(row=net_row, column=3).fill = NET_FILL
    ws.cell(row=net_row, column=4, value=f"=D{total_row}-E{total_row}").number_format = MONEY_FMT
    ws.cell(row=net_row, column=4).font = TOTAL_FONT
    ws.cell(row=net_row, column=4).fill = NET_FILL

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 65
    ws.column_dimensions['C'].width = 22
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 14
    ws.column_dimensions['F'].width = 14
    ws.freeze_panes = "A4"
    last_data_row = row - 1
    if last_data_row >= 4:
        ws.auto_filter.ref = f"A3:F{last_data_row}"


def _add_all_transactions_sheet(wb, months_data, capital_cats, index=1):
    """
    A single sheet listing every transaction across every period, with a
    Period column and AutoFilter on all columns.
    """
    ws = wb.create_sheet(title="All Transactions", index=index)
    ws["A1"] = "All Transactions — Every Period"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:G1")

    headers = ["Period", "Date", "Description", "Category", "Income", "Expense", "Capital"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=col, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER

    capital_row_fill = PatternFill("solid", fgColor="EDE7F6")
    row = 4
    for period, txs in months_data:
        sorted_txs = sorted(
            txs, key=lambda t: (t["date"] or datetime(1900, 1, 1).date(), t["section"])
        )
        for tx in sorted_txs:
            ws.cell(row=row, column=1, value=period)
            ws.cell(row=row, column=2, value=tx["date"].strftime("%m/%d/%Y") if tx["date"] else tx["date_str"])
            ws.cell(row=row, column=3, value=tx["description"][:200])
            ws.cell(row=row, column=4, value=tx["category"])
            is_capital = tx["category"] in capital_cats
            if is_capital:
                amt = tx["amount"] if tx["type"] == "income" else -tx["amount"]
                cell = ws.cell(row=row, column=7, value=amt)
                cell.number_format = MONEY_SIGNED_FMT
                for cc in range(1, 8):
                    ws.cell(row=row, column=cc).fill = capital_row_fill
            elif tx["type"] == "income":
                ws.cell(row=row, column=5, value=tx["amount"]).number_format = MONEY_FMT
            else:
                ws.cell(row=row, column=6, value=tx["amount"]).number_format = MONEY_FMT
            row += 1

    ws.column_dimensions['A'].width = 16
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 65
    ws.column_dimensions['D'].width = 22
    ws.column_dimensions['E'].width = 14
    ws.column_dimensions['F'].width = 14
    ws.column_dimensions['G'].width = 14
    ws.freeze_panes = "A4"
    last_data_row = row - 1
    if last_data_row >= 4:
        ws.auto_filter.ref = f"A3:G{last_data_row}"


def _add_review_sheet(wb, months_data):
    """Add a Review sheet listing any UNCATEGORIZED transactions."""
    review_items = [
        (period, tx) for period, txs in months_data
        for tx in txs if tx["category"].startswith("UNCATEGORIZED")
    ]
    if not review_items:
        return
    rev = wb.create_sheet(title="Review")
    rev["A1"] = "Items that could not be auto-categorized — please review"
    rev["A1"].font = Font(bold=True, size=12, color="C62828")
    rev.merge_cells("A1:E1")
    for i, h in enumerate(["Period", "Date", "Description", "Amount", "Type"], 1):
        c = rev.cell(row=3, column=i, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER
    for r, (period, tx) in enumerate(review_items, 4):
        rev.cell(row=r, column=1, value=period)
        rev.cell(row=r, column=2, value=tx["date_str"])
        rev.cell(row=r, column=3, value=tx["description"][:200])
        rev.cell(row=r, column=4, value=tx["amount"]).number_format = MONEY_FMT
        rev.cell(row=r, column=5, value=tx["type"])
    rev.column_dimensions['A'].width = 18
    rev.column_dimensions['B'].width = 12
    rev.column_dimensions['C'].width = 80
    rev.column_dimensions['D'].width = 14
    rev.column_dimensions['E'].width = 12
    rev.auto_filter.ref = f"A3:E{3 + len(review_items)}"


def _build_summary_business(wb, months_data, rules):
    """Build the Business Summary tab with Income / Expenses / Capital sections."""
    capital_cats = set(rules.get("capital_categories", []))
    distribution_cats = list(rules.get("distribution_categories", []))

    summary = wb.create_sheet(title="Summary", index=0)
    summary["A1"] = "Business Categorized Summary"
    summary["A1"].font = Font(bold=True, size=14)
    summary.merge_cells("A1:O1")

    period_labels = [m[0] for m in months_data]
    headers = ["Category"] + period_labels + ["TOTAL"]
    for idx, h in enumerate(headers, 1):
        c = summary.cell(row=4, column=idx, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER
        c.border = BORDER

    inc_totals = defaultdict(lambda: defaultdict(float))
    exp_totals = defaultdict(lambda: defaultdict(float))
    for period, txs in months_data:
        for tx in txs:
            if tx["type"] == "income":
                inc_totals[tx["category"]][period] += tx["amount"]
            else:
                exp_totals[tx["category"]][period] += tx["amount"]

    row = 5

    summary.cell(row=row, column=1, value="INCOME").font = SECTION_FONT
    summary.cell(row=row, column=1).fill = SECTION_FILL_INC
    summary.cell(row=row, column=1).alignment = CENTER
    for col in range(2, len(headers) + 1):
        summary.cell(row=row, column=col).fill = SECTION_FILL_INC
    row += 1

    inc_data_start = row
    inc_cats = sorted([c for c in inc_totals.keys() if c not in capital_cats])
    for cat in inc_cats:
        summary.cell(row=row, column=1, value=cat).border = BORDER
        for i, period in enumerate(period_labels, start=2):
            v = inc_totals[cat].get(period, 0)
            cell = summary.cell(row=row, column=i, value=v if v != 0 else None)
            cell.number_format = MONEY_FMT
            cell.border = BORDER
        last_col = len(headers)
        cls, cle = get_column_letter(2), get_column_letter(last_col - 1)
        cell = summary.cell(row=row, column=last_col, value=f"=SUM({cls}{row}:{cle}{row})")
        cell.number_format = MONEY_FMT
        cell.font = Font(bold=True)
        cell.border = BORDER
        row += 1
    inc_data_end = row - 1
    inc_subtotal_row = row
    summary.cell(row=row, column=1, value="TOTAL INCOME").font = TOTAL_FONT
    summary.cell(row=row, column=1).fill = TOTAL_FILL
    summary.cell(row=row, column=1).border = BORDER
    inc_section_empty = inc_data_end < inc_data_start
    for i in range(2, len(headers) + 1):
        c = get_column_letter(i)
        value = 0 if inc_section_empty else f"=SUM({c}{inc_data_start}:{c}{inc_data_end})"
        summary.cell(row=row, column=i, value=value)
        summary.cell(row=row, column=i).number_format = MONEY_FMT
        summary.cell(row=row, column=i).font = TOTAL_FONT
        summary.cell(row=row, column=i).fill = TOTAL_FILL
        summary.cell(row=row, column=i).border = BORDER
    row += 2

    summary.cell(row=row, column=1, value="EXPENSES").font = SECTION_FONT
    summary.cell(row=row, column=1).fill = SECTION_FILL_EXP
    summary.cell(row=row, column=1).alignment = CENTER
    for col in range(2, len(headers) + 1):
        summary.cell(row=row, column=col).fill = SECTION_FILL_EXP
    row += 1

    exp_data_start = row
    exp_cats = sorted([c for c in exp_totals.keys() if c not in capital_cats])
    for cat in exp_cats:
        summary.cell(row=row, column=1, value=cat).border = BORDER
        for i, period in enumerate(period_labels, start=2):
            v = exp_totals[cat].get(period, 0)
            cell = summary.cell(row=row, column=i, value=v if v != 0 else None)
            cell.number_format = MONEY_FMT
            cell.border = BORDER
        last_col = len(headers)
        cls, cle = get_column_letter(2), get_column_letter(last_col - 1)
        cell = summary.cell(row=row, column=last_col, value=f"=SUM({cls}{row}:{cle}{row})")
        cell.number_format = MONEY_FMT
        cell.font = Font(bold=True)
        cell.border = BORDER
        row += 1
    exp_data_end = row - 1
    exp_subtotal_row = row
    summary.cell(row=row, column=1, value="TOTAL EXPENSES").font = TOTAL_FONT
    summary.cell(row=row, column=1).fill = TOTAL_FILL
    summary.cell(row=row, column=1).border = BORDER
    exp_section_empty = exp_data_end < exp_data_start
    for i in range(2, len(headers) + 1):
        c = get_column_letter(i)
        value = 0 if exp_section_empty else f"=SUM({c}{exp_data_start}:{c}{exp_data_end})"
        summary.cell(row=row, column=i, value=value)
        summary.cell(row=row, column=i).number_format = MONEY_FMT
        summary.cell(row=row, column=i).font = TOTAL_FONT
        summary.cell(row=row, column=i).fill = TOTAL_FILL
        summary.cell(row=row, column=i).border = BORDER
    row += 1

    summary.cell(row=row, column=1, value="NET OPERATING (Income - Expenses)").font = Font(bold=True, size=12)
    summary.cell(row=row, column=1).fill = NET_FILL
    summary.cell(row=row, column=1).border = BORDER
    for i in range(2, len(headers) + 1):
        c = get_column_letter(i)
        summary.cell(row=row, column=i, value=f"={c}{inc_subtotal_row}-{c}{exp_subtotal_row}")
        summary.cell(row=row, column=i).number_format = MONEY_FMT
        summary.cell(row=row, column=i).font = Font(bold=True, size=12)
        summary.cell(row=row, column=i).fill = NET_FILL
        summary.cell(row=row, column=i).border = BORDER
    row += 2

    if capital_cats:
        summary.cell(row=row, column=1, value="CAPITAL / NON-OPERATING (excluded from P&L)").font = SECTION_FONT
        summary.cell(row=row, column=1).fill = CAPITAL_FILL
        summary.cell(row=row, column=1).alignment = CENTER
        for col in range(2, len(headers) + 1):
            summary.cell(row=row, column=col).fill = CAPITAL_FILL
        row += 1

        cap_start = row
        for cat in sorted(capital_cats):
            inflow_data = inc_totals.get(cat, {})
            outflow_data = exp_totals.get(cat, {})
            if any(inflow_data.values()):
                summary.cell(row=row, column=1, value=f"{cat} (IN)").border = BORDER
                for i, period in enumerate(period_labels, start=2):
                    v = inflow_data.get(period, 0)
                    cell = summary.cell(row=row, column=i, value=v if v != 0 else None)
                    cell.number_format = MONEY_SIGNED_FMT
                    cell.border = BORDER
                last_col = len(headers)
                cls, cle = get_column_letter(2), get_column_letter(last_col - 1)
                cell = summary.cell(row=row, column=last_col, value=f"=SUM({cls}{row}:{cle}{row})")
                cell.number_format = MONEY_SIGNED_FMT
                cell.font = Font(bold=True)
                cell.border = BORDER
                row += 1
            if any(outflow_data.values()):
                is_dist = cat in distribution_cats
                label = f"{cat} (OUT — Distribui\u00e7\u00e3o de Lucro)" if is_dist else f"{cat} (OUT)"
                summary.cell(row=row, column=1, value=label).border = BORDER
                for i, period in enumerate(period_labels, start=2):
                    v = outflow_data.get(period, 0)
                    cell = summary.cell(row=row, column=i, value=-v if v != 0 else None)
                    cell.number_format = MONEY_SIGNED_FMT
                    cell.border = BORDER
                last_col = len(headers)
                cls, cle = get_column_letter(2), get_column_letter(last_col - 1)
                cell = summary.cell(row=row, column=last_col, value=f"=SUM({cls}{row}:{cle}{row})")
                cell.number_format = MONEY_SIGNED_FMT
                cell.font = Font(bold=True)
                cell.border = BORDER
                row += 1

        cap_end = row - 1
        summary.cell(row=row, column=1, value="NET CAPITAL MOVEMENT").font = TOTAL_FONT
        summary.cell(row=row, column=1).fill = TOTAL_FILL
        summary.cell(row=row, column=1).border = BORDER
        cap_section_empty = cap_end < cap_start
        for i in range(2, len(headers) + 1):
            c = get_column_letter(i)
            value = 0 if cap_section_empty else f"=SUM({c}{cap_start}:{c}{cap_end})"
            summary.cell(row=row, column=i, value=value)
            summary.cell(row=row, column=i).number_format = MONEY_SIGNED_FMT
            summary.cell(row=row, column=i).font = TOTAL_FONT
            summary.cell(row=row, column=i).fill = TOTAL_FILL
            summary.cell(row=row, column=i).border = BORDER

    summary.column_dimensions['A'].width = 36
    for i in range(2, len(headers) + 1):
        summary.column_dimensions[get_column_letter(i)].width = 13
    summary.freeze_panes = "B5"


def _add_notes_business(wb):
    notes = wb.create_sheet(title="Notes & Methodology")
    lines = [
        ("Business Statement — Categorized Summary", Font(bold=True, size=14)),
        ("Generated by the Kaizen Statement Categorizer", Font(italic=True, size=10)),
        ("", None),
        ("STRUCTURE", Font(bold=True, size=12)),
        ("  \u2022 INCOME section = client payments and operating revenue", None),
        ("  \u2022 EXPENSES section = deductible operating costs", None),
        ("  \u2022 CAPITAL / NON-OPERATING = excluded from operating P&L", None),
        ("      Includes property purchases, owner distributions (Distribui\u00e7\u00e3o de Lucro),", None),
        ("      owner reimbursements (REEMBOLSO), and refunds (AMAZON REFUNDS).", None),
        ("", None),
        ("SPECIAL ENTRIES", Font(bold=True, size=12)),
        ("  \u2022 The $1,218 payment to Connection Consulting is auto-split into", None),
        ("      $430 BUSINESS TAX + $430 BUSINESS TAX + $358 PERSONAL TAX", None),
        ("", None),
        ("For editing rules or categories, use the dashboard's Rules tab.", Font(italic=True, size=10, color="666666")),
    ]
    for r, (text, font) in enumerate(lines, 1):
        cell = notes.cell(row=r, column=1, value=text)
        if font:
            cell.font = font
    notes.column_dimensions['A'].width = 100


def build_business_excel(months_data, rules):
    """Build the business categorized workbook. Returns bytes."""
    wb = Workbook()
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    months_data = sorted(months_data, key=lambda m: _sorted_period_key(m[0]))
    capital_cats = set(rules.get("capital_categories", []))

    for period, txs in months_data:
        _add_month_sheet(wb, period, txs, capital_cats)

    _build_summary_business(wb, months_data, rules)
    _add_notes_business(wb)
    _add_all_transactions_sheet(wb, months_data, capital_cats)
    _add_review_sheet(wb, months_data)

    desired = ["Summary", "Notes & Methodology", "All Transactions"] + [m[0][:31] for m in months_data]
    if "Review" in wb.sheetnames:
        desired.append("Review")
    wb._sheets = [wb[name] for name in desired if name in wb.sheetnames]

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==========================================================
# PERSONAL EXCEL
# ==========================================================

PERSONAL_FIXED = {
    "MORTGAGE", "HOA", "DUKE ENERGY", "NATURAL GAS", "ORANGE WATER", "APPLE TV",
    "QUANTUM FIBER", "DISNEY ANNUAL PASS", "CREDIT CARD", "APPLE ICLOUD",
    "APPLE YOUTUBE PREM", "EMPREGADA", "TESLA LEASE", "CADILLAC LOAN", "RAM PAYMENT",
    "CAR PAYMENT", "LIFE INSURANCE", "HEALTH INSURANCE", "T-MOBILE", "GYM / PILATES",
    "M\u00c3E", "PAI", "LUCAS", "LAURA", "Aulas Ingl\u00eas Mam\u00e3e", "E-PASS / SUNPASS",
}

PERSONAL_SUPERFLUO = {
    "SUPERFLUO", "CINEMA", "VIAGEM/PASSEIOS", "PRESENTES", "ROUPAS & TENIS ETC",
}

PERSONAL_INCOME_ORDER = [
    "Kato Outsourcing USA", "Habib\u00b4s Brasil", "Kato Brasil", "Alugu\u00e9is Brasil",
    "Recursos Extras", "REEMBOLSOS", "Aplica\u00e7\u00e3o no Savings",
]


def _build_summary_personal(wb, months_data, rules):
    """Personal Summary: Income / Fixed / Variable / Superfluo sub-sections, plus Capital if used."""
    capital_cats = set(rules.get("capital_categories", []))

    summary = wb.create_sheet(title="Summary", index=0)
    summary["A1"] = "Personal Categorized Summary"
    summary["A1"].font = Font(bold=True, size=14)
    summary.merge_cells("A1:O1")

    period_labels = [m[0] for m in months_data]
    headers = ["Category"] + period_labels + ["TOTAL"]
    for idx, h in enumerate(headers, 1):
        c = summary.cell(row=4, column=idx, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTER
        c.border = BORDER

    inc_totals = defaultdict(lambda: defaultdict(float))
    exp_totals = defaultdict(lambda: defaultdict(float))
    for period, txs in months_data:
        for tx in txs:
            if tx["type"] == "income":
                inc_totals[tx["category"]][period] += tx["amount"]
            else:
                exp_totals[tx["category"]][period] += tx["amount"]

    row = 5

    def _write_section_header(row, title, fill):
        summary.cell(row=row, column=1, value=title).font = SECTION_FONT
        summary.cell(row=row, column=1).fill = fill
        summary.cell(row=row, column=1).alignment = CENTER
        for col in range(2, len(headers) + 1):
            summary.cell(row=row, column=col).fill = fill
        return row + 1

    def _write_data_row(row, cat, totals_dict, signed=False):
        summary.cell(row=row, column=1, value=cat).border = BORDER
        for i, period in enumerate(period_labels, start=2):
            v = totals_dict.get(cat, {}).get(period, 0)
            display = -v if signed else v
            cell = summary.cell(row=row, column=i, value=display if v != 0 else None)
            cell.number_format = MONEY_SIGNED_FMT if signed else MONEY_FMT
            cell.border = BORDER
        last_col = len(headers)
        cls, cle = get_column_letter(2), get_column_letter(last_col - 1)
        cell = summary.cell(row=row, column=last_col, value=f"=SUM({cls}{row}:{cle}{row})")
        cell.number_format = MONEY_SIGNED_FMT if signed else MONEY_FMT
        cell.font = Font(bold=True)
        cell.border = BORDER
        return row + 1

    def _write_subtotal_row(row, label, start, end):
        summary.cell(row=row, column=1, value=label).font = TOTAL_FONT
        summary.cell(row=row, column=1).fill = TOTAL_FILL
        summary.cell(row=row, column=1).border = BORDER
        empty_section = end < start
        for i in range(2, len(headers) + 1):
            c = get_column_letter(i)
            value = 0 if empty_section else f"=SUM({c}{start}:{c}{end})"
            summary.cell(row=row, column=i, value=value)
            summary.cell(row=row, column=i).number_format = MONEY_FMT
            summary.cell(row=row, column=i).font = TOTAL_FONT
            summary.cell(row=row, column=i).fill = TOTAL_FILL
            summary.cell(row=row, column=i).border = BORDER
        return row + 1

    # ENTRADAS (Income)
    row = _write_section_header(row, "ENTRADAS (Income)", SECTION_FILL_INC)
    inc_start = row
    ordered_inc = [c for c in PERSONAL_INCOME_ORDER if c in inc_totals and c not in capital_cats]
    extras = [c for c in sorted(inc_totals) if c not in ordered_inc and c not in capital_cats]
    for cat in ordered_inc + extras:
        row = _write_data_row(row, cat, inc_totals)
    inc_end = row - 1
    inc_subtotal_row = row
    row = _write_subtotal_row(row, "TOTAL ENTRADAS", inc_start, inc_end)
    row += 1

    # SAÍDAS FIXAS
    row = _write_section_header(row, "SA\u00cdDAS FIXAS (Fixed Costs)", SECTION_FILL_EXP)
    fixed_start = row
    fixed_present = sorted([c for c in exp_totals if c in PERSONAL_FIXED and c not in capital_cats])
    for cat in fixed_present:
        row = _write_data_row(row, cat, exp_totals)
    fixed_end = row - 1
    fixed_subtotal_row = row
    row = _write_subtotal_row(row, "TOTAL FIXO", fixed_start, fixed_end)
    row += 1

    # SAÍDAS VARIÁVEIS
    row = _write_section_header(row, "SA\u00cdDAS VARI\u00c1VEIS (Variable Costs)", SECTION_FILL_EXP)
    var_start = row
    var_present = sorted([
        c for c in exp_totals
        if c not in PERSONAL_FIXED and c not in PERSONAL_SUPERFLUO and c not in capital_cats
    ])
    for cat in var_present:
        row = _write_data_row(row, cat, exp_totals)
    var_end = row - 1
    var_subtotal_row = row
    row = _write_subtotal_row(row, "TOTAL VARI\u00c1VEL", var_start, var_end)
    row += 1

    # SUPÉRFLUO
    row = _write_section_header(row, "SUP\u00c9RFLUO (Discretionary)", SECTION_FILL_EXP)
    sup_start = row
    sup_present = sorted([c for c in exp_totals if c in PERSONAL_SUPERFLUO and c not in capital_cats])
    for cat in sup_present:
        row = _write_data_row(row, cat, exp_totals)
    sup_end = row - 1
    sup_subtotal_row = row
    row = _write_subtotal_row(row, "TOTAL SUP\u00c9RFLUO", sup_start, sup_end)
    row += 1

    # SALDO
    summary.cell(row=row, column=1, value="SALDO (Entradas - Sa\u00eddas)").font = Font(bold=True, size=12)
    summary.cell(row=row, column=1).fill = NET_FILL
    summary.cell(row=row, column=1).border = BORDER
    for i in range(2, len(headers) + 1):
        c = get_column_letter(i)
        summary.cell(
            row=row, column=i,
            value=f"={c}{inc_subtotal_row}-({c}{fixed_subtotal_row}+{c}{var_subtotal_row}+{c}{sup_subtotal_row})"
        )
        summary.cell(row=row, column=i).number_format = MONEY_SIGNED_FMT
        summary.cell(row=row, column=i).font = Font(bold=True, size=12)
        summary.cell(row=row, column=i).fill = NET_FILL
        summary.cell(row=row, column=i).border = BORDER
    row += 2

    # CAPITAL / NON-OPERATING (e.g. Credit Card Payments — excluded to avoid double counting)
    if capital_cats:
        any_capital_data = any(
            cat in inc_totals or cat in exp_totals for cat in capital_cats
        )
        if any_capital_data:
            row = _write_section_header(row, "CAPITAL / NON-OPERATING (informational only)", CAPITAL_FILL)
            cap_start = row
            for cat in sorted(capital_cats):
                if cat in inc_totals:
                    row = _write_data_row(row, cat + " (IN)", inc_totals)
                if cat in exp_totals:
                    # Show as a positive informational figure (not netted into SALDO)
                    fake_dict = {cat + " (OUT)": exp_totals[cat]}
                    row = _write_data_row(row, cat + " (OUT)", fake_dict)
            cap_end = row - 1
            row = _write_subtotal_row(row, "NET CAPITAL (informational)", cap_start, cap_end)

    summary.column_dimensions['A'].width = 36
    for i in range(2, len(headers) + 1):
        summary.column_dimensions[get_column_letter(i)].width = 13
    summary.freeze_panes = "B5"


def _add_notes_personal(wb):
    notes = wb.create_sheet(title="Notes & Methodology")
    lines = [
        ("Personal Statement — Categorized Summary", Font(bold=True, size=14)),
        ("Generated by the Kaizen Statement Categorizer", Font(italic=True, size=10)),
        ("", None),
        ("STRUCTURE", Font(bold=True, size=12)),
        ("  \u2022 ENTRADAS = income (Kaizen payments, refunds, rentals, etc.)", None),
        ("  \u2022 SA\u00cdDAS FIXAS = recurring monthly costs (mortgage, utilities, insurance, family transfers)", None),
        ("  \u2022 SA\u00cdDAS VARI\u00c1VEIS = variable spending (groceries, gas, medical, education, etc.)", None),
        ("  \u2022 SUP\u00c9RFLUO = discretionary/non-essential (cinema, travel, gifts, extra clothing)", None),
        ("  \u2022 CAPITAL / NON-OPERATING = shown informationally, not counted in SALDO. Currently used for", None),
        ("      CREDIT CARD PAYMENT — money paying down a credit card. This is excluded because the", None),
        ("      matching outflow is normally already captured as a checking-account expense (e.g. a", None),
        ("      'Payment To Chase Card' transaction) — counting the credit card statement's payment", None),
        ("      line too would double it. The card's actual PURCHASES are still counted normally.", None),
        ("", None),
        ("PERSONAL ACCOUNT TRANSFER MAPPINGS", Font(bold=True, size=12)),
        ("  \u2022 Online Transfer To Chk ...0875  \u2192  LAURA", None),
        ("  \u2022 Online Transfer To Chk ...3589  \u2192  LUCAS", None),
        ("  \u2022 Online Transfer To Chk ...7957  \u2192  PAI", None),
        ("", None),
        ("For editing rules or categories, use the dashboard's Rules tab.", Font(italic=True, size=10, color="666666")),
    ]
    for r, (text, font) in enumerate(lines, 1):
        cell = notes.cell(row=r, column=1, value=text)
        if font:
            cell.font = font
    notes.column_dimensions['A'].width = 100


def build_personal_excel(months_data, rules):
    """Build the personal categorized workbook. Returns bytes."""
    wb = Workbook()
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    months_data = sorted(months_data, key=lambda m: _sorted_period_key(m[0]))
    capital_cats = set(rules.get("capital_categories", []))

    for period, txs in months_data:
        _add_month_sheet(wb, period, txs, capital_cats)

    _build_summary_personal(wb, months_data, rules)
    _add_notes_personal(wb)
    _add_all_transactions_sheet(wb, months_data, capital_cats)
    _add_review_sheet(wb, months_data)

    desired = ["Summary", "Notes & Methodology", "All Transactions"] + [m[0][:31] for m in months_data]
    if "Review" in wb.sheetnames:
        desired.append("Review")
    wb._sheets = [wb[name] for name in desired if name in wb.sheetnames]

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
