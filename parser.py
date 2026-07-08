"""
Chase statement PDF parser.
Handles three layouts:
  1. Business Complete Checking (separate DEPOSITS/ATM/ELECTRONIC/FEES/CHECKS/OTHER sections)
  2. Personal Total Checking, unified ledger ("TRANSACTION DETAIL" with running balance)
  3. Chase credit card statements ("ACCOUNT ACTIVITY" -> PAYMENTS AND OTHER CREDITS / PURCHASE)

Usage:
    txs, period_label, warnings = parse_statement_pdf(path, year=2025)
"""
import re
import subprocess
from datetime import datetime


def _parse_amount(s):
    s = s.strip().replace("$", "").replace(",", "")
    if not s:
        return 0.0
    neg = s.startswith("-")
    if neg:
        s = s[1:]
    try:
        val = float(s)
        return -val if neg else val
    except ValueError:
        return 0.0


def _clean_extracted_text(text):
    """
    Strip hidden structural marker tags (e.g. '*start*transaction detail',
    '*end*deposits and additions') that some Chase PDFs embed as invisible
    text objects. These occasionally land at the exact same coordinates as
    the first real line of the next page, gluing onto it and corrupting
    the date match for that transaction. Stripping them is safe since they
    carry no transaction data of their own.
    """
    return re.sub(r"\*\s*(start|end)\s*\*[a-z0-9 ]*", "", text, flags=re.IGNORECASE)


def _extract_summary_totals(text):
    """
    Pull the bank's own stated totals from the CHECKING SUMMARY box
    (Deposits and Additions, ATM & Debit Card Withdrawals, Electronic
    Withdrawals, Fees, Checks Paid, Other Withdrawals — whichever appear).
    Used as a cross-check for checking-account statements.
    """
    patterns = {
        "deposits": r"Deposits and Additions\s+([\d,]+\.\d{2})",
        "atm_debit": r"ATM\s*&\s*Debit Card Withdrawals\s+-?([\d,]+\.\d{2})",
        "electronic": r"Electronic Withdrawals\s+-?([\d,]+\.\d{2})",
        "fees": r"^\s*Fees\s+-?([\d,]+\.\d{2})",
        "checks_paid": r"Checks Paid\s+-?([\d,]+\.\d{2})",
        "other_withdrawals": r"Other Withdrawals\s+-?([\d,]+\.\d{2})",
    }
    totals = {}
    for key, pat in patterns.items():
        m = re.search(pat, text, re.IGNORECASE | re.MULTILINE)
        if m:
            totals[key] = _parse_amount(m.group(1))
    return totals


# ==============================================================
# Credit card statement support
# ==============================================================

def is_credit_card_statement(text):
    """
    Chase credit card statements have a completely different layout from
    checking account statements: no running balance, a single 'ACCOUNT
    ACTIVITY' section split into 'PAYMENTS AND OTHER CREDITS' and
    'PURCHASE' subsections, and an 'Opening/Closing Date' line instead of
    the checking statement's 'Month DD, YYYY through...' header.
    """
    return bool(
        re.search(r"ACCOUNT ACTIVITY", text, re.IGNORECASE)
        and re.search(r"PAYMENTS AND OTHER CREDITS", text, re.IGNORECASE)
        and re.search(r"Opening/Closing Date", text, re.IGNORECASE)
    )


def _detect_credit_card_period(text):
    """Credit card statements show 'Opening/Closing Date  MM/DD/YY - MM/DD/YY'."""
    m = re.search(r"Opening/Closing Date\s+(\d{2}/\d{2}/\d{2})\s*-\s*(\d{2}/\d{2}/\d{2})", text)
    if not m:
        return None
    start_str, end_str = m.groups()
    start_mm, start_dd, start_yy = start_str.split("/")
    end_mm, end_dd, end_yy = end_str.split("/")
    start_year = 2000 + int(start_yy)
    end_year = 2000 + int(end_yy)
    month_names = ["January", "February", "March", "April", "May", "June", "July",
                   "August", "September", "October", "November", "December"]
    return {
        "start_year": start_year, "start_month": int(start_mm), "start_day": int(start_dd),
        "end_year": end_year, "end_month": int(end_mm), "end_day": int(end_dd),
        "label": f"{month_names[int(end_mm) - 1]} {end_year}",
    }


def _extract_credit_card_summary_totals(text):
    """Cross-check totals from the ACCOUNT SUMMARY box (Purchases, Payment/Credits)."""
    totals = {}
    m = re.search(r"Purchases\s+\+?\$?([\d,]+\.\d{2})", text)
    if m:
        totals["purchases"] = _parse_amount(m.group(1))
    m = re.search(r"Payment,?\s*Credits\s+-?\$?([\d,]+\.\d{2})", text)
    if m:
        totals["payments"] = _parse_amount(m.group(1))
    return totals


def _parse_credit_card_activity(text):
    """
    Parse the ACCOUNT ACTIVITY section of a Chase credit card statement.

    'PAYMENTS AND OTHER CREDITS' — money paying down the card. Tagged
    section='credit_card_payment' so the categorizer can treat them
    specially (excluded from spending totals by default, since the
    outflow is normally already captured as an expense on the checking
    account statement — counting it again here would double it).

    'PURCHASE' — real spending, tagged section='credit_card_purchase' and
    categorized normally like any other expense.

    Continuation lines with no leading date and no trailing dollar amount
    (e.g. flight itinerary segments under a Delta charge) are skipped —
    they carry no transaction data of their own.
    """
    lines = text.split("\n")
    section = None
    results = []
    line_re = re.compile(r"^\s*(\d{2}/\d{2})\s+(.*?)\s+(-?[\d,]+\.\d{2})\s*$")

    for line in lines:
        stripped = line.strip()
        if re.match(r"^PAYMENTS AND OTHER CREDITS\s*$", stripped, re.IGNORECASE):
            section = "payments"
            continue
        if re.match(r"^PURCHASE\s*$", stripped, re.IGNORECASE):
            section = "purchase"
            continue
        if re.match(
            r"^(CASH ADVANCES?|BALANCE TRANSFERS?|FEES CHARGED|INTEREST CHARGED|"
            r"\d{4}\s+Totals Year-to-Date|Total fees charged|Total interest charged|"
            r"INTEREST CHARGES)",
            stripped, re.IGNORECASE,
        ):
            section = None
            continue
        if not section:
            continue
        m = line_re.match(line)
        if not m:
            continue  # continuation/itinerary line, or blank — skip
        date_str, desc, amt_str = m.groups()
        amt = abs(_parse_amount(amt_str))
        results.append({
            "date_str": date_str,
            "description": desc.strip(),
            "amount": amt,
            "type": "expense",
            "section": "credit_card_payment" if section == "payments" else "credit_card_purchase",
        })
    return results


def _parse_credit_card_pdf(text, year_hint=None):
    """Full parse path for a Chase credit card statement. Returns (txs, period_label, warnings)."""
    period = _detect_credit_card_period(text)
    if period:
        stmt_year = period["end_year"]
        stmt_start_year = period["start_year"]
        stmt_start_month = period["start_month"]
        period_label = period["label"]
    else:
        stmt_year = year_hint or datetime.now().year
        stmt_start_year = stmt_year
        stmt_start_month = 1
        period_label = f"Statement {stmt_year}"

    txs = _parse_credit_card_activity(text)

    for tx in txs:
        try:
            mm, dd = tx["date_str"].split("/")
            mm_int, dd_int = int(mm), int(dd)
            if stmt_start_year != stmt_year and mm_int == stmt_start_month:
                tx["date"] = datetime(stmt_start_year, mm_int, dd_int).date()
            else:
                tx["date"] = datetime(stmt_year, mm_int, dd_int).date()
        except Exception:
            tx["date"] = None

    txs = [tx for tx in txs if tx["amount"] > 0 and tx["description"]]

    warnings = []
    summary_totals = _extract_credit_card_summary_totals(text)
    if summary_totals:
        parsed_purchases = sum(t["amount"] for t in txs if t["section"] == "credit_card_purchase")
        parsed_payments = sum(t["amount"] for t in txs if t["section"] == "credit_card_payment")
        if "purchases" in summary_totals and abs(parsed_purchases - summary_totals["purchases"]) > 0.02:
            warnings.append(
                f"Parsed purchases (${parsed_purchases:,.2f}) don't match the statement's "
                f"'Purchases' total (${summary_totals['purchases']:,.2f}). Check the Review tab."
            )
        if "payments" in summary_totals and abs(parsed_payments - summary_totals["payments"]) > 0.02:
            warnings.append(
                f"Parsed payments (${parsed_payments:,.2f}) don't match the statement's "
                f"'Payment, Credits' total (${summary_totals['payments']:,.2f}). Check the Review tab."
            )

    return txs, period_label, warnings


# ==============================================================
# Checking account statement support
# ==============================================================

def _detect_period(text):
    """Find the statement period from the header. Returns dict or None."""
    m = re.search(
        r"(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{1,2}),?\s+(\d{4})\s*through\s*"
        r"(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{1,2}),?\s+(\d{4})",
        text, re.IGNORECASE,
    )
    if not m:
        return None
    start_mo, start_day, start_yr, end_mo, end_day, end_yr = m.groups()
    month_map = {mn: i for i, mn in enumerate(
        ["January", "February", "March", "April", "May", "June", "July",
         "August", "September", "October", "November", "December"], start=1)}
    start_mo_num = month_map[start_mo.title()]
    end_mo_num = month_map[end_mo.title()]
    return {
        "start_year": int(start_yr),
        "start_month": start_mo_num,
        "start_day": int(start_day),
        "end_year": int(end_yr),
        "end_month": end_mo_num,
        "end_day": int(end_day),
        "label": f"{end_mo.title()} {end_yr}",
    }


def _section_header_pattern(label_pattern):
    return re.compile(rf"^\s*{label_pattern}\s*(\(continued\))?\s*$", re.IGNORECASE)


SECTION_STARTS = {
    "deposits": _section_header_pattern(r"DEPOSITS AND ADDITIONS"),
    "atm_debit": _section_header_pattern(r"ATM\s*&\s*DEBIT CARD WITHDRAWALS"),
    "electronic": _section_header_pattern(r"ELECTRONIC WITHDRAWALS"),
    "fees": _section_header_pattern(r"FEES"),
    "checks_paid": _section_header_pattern(r"CHECKS PAID"),
    "other_withdrawals": _section_header_pattern(r"OTHER WITHDRAWALS"),
    "transaction_detail": _section_header_pattern(r"TRANSACTION DETAIL"),
}
SECTION_ENDS = re.compile(
    r"^\s*(ATM\s*&\s*DEBIT CARD SUMMARY|DAILY ENDING BALANCE|CHECKING SUMMARY|HOW TO AVOID|"
    r"IN CASE OF ERRORS|TOTAL DEPOSITS|TOTAL ATM|TOTAL ELECTRONIC|TOTAL FEES|TOTAL CHECKS|"
    r"TOTAL OTHER|YOU WERE NOT CHARGED|Page \d+ of)",
    re.IGNORECASE,
)

DATE_AMT_LINE = re.compile(r"^\s*(\d{2}/\d{2})\s+(.*?)\s+\$?([\d,]+\.\d{2})\s*$")
DATE_ONLY_LINE = re.compile(r"^\s*(\d{2}/\d{2})\s+(.+)$")
CHECK_LINE = re.compile(r"^\s*(\d+)\s+\S+.*?(\d{2}/\d{2})\s+\$?([\d,]+\.\d{2})\s*$")


def _parse_section_lines(lines, section_name):
    results = []
    current = None
    for raw in lines:
        line = raw.rstrip()
        if not line.strip():
            continue
        m = DATE_AMT_LINE.match(line)
        if m:
            if current:
                results.append(current)
            date_str, desc, amt = m.groups()
            current = {
                "date_str": date_str, "description": desc.strip(),
                "amount": _parse_amount(amt), "section": section_name,
            }
            continue
        m2 = DATE_ONLY_LINE.match(line)
        if m2:
            if current:
                results.append(current)
            date_str, desc = m2.groups()
            amt_match = re.search(r"\$?([\d,]+\.\d{2})\s*$", desc)
            if amt_match:
                amt = amt_match.group(1)
                desc = desc[:amt_match.start()].strip()
                current = {
                    "date_str": date_str, "description": desc,
                    "amount": _parse_amount(amt), "section": section_name,
                }
            else:
                current = {
                    "date_str": date_str, "description": desc.strip(),
                    "amount": 0.0, "section": section_name,
                }
            continue
        if current is not None:
            amt_match = re.search(r"\$?([\d,]+\.\d{2})\s*$", line)
            if amt_match and current["amount"] == 0.0:
                amt = amt_match.group(1)
                rest = line[:amt_match.start()].strip()
                if rest:
                    current["description"] += " " + rest
                current["amount"] = _parse_amount(amt)
            else:
                current["description"] += " " + line.strip()
    if current:
        results.append(current)
    return results


def _parse_checks_paid(lines):
    results = []
    for raw in lines:
        line = raw.rstrip()
        m = CHECK_LINE.match(line)
        if m:
            check_no, date_str, amt = m.groups()
            results.append({
                "date_str": date_str, "description": f"Check #{check_no}",
                "amount": _parse_amount(amt), "section": "checks_paid",
            })
    return results


def _parse_transaction_detail(lines):
    """
    Parse the unified-ledger 'TRANSACTION DETAIL' format used by some Chase
    Total Checking statements. Each row is:
        MM/DD   DESCRIPTION ......  AMOUNT   BALANCE
    where AMOUNT is signed (negative for withdrawals, positive for deposits)
    and BALANCE is the running balance after that transaction.
    """
    two_num_re = re.compile(
        r"^\s*(\d{2}/\d{2})\s+(.*?)\s+(-?\$?[\d,]+\.\d{2})\s+\$?([\d,]+\.\d{2})\s*$"
    )
    one_num_re = re.compile(
        r"^\s*(\d{2}/\d{2})\s+(.*?)\s+(-?\$?[\d,]+\.\d{2})\s*$"
    )
    trailing_two_nums_only_re = re.compile(
        r"^\s*(-?\$?[\d,]+\.\d{2})\s+\$?([\d,]+\.\d{2})\s*$"
    )

    results = []
    current = None

    for raw in lines:
        line = raw.rstrip()
        if not line.strip():
            continue
        if re.search(r"beginning balance", line, re.IGNORECASE):
            continue
        if re.search(r"ending balance", line, re.IGNORECASE):
            continue
        if re.match(r"^\s*DATE\s+DESCRIPTION\s+AMOUNT\s+BALANCE\s*$", line, re.IGNORECASE):
            continue

        m2 = two_num_re.match(line)
        if m2:
            if current:
                results.append(current)
            date_str, desc, amt, bal = m2.groups()
            amt_val = _parse_amount(amt)
            current = {
                "date_str": date_str, "description": desc.strip(),
                "amount": abs(amt_val),
                "type": "income" if amt_val > 0 else "expense",
                "section": "transaction_detail",
            }
            continue

        m1 = one_num_re.match(line)
        if m1:
            if current:
                results.append(current)
            date_str, desc, amt = m1.groups()
            amt_val = _parse_amount(amt)
            current = {
                "date_str": date_str, "description": desc.strip(),
                "amount": abs(amt_val),
                "type": "income" if amt_val > 0 else "expense",
                "section": "transaction_detail",
            }
            continue

        m3 = trailing_two_nums_only_re.match(line)
        if m3 and current is not None and current["amount"] == 0:
            amt, bal = m3.groups()
            amt_val = _parse_amount(amt)
            current["amount"] = abs(amt_val)
            current["type"] = "income" if amt_val > 0 else "expense"
            continue

        if current is not None:
            current["description"] += " " + line.strip()

    if current:
        results.append(current)
    return results


def _extract_text(pdf_path):
    """
    Extract text from PDF, preserving column layout as much as possible.
    Tries pdftotext (poppler) first — best quality.
    Falls back to a word-position reconstruction using pdfplumber, which
    is far more reliable than pdfplumber's default extract_text() (which
    frequently glues adjacent columns together with no space).
    """
    try:
        result = subprocess.run(
            ["pdftotext", "-layout", pdf_path, "-"],
            capture_output=True, text=True, timeout=60,
        )
        if result.returncode == 0 and result.stdout.strip():
            return result.stdout
    except (FileNotFoundError, subprocess.TimeoutExpired):
        pass

    try:
        return _reconstruct_text_pdfplumber(pdf_path)
    except ImportError:
        pass

    try:
        from pypdf import PdfReader
        reader = PdfReader(pdf_path)
        return "\n".join(p.extract_text() or "" for p in reader.pages)
    except ImportError:
        raise RuntimeError(
            "No PDF extraction method available. Install poppler-utils (pdftotext), "
            "or ensure pdfplumber/pypdf are installed."
        )


def _reconstruct_text_pdfplumber(pdf_path):
    """
    Rebuild line-oriented text from pdfplumber word bounding boxes.
    Groups words into rows by their vertical position, then inserts
    spacing proportional to the horizontal gap between words.
    """
    import pdfplumber

    all_lines = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
            if not words:
                continue
            char_widths = [(w["x1"] - w["x0"]) / max(len(w["text"]), 1) for w in words]
            avg_char_width = (sum(char_widths) / len(char_widths)) if char_widths else 4.5
            space_width = max(avg_char_width * 0.9, 2.0)

            rows = {}
            for w in words:
                key = round(w["top"] / 2.5)
                rows.setdefault(key, []).append(w)

            for key in sorted(rows.keys()):
                row_words = sorted(rows[key], key=lambda w: w["x0"])
                parts = []
                prev_x1 = None
                for w in row_words:
                    if prev_x1 is not None:
                        gap = w["x0"] - prev_x1
                        n_spaces = max(1, round(gap / space_width))
                        parts.append(" " * min(n_spaces, 20))
                    parts.append(w["text"])
                    prev_x1 = w["x1"]
                all_lines.append("".join(parts))
    return "\n".join(all_lines)


def parse_statement_pdf(pdf_path, year=None):
    """
    Parse a Chase checking OR credit card statement PDF.
    Returns: (transactions[], period_label, warnings[])
      Each transaction: {date_str, date, description, amount, section, type}
      period_label: e.g., "June 2025" (used as the sheet name)
      warnings: list of strings — non-empty if parsed totals don't match
                the statement's own declared summary totals.
    """
    text = _extract_text(pdf_path)
    text = _clean_extracted_text(text)

    if is_credit_card_statement(text):
        return _parse_credit_card_pdf(text, year)

    lines = text.split("\n")

    period = _detect_period(text)
    if period:
        stmt_year = period["end_year"]
        stmt_start_month = period["start_month"]
        stmt_end_month = period["end_month"]
        stmt_start_year = period["start_year"]
        period_label = period["label"]
    else:
        stmt_year = year or datetime.now().year
        stmt_start_month = 1
        stmt_end_month = 12
        stmt_start_year = stmt_year
        period_label = f"Statement {stmt_year}"

    sections = {name: [] for name in SECTION_STARTS.keys()}
    current = None
    for line in lines:
        matched_start = False
        for name, pat in SECTION_STARTS.items():
            if pat.match(line):
                current = name
                matched_start = True
                break
        if matched_start:
            continue
        if SECTION_ENDS.match(line):
            current = None
            continue
        if current:
            sections[current].append(line)

    all_tx = []
    for tx in _parse_section_lines(sections["deposits"], "deposits"):
        tx["type"] = "income"
        all_tx.append(tx)
    for sec_name in ["atm_debit", "electronic", "fees", "other_withdrawals"]:
        for tx in _parse_section_lines(sections[sec_name], sec_name):
            tx["type"] = "expense"
            all_tx.append(tx)
    for tx in _parse_checks_paid(sections["checks_paid"]):
        tx["type"] = "expense"
        all_tx.append(tx)
    for tx in _parse_transaction_detail(sections["transaction_detail"]):
        all_tx.append(tx)

    for tx in all_tx:
        try:
            mm, dd = tx["date_str"].split("/")
            mm_int = int(mm)
            dd_int = int(dd)
            if stmt_start_year != stmt_year:
                if mm_int == stmt_start_month:
                    tx["date"] = datetime(stmt_start_year, mm_int, dd_int).date()
                else:
                    tx["date"] = datetime(stmt_year, mm_int, dd_int).date()
            else:
                tx["date"] = datetime(stmt_year, mm_int, dd_int).date()
        except Exception:
            tx["date"] = None

    all_tx = [tx for tx in all_tx if tx["amount"] > 0 and tx["description"]]

    warnings = []
    summary_totals = _extract_summary_totals(text)
    if summary_totals:
        parsed_deposits = sum(tx["amount"] for tx in all_tx if tx["type"] == "income")
        parsed_withdrawals = sum(tx["amount"] for tx in all_tx if tx["type"] == "expense")
        expected_withdrawals = sum(
            summary_totals.get(k, 0) for k in
            ["atm_debit", "electronic", "fees", "checks_paid", "other_withdrawals"]
        )
        if "deposits" in summary_totals and abs(parsed_deposits - summary_totals["deposits"]) > 0.02:
            warnings.append(
                f"Parsed income (${parsed_deposits:,.2f}) doesn't match the statement's "
                f"'Deposits and Additions' total (${summary_totals['deposits']:,.2f}). "
                f"Some transactions may have been missed — check the Review tab."
            )
        if expected_withdrawals and abs(parsed_withdrawals - expected_withdrawals) > 0.02:
            warnings.append(
                f"Parsed expenses (${parsed_withdrawals:,.2f}) don't match the statement's "
                f"withdrawal totals (${expected_withdrawals:,.2f}). "
                f"Some transactions may have been missed — check the Review tab."
            )

    return all_tx, period_label, warnings
