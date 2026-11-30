"""Contractual amortisation projection for the Portfolio / IR curves Excel template.

Usage:
    pip install openpyxl
    python loan_amortisation.py "My portfolio.xlsm"

The input workbook is read only, and output is written to a NEW .xlsx file.
See accompanying README_amortisation.md for assumptions and conventions.
"""
from __future__ import annotations

import argparse
from bisect import bisect_right
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from itertools import islice
from calendar import monthrange
from pathlib import Path
from typing import Optional

# The installed openpyxl package is required only for Excel input/output.
# The loan calculation functions use the Python standard library.

CUTOFF_CELL = "B5"
OUTPUT_NAME_CELL = "B6"
DATA_FIRST_ROW = 13
DAY_COUNT = "30E/360"  # used for stubs and optional strict calendar-date mode
# Default: regular payment periods use annual rate / payments-per-year.
# 30E/360 remains the fallback for irregular stubs and event-date segmentation.
ANNUITY_BASIS_DEFAULT = "periodic"
STRICT_CURVE_HORIZON = True
TOLERANCE = 0.02  # final principal-reconciliation tolerance in currency units

# Fixed column map from the supplied screenshots; edit letters if your workbook differs.
COL = {
    "portfolio_id": "B", "loan_id": "C", "balance": "D",
    "origination_date": "F", "maturity_date": "G",
    "balloon_amount": "H", "balloon_date": "I",
    "repayment_type": "J", "principal_frequency": "K",
    "interest_frequency": "L", "current_interest_rate": "M",
    "current_reference_index": "N", "current_margin": "O",
    "next_fixing_date": "P", "fixing_frequency_months": "Q",
    "switch_date": "R", "reset_interest_rate": "S",
    "reset_reference_index": "T", "reset_margin": "U",
    "principal_grace_end": "V", "interest_grace_end": "W",
    "capitalised_interest": "X",
}


def get_cell(row, field):
    from openpyxl.utils.cell import column_index_from_string
    i = column_index_from_string(COL[field]) - 1
    return row[i] if i < len(row) else None


def as_date(value, label="date") -> Optional[date]:
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (float, int)) and not isinstance(value, bool) and 10000 < value < 100000:
        # Excel date serial; useful when a workbook does not store a date format.
        return (datetime(1899, 12, 30) + timedelta(days=float(value))).date()
    if isinstance(value, str):
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                pass
    raise ValueError(f"Invalid {label}: {value!r}. Save the workbook with actual Excel dates.")


def number(value, label, default=None):
    if value is None or str(value).strip() == "":
        return default
    if isinstance(value, str):
        s = value.strip().replace(",", "")
        if s.endswith("%"):
            return float(s[:-1]) / 100
        return float(s)
    return float(value)


def annual_rate(value, label, default=None):
    r = number(value, label, default)
    if r is not None and not (-1.0 < r < 1.0):
        raise ValueError(f"{label} = {r!r}: rates must be Excel fractions (e.g. 2.45% stored as 0.0245).")
    return r


def norm(value):
    return "".join(ch.lower() for ch in str(value or "") if ch.isalnum())


def curve_key(index: str) -> str:
    """Match full Euribor labels to historical curve headers (Eur1m etc.).

    Portfolio may contain 'Euribor 1M', while IR curves may retain 'Eur1m'.
    This only normalises Euribor tenors; all other indices are unchanged.
    """
    key = norm(index)
    for tenor in ("1", "3", "6", "12"):
        if key in (f"eur{tenor}m", f"euribor{tenor}m",
                   f"euribor{tenor}month", f"euribor{tenor}months"):
            return f"eur{tenor}m"
    return key


def frequency_months(text, label) -> int:
    lookup = {
        "monthly": 1, "month": 1,
        "quarterly": 3, "quarter": 3,
        "semiannual": 6, "semiannually": 6, "semiannualy": 6,
        "halfyearly": 6, "biannual": 6, "biannually": 6,
        "annual": 12, "annually": 12, "yearly": 12,
    }
    result = lookup.get(norm(text))
    if result is None:
        raise ValueError(f"Unsupported {label}: {text!r}")
    return result


def repayment_type(text) -> str:
    mapping = {
        "linear": "Linear", "straightline": "Linear",
        "annuity": "Annuity", "annuitiy": "Annuity",
        "interestonly": "Interest Only", "io": "Interest Only", "bullet": "Interest Only",
    }
    result = mapping.get(norm(text))
    if result is None:
        raise ValueError(f"Unsupported repayment type: {text!r}; Brazilian is intentionally excluded")
    return result


def is_floating(ref) -> bool:
    return norm(ref) not in ("", "fixed", "fixedrate")


def shift_months(anchor: date, months: int) -> date:
    """Shift from ORIGINAL anchor to avoid 31-Jan -> 28-Feb -> 28-Mar drift."""
    month_i = anchor.year * 12 + (anchor.month - 1) + months
    y, m0 = divmod(month_i, 12)
    m = m0 + 1
    eom = anchor.day == monthrange(anchor.year, anchor.month)[1]
    day = monthrange(y, m)[1] if eom else min(anchor.day, monthrange(y, m)[1])
    return date(y, m, day)


def schedule_back_from_maturity(maturity: date, months: int, cutoff: date) -> list[date]:
    result = []
    k = 0
    while True:
        d = shift_months(maturity, -k * months)
        if d <= cutoff:
            break
        result.append(d)
        k += 1
        if k > 2000:
            raise ValueError("Abnormally long repayment schedule")
    return sorted(result)


def daycount_30e360(start: date, end: date) -> int:
    """European 30E/360, as confirmed for the portfolio."""
    if end < start:
        raise ValueError(f"Backwards interest interval {start} -> {end}")
    d1, d2 = min(30, start.day), min(30, end.day)
    return 360 * (end.year - start.year) + 30 * (end.month - start.month) + d2 - d1



def daycount_annuity_excel_ppmt(start: date, end: date, maturity: date) -> int:
    """Payment-anniversary day count matching annual rate / periods per year.

    Excel PPMT treats every month as 30/360. Strict 30E/360 instead treats
    February month-end literally (28/29), creating unequal annuity periods.
    For month-end or 29th/30th anchored repayment schedules, treat a clipped
    February schedule date as the nominal maturity-anniversary day (max 30).

    This is the default convention for all three loan amortisation types.
    Irregular stub dates and intermediate events use 30E/360-style fractions,
    with February scheduled payment anniversaries normalised to ensure full
    regular periods have annual rate / frequency.
    """
    if end < start:
        raise ValueError(f"Backwards interest interval {start} -> {end}")
    maturity_is_eom = maturity.day == monthrange(maturity.year, maturity.month)[1]
    nominal_day = 30 if maturity_is_eom else min(maturity.day, 30)

    def normalized_day(d: date) -> int:
        base = min(d.day, 30)
        # Feb payment date may have been clipped from nominal 29th/30th/EOM.
        if d.month == 2 and d.day == monthrange(d.year, 2)[1] and nominal_day > base:
            return nominal_day
        return base

    return (360 * (end.year - start.year) + 30 * (end.month - start.month)
            + normalized_day(end) - normalized_day(start))


def annuity_accrual_days(start: date, end: date, maturity: date, basis: str) -> int:
    if basis == "strict_30e360":
        return daycount_30e360(start, end)
    if basis in ("periodic", "excel_ppmt"):
        return daycount_annuity_excel_ppmt(start, end, maturity)
    raise ValueError(f"Unknown annuity basis: {basis!r}")


def month_end(d: date) -> date:
    return date(d.year, d.month, monthrange(d.year, d.month)[1])


@dataclass
class Loan:
    loan_id: str
    portfolio_id: str
    balance: float
    maturity: date
    amortisation: str
    principal_months: int
    interest_months: int
    current_rate: float
    current_ref: str
    current_margin: Optional[float] = None
    balloon_amount: float = 0.0
    balloon_date: Optional[date] = None
    next_fixing: Optional[date] = None
    fixing_months: Optional[int] = None
    switch_date: Optional[date] = None
    switch_rate: Optional[float] = None
    switch_ref: Optional[str] = None
    switch_margin: Optional[float] = None
    source_row: int = 0
    origination: Optional[date] = None


def effective_loan_cutoff(loan: Loan, portfolio_cutoff: date) -> date:
    """First date on which the loan may accrue interest or amortise."""
    return max(portfolio_cutoff, loan.origination) if loan.origination else portfolio_cutoff


class CurveBank:
    def __init__(self, data: dict[str, list[tuple[date, float]]]):
        self.data = {}
        for key, observations in data.items():
            ordered = sorted(observations)
            if not ordered:
                continue
            dates = [d for d, _ in ordered]
            if len(dates) != len(set(dates)):
                raise ValueError(f"Duplicate curve dates for {key}")
            self.data[curve_key(key)] = (dates, [r for _, r in ordered])

    def rate(self, index: str, as_of: date) -> float:
        key = curve_key(index)
        if key not in self.data:
            raise ValueError(f"Missing interest-rate curve for index {index!r} (available: {list(self.data)})")
        dates, values = self.data[key]
        i = bisect_right(dates, as_of) - 1
        if i < 0:
            raise ValueError(f"No {index} curve observation on or before {as_of}")
        if STRICT_CURVE_HORIZON and as_of > dates[-1]:
            raise ValueError(f"{index} curve ends on {dates[-1]}; cannot project fixing on {as_of}")
        return values[i]


def read_curves(ws) -> CurveBank:
    """Find the 'Payment Date' header automatically; rates are columns to its right."""
    header_row = header_date_col = None
    for row in islice(ws.iter_rows(values_only=True), 15):
        for col_idx, val in enumerate(row):
            if norm(val) == "paymentdate":
                header_date_col = col_idx
                header_row = row
                break
        if header_row is not None:
            break
    if header_row is None:
        raise ValueError("Could not find 'Payment Date' header in IR curves")
    labels = {
        j: str(value).strip() for j, value in enumerate(header_row)
        if j > header_date_col and value is not None and str(value).strip()
    }
    data = defaultdict(list)
    passed_header = False
    for row in ws.iter_rows(values_only=True):
        if not passed_header:
            if row == header_row:
                passed_header = True
            continue
        try:
            d = as_date(row[header_date_col])
        except ValueError:
            continue
        if d is None:
            continue
        for j, index in labels.items():
            if j >= len(row):
                continue
            val = row[j]
            if val is None or (isinstance(val, str) and norm(val) in ("na", "n a")):
                continue
            try:
                r = annual_rate(val, f"IR curves {index} / {d}")
            except (ValueError, TypeError):
                continue  # e.g. #N/A cells for unused IRPH / CustomIR columns
            if r is not None:
                data[index].append((d, r))
    if not data:
        raise ValueError("No usable curve observations found. Open/save workbook in Excel to cache formula results.")
    return CurveBank(dict(data))


def read_inputs(path: Path) -> tuple[date, str, list[Loan], CurveBank, list[str]]:
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb["Portfolio"]
        curves = read_curves(wb["IR curves"])
        cutoff = as_date(ws[CUTOFF_CELL].value, "Portfolio!B5")
        if cutoff is None:
            raise ValueError("Portfolio!B5 cut-off date is blank")
        file_name = str(ws[OUTPUT_NAME_CELL].value or "amortisation_output").strip()
        warnings = []
        loans = []
        for row_n, row in enumerate(ws.iter_rows(min_row=DATA_FIRST_ROW, values_only=True), DATA_FIRST_ROW):
            balance = number(get_cell(row, "balance"), f"row {row_n} balance")
            if balance is None or abs(balance) < 1e-10:
                continue
            ident = str(get_cell(row, "loan_id") or f"ROW_{row_n}")
            try:
                maturity = as_date(get_cell(row, "maturity_date"), "maturity")
                if maturity is None:
                    raise ValueError("Maturity date missing")
                origination = as_date(get_cell(row, "origination_date"), "origination date")
                loan_start = max(cutoff, origination) if origination else cutoff
                if maturity <= loan_start:
                    raise ValueError("Non-zero balance but maturity is on/before loan-specific projection start")
                if balance < 0:
                    raise ValueError("Negative current principal balance")
                ball = number(get_cell(row, "balloon_amount"), "balloon", 0.0)
                ball_date = as_date(get_cell(row, "balloon_date"), "balloon date")
                if ball < 0 or ball > balance:
                    raise ValueError("Balloon amount must be between zero and current principal balance")
                if ball > 0 and not ball_date:
                    raise ValueError("Positive balloon amount without repayment date")
                if ball > 0 and ball_date >= maturity:
                    raise ValueError("Balloon must be paid BEFORE maturity (per agreed convention)")
                if ball > 0 and ball_date <= loan_start:
                    if origination and origination > cutoff:
                        raise ValueError("Future-originating loan has balloon on/before its origination date")
                    warnings.append(f"{ident}: historical balloon ignored; current balance already post-cut-off")
                    ball = 0.0
                    ball_date = None

                for fld in ("principal_grace_end", "interest_grace_end"):
                    grace_end = as_date(get_cell(row, fld), fld)
                    if grace_end and grace_end > cutoff:
                        raise ValueError(f"Active {fld} is not supported in v1")
                cap = get_cell(row, "capitalised_interest")
                if cap not in (None, "", "No", "NO", "no", False, 0):
                    raise ValueError("Capitalised interest is not supported in v1")

                fix_months_raw = number(get_cell(row, "fixing_frequency_months"), "fixing months")
                if fix_months_raw is not None and (fix_months_raw <= 0 or int(fix_months_raw) != fix_months_raw):
                    raise ValueError("Fixing frequency must be a positive integer number of months")
                current_ref = str(get_cell(row, "current_reference_index") or "Fixed").strip()
                cur_margin = annual_rate(get_cell(row, "current_margin"), "current margin")
                next_fix = as_date(get_cell(row, "next_fixing_date"), "next fixing")
                sw_date = as_date(get_cell(row, "switch_date"), "switch date")
                sw_rate = annual_rate(get_cell(row, "reset_interest_rate"), "reset all-in rate")
                sw_ref_raw = get_cell(row, "reset_reference_index")
                sw_ref = str(sw_ref_raw).strip() if sw_ref_raw not in (None, "") else None
                sw_margin = annual_rate(get_cell(row, "reset_margin"), "reset margin")
                if sw_date and sw_date <= loan_start:
                    warnings.append(f"{ident}: switch date on/before loan start; assuming current rate reflects it")
                    sw_date = None
                if sw_date and sw_date >= maturity:
                    warnings.append(f"{ident}: switch at/after maturity ignored")
                    sw_date = None
                if is_floating(current_ref) and (fix_months_raw is None or next_fix is None):
                    raise ValueError("Floating loan needs Next fixing date (P) and reset frequency in months (Q)")
                if sw_date:
                    if sw_ref is None:
                        raise ValueError("Switch date is populated but Reset Reference Rate Index (T) is blank")
                    if not is_floating(sw_ref) and sw_rate is None:
                        raise ValueError("Switch into fixed rate requires Reset Interest Rate (S)")
                    if is_floating(sw_ref) and fix_months_raw is None:
                        raise ValueError("Switch into floating requires Reset frequency (Q)")
                    if is_floating(sw_ref) and sw_margin is None:
                        raise ValueError("Switch into floating requires Reset Margin (U), even if zero")
                if is_floating(current_ref) and cur_margin is None:
                    raise ValueError("Floating current rate requires Current Margin (O), even if zero")
                loans.append(Loan(
                    loan_id=ident,
                    portfolio_id=str(get_cell(row, "portfolio_id") or ""),
                    balance=balance, maturity=maturity,
                    amortisation=repayment_type(get_cell(row, "repayment_type")),
                    principal_months=frequency_months(get_cell(row, "principal_frequency"), "principal frequency"),
                    interest_months=frequency_months(get_cell(row, "interest_frequency"), "interest frequency"),
                    current_rate=annual_rate(get_cell(row, "current_interest_rate"), "current all-in rate"),
                    current_ref=current_ref, current_margin=cur_margin,
                    balloon_amount=ball, balloon_date=ball_date,
                    next_fixing=next_fix, fixing_months=int(fix_months_raw) if fix_months_raw else None,
                    switch_date=sw_date, switch_rate=sw_rate, switch_ref=sw_ref,
                    switch_margin=sw_margin, source_row=row_n,
                    origination=origination,
                ))
            except (ValueError, TypeError) as exc:
                raise ValueError(f"Portfolio!row {row_n}, loan {ident!r}: {exc}") from exc
        if not loans:
            raise ValueError("No loan balances found from row 13 in Portfolio")
        return cutoff, file_name, loans, curves, warnings
    finally:
        wb.close()


def annuity_installment(
    start: date, balance: float, principal_dates: list[date],
    balloon_date: Optional[date], balloon_amount: float,
    rate: float, interest_already_accrued: float,
    annuity_basis: str = ANNUITY_BASIS_DEFAULT,
    maturity: Optional[date] = None,
) -> float:
    """Solve for a level *principal-period debt-service amount* with an early balloon.

    At the default periodic basis, regular principal periods accrue at annual
    rate / payments-per-year. Irregular stubs use 30E/360-style fractions.
    Actual interest-pay dates may have a different payment frequency.
    """
    remaining = set(d for d in principal_dates if d > start)
    if not remaining:
        return 0.0
    dates = sorted(remaining | ({balloon_date} if balloon_date and balloon_date > start else set()))

    # Every cash-flow balance is affine in the unknown level installment:
    # balance_after = balance_if_installment_zero - payment_sensitivity * installment.
    # Tracking both coefficients analytically avoids subtracting two balances
    # near 1,000,000 (or 1,000,000,000) to estimate a tiny unit-payment change.
    base_balance = balance
    base_accrued = interest_already_accrued
    sensitivity_balance = 0.0
    sensitivity_accrued = 0.0
    prev = start
    for d in dates:
        days = annuity_accrual_days(prev, d, maturity or principal_dates[-1], annuity_basis)
        fraction = rate * days / 360.0
        base_accrued += base_balance * fraction
        sensitivity_accrued += sensitivity_balance * fraction
        if d in remaining:
            base_balance += base_accrued
            sensitivity_balance += sensitivity_accrued + 1.0
            base_accrued = 0.0
            sensitivity_accrued = 0.0
        if d == balloon_date:
            base_balance -= balloon_amount
        prev = d
    if sensitivity_balance <= 0:
        raise ValueError("Annuity calculation failed: zero or negative payment sensitivity")
    installment = base_balance / sensitivity_balance
    if installment <= 0:
        raise ValueError("Annuity calculation produced nonpositive payment")
    return installment


def fixing_dates(anchor: date, freq_months: int, cutoff: date, maturity: date, stop: Optional[date] = None):
    """Return future scheduled reset dates, preserving anchor day of month."""
    if freq_months <= 0:
        raise ValueError("Invalid fixing frequency")
    dates = []
    n = 0
    while True:
        d = shift_months(anchor, n * freq_months)
        if d >= maturity or (stop is not None and d >= stop):
            break
        if d > cutoff:
            dates.append(d)
        n += 1
        if n > 2000:
            raise ValueError("Too many fixing dates")
    return dates


def project_loan(loan: Loan, cutoff: date, curves: CurveBank, annuity_basis: str = ANNUITY_BASIS_DEFAULT):
    if loan.current_rate is None:
        raise ValueError(f"{loan.loan_id}: missing current all-in interest rate")
    loan_start = effective_loan_cutoff(loan, cutoff)
    if loan.maturity <= loan_start:
        raise ValueError(f"{loan.loan_id}: maturity on/before loan-specific projection start")
    principal_dates = schedule_back_from_maturity(loan.maturity, loan.principal_months, loan_start)
    interest_dates = schedule_back_from_maturity(loan.maturity, loan.interest_months, loan_start)
    pdates, idates = set(principal_dates), set(interest_dates)
    future_balloon = loan.balloon_amount if loan.balloon_date and loan.balloon_date > loan_start else 0.0
    balloon_date = loan.balloon_date if future_balloon else None
    if future_balloon > loan.balance:
        raise ValueError(f"{loan.loan_id}: future balloon greater than current balance")
    if loan.balloon_amount and loan.balloon_date and loan.balloon_date <= loan_start and loan.origination and loan.origination > cutoff:
        raise ValueError(f"{loan.loan_id}: balloon on/before future origination")

    # Dictionary of event date -> one or more economic actions.
    events = defaultdict(set)
    for d in principal_dates:
        events[d].add("principal")
    for d in interest_dates:
        events[d].add("interest")
    if balloon_date:
        events[balloon_date].add("balloon")
    if loan.switch_date:
        events[loan.switch_date].add("switch")
    if is_floating(loan.current_ref):
        for d in fixing_dates(loan.next_fixing, loan.fixing_months, loan_start, loan.maturity, loan.switch_date):
            events[d].add("fix_current")
    if loan.switch_date and is_floating(loan.switch_ref):
        following_switch = shift_months(loan.switch_date, loan.fixing_months)
        for d in fixing_dates(following_switch, loan.fixing_months, loan_start, loan.maturity):
            events[d].add("fix_switched")

    b = loan.balance
    current_rate = loan.current_rate
    ref_index = loan.current_ref
    margin = loan.current_margin
    interest_bucket = 0.0
    principal_period_interest = 0.0  # tracks accrual for annuity even when interest paid separately
    current_period_begin = loan_start
    interest_paid_total = 0.0
    principal_paid_total = 0.0
    records = []
    future_origination = bool(loan.origination and loan.origination > cutoff)
    if future_origination:
        # Funding is a principal balance *addition*, not a repayment.
        # It must be visible in the monthly roll-forward and loan-level audit.
        records.append({
            "portfolio_id": loan.portfolio_id, "loan_id": loan.loan_id,
            "date": loan.origination, "opening": 0.0,
            "originations": loan.balance,
            "regular_principal": 0.0, "balloon_principal": 0.0,
            "principal": 0.0, "interest": 0.0, "closing": loan.balance,
            "annual_rate_before": loan.current_rate,
            "annual_rate_after": loan.current_rate,
            "event": "origination",
        })

    regular_linear = (loan.balance - future_balloon) / len(principal_dates) if loan.amortisation == "Linear" else 0.0
    installment = (
        annuity_installment(loan_start, b, principal_dates, balloon_date, future_balloon, current_rate, 0.0, annuity_basis, loan.maturity)
        if loan.amortisation == "Annuity" else None
    )

    for d in sorted(events):
        flags = events[d]
        # Periodic interest applies to ALL amortisation types (annuity, linear, IO).
        # Full monthly intervals accrue at annual_rate/12, quarterly at /4, etc.
        # Event-date stubs retain fractional accrual, with clipped February
        # repayment anniversaries normalised to full regular periods.
        days = annuity_accrual_days(current_period_begin, d, loan.maturity, annuity_basis)
        accrual = b * current_rate * days / 360.0
        interest_bucket += accrual
        principal_period_interest += accrual
        rate_before = current_rate
        opening = b
        regular_principal = 0.0
        balloon_principal = 0.0
        interest_collection = 0.0

        # Scheduled annuity/linear principal dates are based on maturity.
        if "principal" in flags:
            if loan.amortisation == "Linear":
                regular_principal = regular_linear
            elif loan.amortisation == "Interest Only":
                regular_principal = b if d == loan.maturity else 0.0
            elif loan.amortisation == "Annuity":
                regular_principal = installment - principal_period_interest
                if regular_principal < -TOLERANCE:
                    raise ValueError(f"{loan.loan_id} {d}: negative amortisation; check input/reset assumptions")
                regular_principal = max(regular_principal, 0.0)
            if d == loan.maturity:
                # Tiny computational residual is corrected on final regular repayment.
                if abs(b - regular_principal) <= TOLERANCE:
                    regular_principal = b
                elif loan.amortisation == "Interest Only":
                    regular_principal = b
            if regular_principal > b + TOLERANCE:
                raise ValueError(f"{loan.loan_id} {d}: regular principal repayment exceeds outstanding")
            regular_principal = min(regular_principal, b)
            b -= regular_principal
            principal_period_interest = 0.0

        if "balloon" in flags:
            if future_balloon > b + TOLERANCE:
                raise ValueError(f"{loan.loan_id} {d}: balloon exceeds remaining balance")
            balloon_principal = min(b, future_balloon)
            b -= balloon_principal

        if "interest" in flags:
            interest_collection = interest_bucket
            interest_bucket = 0.0
            interest_paid_total += interest_collection

        principal_paid_total += regular_principal + balloon_principal

        # The new rate takes effect AFTER cash flows due on the reset date.
        changed = False
        if "switch" in flags:
            ref_index = loan.switch_ref
            margin = loan.switch_margin
            if is_floating(ref_index):
                current_rate = loan.switch_rate if loan.switch_rate is not None else curves.rate(ref_index, d) + margin
            else:
                current_rate = loan.switch_rate
            changed = True
        elif "fix_current" in flags or "fix_switched" in flags:
            if is_floating(ref_index):
                current_rate = curves.rate(ref_index, d) + margin
                changed = True

        if changed and loan.amortisation == "Annuity" and d < loan.maturity and b > TOLERANCE:
            installment = annuity_installment(
                d, b, principal_dates, balloon_date if balloon_date and balloon_date > d else None,
                future_balloon if balloon_date and balloon_date > d else 0.0,
                current_rate, principal_period_interest,
                annuity_basis, loan.maturity,
            )

        if abs(regular_principal) > 1e-12 or abs(balloon_principal) > 1e-12 or abs(interest_collection) > 1e-12 or changed:
            records.append({
                "portfolio_id": loan.portfolio_id, "loan_id": loan.loan_id,
                "date": d, "opening": opening,
                "originations": 0.0,
                "regular_principal": regular_principal, "balloon_principal": balloon_principal,
                "principal": regular_principal + balloon_principal,
                "interest": interest_collection, "closing": b,
                "annual_rate_before": rate_before, "annual_rate_after": current_rate,
                "event": ", ".join(sorted(flags)),
            })
        current_period_begin = d

    if abs(b) > TOLERANCE:
        raise ValueError(f"{loan.loan_id}: residual principal of {b:,.2f} at maturity")
    if abs(loan.balance - principal_paid_total) > TOLERANCE:
        raise ValueError(f"{loan.loan_id}: principal reconciliation error")
    if abs(interest_bucket) > TOLERANCE:
        raise ValueError(f"{loan.loan_id}: unpaid interest remaining at maturity")

    return records, {
        "portfolio_id": loan.portfolio_id, "loan_id": loan.loan_id,
        "source_row": loan.source_row, "amortisation": loan.amortisation,
        "origination_date": loan.origination, "projection_start": loan_start,
        "future_origination": loan.balance if future_origination else 0.0,
        "opening": loan.balance, "projected_principal": principal_paid_total,
        "regular_principal": principal_paid_total - future_balloon,
        "balloon_principal": future_balloon,
        "projected_interest": interest_paid_total,
        "final_outstanding": b,
        "difference": loan.balance - principal_paid_total,
        "status": "OK", 
    }


def aggregate_monthly(records: list[dict], cutoff: date, last_maturity: date, initial_balance: float):
    """Monthly outstanding roll-forward: opening + new originations - principal.

    initial_balance includes ONLY loans already originated by the global cut-off.
    Future-originating balances are recognised in their actual origination month.
    Cumulative principal % is based on total loan balances in the supplied pool.
    """
    buckets = defaultdict(lambda: {
        "originations": 0.0, "principal": 0.0, "regular": 0.0,
        "balloon": 0.0, "interest": 0.0,
    })
    for r in records:
        if r["date"] <= cutoff:
            raise ValueError(f"Cash-flow record must be after portfolio cut-off: {r['date']}")
        k = month_end(r["date"])
        buckets[k]["originations"] += r.get("originations", 0.0)
        buckets[k]["principal"] += r["principal"]
        buckets[k]["regular"] += r["regular_principal"]
        buckets[k]["balloon"] += r["balloon_principal"]
        buckets[k]["interest"] += r["interest"]

    future_originations = sum(r.get("originations", 0.0) for r in records)
    total_pool_balance = initial_balance + future_originations
    initial_eom = month_end(cutoff)
    # If the portfolio cut-off is mid-month, include cash flows in that stub month.
    has_stub_month = any(cutoff < r["date"] <= initial_eom for r in records)
    month_number = 0 if has_stub_month else 1
    opening = initial_balance
    cumulative_paid = 0.0
    output = []
    last = month_end(last_maturity)
    while True:
        current = month_end(shift_months(initial_eom, month_number))
        if current > last:
            break
        vals = buckets[current]
        principal = vals["principal"]
        originations = vals["originations"]
        closing = opening + originations - principal
        cumulative_paid += principal
        output.append({
            "period": month_number, "month_end": current,
            "opening": opening, "originations": originations,
            "regular": vals["regular"], "balloon": vals["balloon"],
            "principal": principal, "interest": vals["interest"],
            "total_cash": principal + vals["interest"],
            "closing": closing, "cumulative_principal": cumulative_paid,
            "cumulative_amortisation": cumulative_paid / total_pool_balance if total_pool_balance else 0.0,
        })
        opening = closing
        month_number += 1
    if abs(opening) > TOLERANCE:
        raise ValueError(f"Portfolio residual after aggregation: {opening:,.2f}")
    return output


def export_results(destination: Path, cutoff: date, results, records, validation, warnings, initial_balance, annuity_basis: str = ANNUITY_BASIS_DEFAULT):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, Reference

    wb = Workbook()
    ws = wb.active
    ws.title = "Monthly Portfolio"
    future_funding = sum(r.get("originations", 0.0) for r in records)
    ws.append(["Cut-off date", cutoff, "Opening at cut-off", initial_balance,
               "Future originations", future_funding,
               "Total loan balances", initial_balance + future_funding])
    ws.append([])
    monthly_headers = ["Period", "Month End", "Opening Balance", "New Originations", "Regular Principal", "Balloon Principal", "Total Principal", "Interest", "Total Cash Flow", "Closing Balance", "Cumulative Principal", "Cumulative Amortisation %"]
    ws.append(monthly_headers)
    keys = ["period", "month_end", "opening", "originations", "regular", "balloon", "principal", "interest", "total_cash", "closing", "cumulative_principal", "cumulative_amortisation"]
    for r in results:
        ws.append([r[k] for k in keys])
    for idx in range(4, ws.max_row + 1):
        for c in range(3, 12):
            ws.cell(idx, c).number_format = '#,##0.00;[Red](#,##0.00);-'
        ws.cell(idx, 2).number_format = "dd/mm/yyyy"
        ws.cell(idx, 12).number_format = "0.00%"
    ws["B1"].number_format = "dd/mm/yyyy"
    for cell_ref in ("D1", "F1", "H1"):
        ws[cell_ref].number_format = '#,##0.00;[Red](#,##0.00);-'
    ws.freeze_panes = "C4"
    ws.auto_filter.ref = f"A3:L{ws.max_row}"

    detail = wb.create_sheet("Loan Cash Flows")
    detail_headers = ["Portfolio ID", "Loan ID", "Cash Flow Date", "Opening Balance", "New Origination", "Scheduled Principal", "Balloon Principal", "Total Principal", "Interest Collected", "Closing Balance", "Annual Rate Before", "Annual Rate After", "Events"]
    detail.append(detail_headers)
    detail_keys = ["portfolio_id", "loan_id", "date", "opening", "originations", "regular_principal", "balloon_principal", "principal", "interest", "closing", "annual_rate_before", "annual_rate_after", "event"]
    for r in records:
        detail.append([r[k] for k in detail_keys])
    for row in detail.iter_rows(min_row=2):
        row[2].number_format = "dd/mm/yyyy"
        for c in range(3, 10):
            row[c].number_format = '#,##0.00;[Red](#,##0.00);-'
        row[10].number_format = "0.000%"
        row[11].number_format = "0.000%"
    detail.freeze_panes = "D2"
    detail.auto_filter.ref = f"A1:M{detail.max_row}"

    checks = wb.create_sheet("Loan Reconciliation")
    check_headers = ["Portfolio ID", "Loan ID", "Origination Date", "Projection Start", "Input Excel Row", "Amortisation", "Loan Principal", "Future Origination", "Projected Principal", "Regular Principal", "Balloon Principal", "Projected Interest", "Ending Balance", "Difference", "Status"]
    checks.append(check_headers)
    check_keys = ["portfolio_id", "loan_id", "origination_date", "projection_start", "source_row", "amortisation", "opening", "future_origination", "projected_principal", "regular_principal", "balloon_principal", "projected_interest", "final_outstanding", "difference", "status"]
    for r in validation:
        checks.append([r[k] for k in check_keys])
    for row in checks.iter_rows(min_row=2):
        for c in (2, 3):
            row[c].number_format = "dd/mm/yyyy"
        for c in range(6, 14):
            row[c].number_format = '#,##0.00;[Red](#,##0.00);-'
    checks.freeze_panes = "C2"
    checks.auto_filter.ref = f"A1:O{checks.max_row}"

    notes = wb.create_sheet("Assumptions & Warnings")
    for line in [
        "Version 6: Contractual schedule; support for future loan originations. No defaults, prepayments or recoveries.",
        "Repayment dates and interest payment dates are anchored backwards from maturity.",
        "Regular payment periods accrue using annual interest rate / payments per year (monthly /12, quarterly /4, semiannual /2, annual /1).",
        f"Interest accrual mode: {annuity_basis}. Periodic mode normalises February clipped due dates; irregular stubs use 30E/360-style fractions.",
        "Loan-specific projection start = later of Portfolio!B5 or Origination Date (Portfolio column F).",
        "Future-originating loans add their outstanding principal to the portfolio on origination; no interest/principal before that date.",
        "Monthly closing balance = opening balance + new originations - total principal repayments.",
        "Cumulative amortisation percentage is principal repaid / total loan balances across the supplied portfolio, including future originations.",
        "Interest starts accruing at loan-specific projection start; no unpaid accrued interest from before that date is included.",
        "Rate changes take effect after any payments on the fixing/switch date.",
        "Annuity = level principal-period debt-service; interest may have a different payment frequency.",
        "On floating resets, current all-in annual rate is projected as curve value + margin.",
        "Curve lookup: most recent available monthly curve date on/before the fixing date.",
        "Contractual switches support Fixed→Fixed, Fixed→Floating, Floating→Fixed and Floating→Floating.",
        "At all contractual switches, Reset Interest Rate (S) is the new initial all-in rate; for floating it may be blank and inferred from curve + reset margin.",
        "For switches into floating, subsequent fixings are currently anchored to the contractual switch date plus Reset Frequency (Q).",
        "Annuity is recalculated after every floating fixing and contractual rate switch.",
        "Balloon principal is paid in full on its dedicated date, before maturity.",
        "Brazilian repayment, principal/interest grace periods and capitalised interest are unsupported.",
        "For a given month, opening balance equals prior month's closing balance.",
    ]:
        notes.append([line])
    notes.append([])
    notes.append(["Warnings"])
    for warning in warnings:
        notes.append([warning])

    # Compact in-sheet profile chart, based on the monthly output.
    if len(results) > 0:
        chart = BarChart()
        chart.type = "col"
        chart.grouping = "stacked"
        chart.overlap = 100
        chart.title = "Monthly Principal and Interest Collections"
        chart.y_axis.title = "Cash flow"
        chart.x_axis.title = "Month"
        for c in (7, 8):
            chart.add_data(Reference(ws, min_col=c, min_row=3, max_row=ws.max_row), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=2, min_row=4, max_row=ws.max_row))
        chart.width = 22
        chart.height = 11
        ws.add_chart(chart, "M3")

    for sheet in wb:
        sheet.sheet_view.showGridLines = False
        header_row = 3 if sheet is ws else 1
        for cell in sheet[header_row]:
            if cell.value is not None:
                cell.fill = PatternFill(fill_type="solid", fgColor="006E4C")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(wrap_text=True, vertical="center")
        sheet.row_dimensions[header_row].height = 34
        for j in range(1, sheet.max_column + 1):
            col = get_column_letter(j)
            sheet.column_dimensions[col].width = 16 if sheet is ws else 19
        if sheet == notes:
            sheet.column_dimensions["A"].width = 112
        elif sheet == detail:
            sheet.column_dimensions["M"].width = 35
            sheet.column_dimensions["B"].width = 22
        elif sheet == checks:
            sheet.column_dimensions["B"].width = 22
        elif sheet == ws:
            sheet.column_dimensions["L"].width = 27
            for col in ("C", "E", "G"):
                sheet.column_dimensions[col].width = 22
            sheet.column_dimensions["A"].width = 12
            sheet.column_dimensions["B"].width = 17

    destination.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destination)


def choose_destination(input_path: Path, name: str) -> Path:
    file_name = Path(name.replace("\\", "/")).name.strip()
    if not file_name:
        file_name = "amortisation_output"
    if Path(file_name).suffix.lower() not in (".xlsx", ".xlsm"):
        file_name += ".xlsx"
    if file_name.lower().endswith(".xlsm"):
        file_name = file_name[:-5] + ".xlsx"  # output never contains macros
    dest = input_path.parent / file_name
    if dest.resolve() == input_path.resolve():
        dest = input_path.parent / f"{dest.stem}_projection.xlsx"
    return dest


def run(input_path: Path, output_override: Optional[Path] = None, annuity_basis: str = ANNUITY_BASIS_DEFAULT) -> Path:
    cutoff, name, loans, curves, warnings = read_inputs(input_path)
    records = []
    checks = []
    for i, loan in enumerate(loans, start=1):
        try:
            loan_records, reconciliation = project_loan(loan, cutoff, curves, annuity_basis=annuity_basis)
            records.extend(loan_records)
            checks.append(reconciliation)
        except Exception as exc:
            raise RuntimeError(f"Projection failed for {loan.loan_id} (input row {loan.source_row}): {exc}") from exc
        if i % 1000 == 0:
            print(f"Projected {i:,} / {len(loans):,} loans")
    records.sort(key=lambda r: (r["date"], r["portfolio_id"], r["loan_id"]))
    # Future pipeline loans must not inflate the outstanding portfolio at B5.
    initial = sum(loan.balance for loan in loans
                  if not loan.origination or loan.origination <= cutoff)
    monthly = aggregate_monthly(records, cutoff, max(loan.maturity for loan in loans), initial)
    dest = output_override or choose_destination(input_path, name)
    if dest.resolve() == input_path.resolve():
        raise ValueError("Refusing to overwrite source workbook")
    export_results(dest, cutoff, monthly, records, checks, warnings, initial, annuity_basis=annuity_basis)
    print(f"Projected {len(loans):,} loans, {len(records):,} loan events, {len(monthly):,} months")
    future_funding = sum(loan.balance for loan in loans
                         if loan.origination and loan.origination > cutoff)
    print(f"Opening principal at cut-off: {initial:,.2f}; future originations: {future_funding:,.2f}")
    print(f"Total projected principal: {sum(r['principal'] for r in records):,.2f}")
    print(f"Output file: {dest}")
    return dest


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="Original .xlsx or .xlsm workbook")
    parser.add_argument("--output", type=Path, help="Optional override of Portfolio!B6 output name")
    parser.add_argument("--interest-basis", "--annuity-basis", dest="annuity_basis",
                        choices=("periodic", "strict_30e360", "excel_ppmt"),
                        default=ANNUITY_BASIS_DEFAULT,
                        help="Periodic annual-rate/frequency (default); strict 30E/360 optional. excel_ppmt is an alias for periodic.")
    args = parser.parse_args()
    run(args.input, args.output, annuity_basis=args.annuity_basis)
