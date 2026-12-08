"""Recalculate Mortgage_Calculator.xlsx with a formula engine and compare it to a
Python reference implementation, across several scenarios.

Run:  python verify_sheet.py
"""

import math
import sys
import tempfile
from datetime import date
from pathlib import Path

import formulas
from openpyxl import load_workbook

import build_sheet as bs

TOL = 0.01  # one paisa/cent


# ---------------------------------------------------------------- reference
def emi_for(principal, annual_rate, months):
    if months <= 0 or principal <= 0:
        return 0.0
    r = annual_rate / 1200
    if r == 0:
        return principal / months
    f = (1 + r) ** months
    return principal * r * f / (f - 1)


def months_to_repay(principal, annual_rate, emi):
    r = annual_rate / 1200
    if r == 0:
        return math.ceil(principal / emi - 1e-9)
    if emi <= principal * r:
        return 10**6
    return math.ceil(-math.log(1 - r * principal / emi) / math.log(1 + r) - 1e-9)


def reference(amount, rate, years, mode=bs.MODE_EMI, threshold=1000.0, extra=0.0,
              overpayments=None, rate_changes=None, term_changes=None):
    overpayments, rate_changes, term_changes = overpayments or {}, rate_changes or {}, term_changes or {}
    end = years * 12
    balance = float(amount)
    emi = emi_for(balance, rate, end)
    rows = []
    for month in range(1, bs.MAX_MONTHS + 1):
        new_rate = rate_changes.get(month, rate)
        if month in term_changes:
            end = month + term_changes[month] - 1
            rate = new_rate
            emi = emi_for(balance, rate, max(1, end - month + 1))
        elif new_rate != rate:
            remaining = (max(1, end - month + 1) if mode == bs.MODE_EMI
                         else months_to_repay(balance, rate, emi))
            rate = new_rate
            emi = emi_for(balance, rate, remaining)
        interest = balance * rate / 1200
        principal = min(emi - interest, balance)
        balance -= principal
        paid_extra = min(overpayments.get(month, 0.0) + extra, balance)
        balance -= paid_extra
        rows.append(dict(rate=rate, emi=principal + interest, principal=principal,
                         interest=interest, extra=paid_extra, closing=max(balance, 0.0)))
        if balance <= 0.005:
            break
        if mode == bs.MODE_EMI and paid_extra > threshold:
            emi = emi_for(balance, rate, max(1, end - month))
    return rows


# ---------------------------------------------------------------- scenarios
SCENARIOS = {
    "plain loan": dict(amount=5_000_000, rate=8.5, years=20),
    "overpayment at threshold (no EMI change)": dict(
        amount=5_000_000, rate=8.5, years=20, overpayments={12: 1000}),
    "overpayment above threshold": dict(
        amount=5_000_000, rate=8.5, years=20, overpayments={6: 200_000, 30: 800, 50: 300_000}),
    "rate change": dict(amount=5_000_000, rate=8.5, years=20, rate_changes={25: 9.5, 100: 7.25}),
    "reduce tenure + overpayment + rate change": dict(
        amount=5_000_000, rate=8.5, years=20, mode=bs.MODE_TENURE,
        overpayments={12: 500_000}, rate_changes={30: 7.5}),
    "term change: 20-year loan, 10 years left -> finish in 5": dict(
        amount=3_000_000, rate=9.0, years=20, term_changes={121: 60}),
    "term change extends the loan": dict(
        amount=3_000_000, rate=9.0, years=10, term_changes={24: 180}),
    "everything together": dict(
        amount=4_200_000, rate=8.1, years=25, extra=2500,
        overpayments={3: 50_000, 40: 900, 77: 150_000}, rate_changes={13: 8.6, 90: 7.9},
        term_changes={60: 120}),
    "zero interest": dict(amount=1_200_000, rate=0.0, years=5, overpayments={10: 100_000}),
}


def write_scenario(path: Path, s: dict) -> None:
    wb = load_workbook(bs.OUTPUT)
    ws = wb[bs.LOAN_TAB]
    ws["B7"], ws["B8"], ws["B9"] = s["amount"], s["rate"], s["years"]
    ws["B12"] = s.get("mode", bs.MODE_EMI)
    ws["B13"], ws["B14"] = s.get("threshold", 1000), s.get("extra", 0)
    for col, key in (("D", "rate_changes"), ("E", "term_changes"), ("F", "overpayments")):
        for month, value in s.get(key, {}).items():
            ws[f"{col}{bs.START + month}"] = value
    wb.save(path)


def evaluate(path: Path) -> dict:
    model = formulas.ExcelModel().loads(str(path)).finish()
    solution = model.calculate()
    prefix = f"'[{path.name}]{bs.LOAN_TAB.upper()}'!"
    values = {}
    for key, ranges in solution.items():
        if key.startswith(prefix):
            values[key[len(prefix):]] = ranges.value[0][0]
    return values


def num(v):
    return float(v) if v not in ("", None) and not isinstance(v, str) else v


def check(name: str, s: dict, cells: dict) -> list[str]:
    errors = []
    ref = reference(**s)
    for i, row in enumerate(ref, start=1):
        r = bs.START + i
        for col, key in (("G", "rate"), ("I", "emi"), ("J", "principal"), ("K", "interest"),
                         ("L", "extra"), ("M", "closing")):
            got = num(cells.get(f"{col}{r}"))
            if not isinstance(got, float) or abs(got - row[key]) > TOL:
                errors.append(f"month {i} {key}: sheet={got!r} reference={row[key]:.4f}")
                break
        if len(errors) > 5:
            break
    # The row after the last month must be blank (schedule length follows the loan).
    after = cells.get(f"A{bs.START + len(ref) + 1}")
    if after not in ("", None) and len(ref) < bs.MAX_MONTHS:
        errors.append(f"row after month {len(ref)} should be blank, got {after!r}")
    months = num(cells.get("B17"))
    if months != len(ref):
        errors.append(f"months to repay: sheet={months} reference={len(ref)}")
    total_interest = sum(x["interest"] for x in ref)
    if abs(num(cells.get("G6")) - total_interest) > TOL:
        errors.append(f"total interest: sheet={cells.get('G6')} reference={total_interest:.2f}")
    base = reference(s["amount"], s["rate"], s["years"], rate_changes=s.get("rate_changes"),
                     term_changes=s.get("term_changes"), threshold=0)
    base_interest = sum(x["interest"] for x in base)
    if abs(num(cells.get("G8")) - base_interest) > TOL:
        errors.append(f"interest without overpayments: sheet={cells.get('G8')} ref={base_interest:.2f}")
    # Where you are today
    first = date(date.today().year - 1, date.today().month, 1)
    paid = sum(1 for i in range(len(ref)) if add_months(first, i) <= date.today())
    if num(cells.get("B18")) != paid:
        errors.append(f"EMIs paid: sheet={cells.get('B18')} reference={paid}")
    interest_paid = sum(x["interest"] for x in ref[:paid])
    if abs(num(cells.get("D16")) - interest_paid) > TOL:
        errors.append(f"interest paid so far: sheet={cells.get('D16')} ref={interest_paid:.2f}")
    outstanding = ref[paid - 1]["closing"] if paid else s["amount"]
    if abs(num(cells.get("G18")) - outstanding) > TOL:
        errors.append(f"outstanding: sheet={cells.get('G18')} reference={outstanding:.2f}")
    return errors


def add_months(d: date, n: int) -> date:
    y, m = divmod(d.month - 1 + n, 12)
    return date(d.year + y, m + 1, d.day)


def check_reference_matches_app() -> None:
    """The reference (without term changes) must equal the app's tested mortgage.py."""
    sys.path.insert(0, str(Path(__file__).parent.parent / "mortgage-calculator"))
    try:
        import mortgage
    except ImportError:
        print("(app's mortgage.py not found next to this folder - skipped cross-check)")
        return
    for name, s in SCENARIOS.items():
        if s.get("term_changes"):
            continue
        mode = mortgage.REDUCE_EMI if s.get("mode", bs.MODE_EMI) == bs.MODE_EMI else mortgage.REDUCE_TENURE
        app = mortgage.build_schedule(s["amount"], s["rate"], s["years"], s.get("overpayments"),
                                      s.get("extra", 0), mode, s.get("rate_changes"),
                                      s.get("threshold", 1000)).schedule
        ref = reference(**s)
        assert len(app) == len(ref), name
        for i, row in enumerate(ref):
            assert abs(app["EMI"][i] - row["emi"]) < 1e-6, (name, i)
            assert abs(app["Closing Balance"][i] - row["closing"]) < 1e-6, (name, i)
    print("✓ reference implementation matches the app's mortgage.py")


def main() -> int:
    check_reference_matches_app()
    failures = 0
    with tempfile.TemporaryDirectory() as tmp:
        for name, s in SCENARIOS.items():
            path = Path(tmp) / "scenario.xlsx"
            write_scenario(path, s)
            errors = check(name, s, evaluate(path))
            months = len(reference(**s))
            if errors:
                failures += 1
                print(f"✗ {name}")
                for e in errors:
                    print(f"    {e}")
            else:
                print(f"✓ {name}  ({months} months)")
    print("ALL SCENARIOS MATCH" if not failures else f"{failures} scenario(s) failed")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
