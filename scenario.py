"""Independent, read-only scenario calculator for the fictional borrowing base.

Uses Decimal and the documented single-pass concentration convention, not Excel
formulas. It does not modify the workbook or certify a real loan facility.
"""
from argparse import ArgumentParser
from collections import defaultdict
from dataclasses import dataclass, replace
from datetime import date
from decimal import Decimal, InvalidOperation
import json
from pathlib import Path

D = Decimal
ZERO = D(0)


def number(value, field):
    try:
        result = D(str(value))
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"{field} must be numeric") from exc
    if not result.is_finite() or result < ZERO:
        raise ValueError(f"{field} must be finite and nonnegative")
    return result


@dataclass(frozen=True)
class Terms:
    as_of: date = date(2026, 11, 30)
    ar_days: int = 90
    cross_age: Decimal = D("0.50")
    concentration: Decimal = D("0.25")
    ar_rate: Decimal = D("0.85")
    inventory_rate: Decimal = D("0.50")
    inventory_limit: Decimal = D("1000000")
    inventory_days: int = 180
    facility_limit: Decimal = D("6000000")
    reserve: Decimal = D("75000")
    loan: Decimal = D("3000000")
    letters: Decimal = D("150000")
    unapplied: Decimal = D("42500")
    shrink: Decimal = D("9420")
    credit_memo: Decimal = D("6800")
    freight: Decimal = D("18750")
    tolerance: Decimal = D("1")

    def __post_init__(self):
        for key in ("cross_age", "concentration", "ar_rate", "inventory_rate"):
            value = number(getattr(self, key), key)
            object.__setattr__(self, key, value)
            if value > 1:
                raise ValueError(f"{key} must be between 0 and 1")
        for key in ("ar_days", "inventory_days"):
            n = number(getattr(self, key), key)
            if n != n.to_integral_value():
                raise ValueError(f"{key} must be a whole number")
            object.__setattr__(self, key, int(n))
        for key in ("inventory_limit", "facility_limit", "reserve", "loan", "letters",
                    "unapplied", "shrink", "credit_memo", "freight", "tolerance"):
            object.__setattr__(self, key, number(getattr(self, key), key))


def unique(rows, key):
    ids = [row[key] for row in rows]
    if len(ids) != len(set(ids)):
        raise ValueError(f"duplicate {key}")


def age(as_of, raw, field):
    result = (as_of - date.fromisoformat(raw)).days
    if result < 0:
        raise ValueError(f"{field} occurs after reporting date")
    return result


def calculate(data, terms=Terms(), gl=None):
    """Compute certificate amounts and optional independent GL tie-outs.

    Rates and cutoffs match the README. If adjustments exceed eligible collateral,
    report an invalid case instead of presenting a negative collateral advance.
    The caller provides GL balances separately; missing GL remains unverified.
    """
    customers = {row[0]: row for row in data["customers"]}
    if len(customers) != len(data["customers"]):
        raise ValueError("duplicate customer ID")
    unique(data["invoices"], "invoice")
    unique(data["inventory"], "sku")
    invoices = defaultdict(list)
    for row in data["invoices"]:
        if row["cust"] not in customers:
            raise ValueError("invoice references unknown customer")
        invoices[row["cust"]].append((age(terms.as_of, row["date"], "invoice date"),
                                      number(row["amount"], "invoice amount")))
    ar_exclusions = defaultdict(lambda: ZERO)
    gross_ar = ZERO
    post_contra = {}
    for cid, (_, _, country, kind, insured, contra, _) in customers.items():
        rows = invoices[cid]
        total = sum((amount for _, amount in rows), ZERO)
        gross_ar += total
        overdue = sum((amount for days, amount in rows if days > terms.ar_days), ZERO)
        cross_aged = total > 0 and overdue / total >= terms.cross_age
        eligible = ZERO
        for days, amount in rows:
            reason = ("over_age" if days > terms.ar_days else
                      "cross_age" if cross_aged else
                      "foreign" if country != "USA" and insured != "Yes" else
                      "affiliate" if kind == "Affiliate" else
                      "government" if kind == "Government" else None)
            if reason:
                ar_exclusions[reason] += amount
            else:
                eligible += amount
        offset = min(number(contra, "contra"), eligible)
        ar_exclusions["contra"] += offset
        post_contra[cid] = eligible - offset
    pool = sum(post_contra.values(), ZERO)
    ar_exclusions["concentration"] = sum(
        (max(ZERO, amount - terms.concentration * pool) for amount in post_contra.values()), ZERO)
    ar_exclusions["unapplied"] = terms.unapplied
    eligible_ar = gross_ar - sum(ar_exclusions.values(), ZERO)

    inventory_exclusions = defaultdict(lambda: ZERO)
    gross_inventory = ZERO
    for row in data["inventory"]:
        amount = number(row["qty"], "quantity") * number(row["cost"], "unit cost")
        days = age(terms.as_of, row["last_move"], "movement date")
        gross_inventory += amount
        reason = ("wip" if row["cat"] == "Work in Process" else
                  "consigned" if row["loc"] == "Consignment (customer site)" else
                  "in_transit" if row["loc"] == "In-Transit" else
                  "slow_moving" if days > terms.inventory_days else None)
        if reason:
            inventory_exclusions[reason] += amount
    inventory_exclusions["shrink"] = terms.shrink
    eligible_inventory = gross_inventory - sum(inventory_exclusions.values(), ZERO)
    if min(eligible_ar, eligible_inventory) < ZERO:
        raise ValueError("adjustments exceed eligible collateral; investigate before calculating availability")
    ar_availability = eligible_ar * terms.ar_rate
    inventory_availability = min(eligible_inventory * terms.inventory_rate, terms.inventory_limit)
    borrowing_base = ar_availability + inventory_availability - terms.reserve
    max_borrowing = min(borrowing_base, terms.facility_limit)
    excess = max_borrowing - terms.loan - terms.letters
    checks = None
    if gl is not None:
        differences = {
            "ar": number(gl["ar"], "GL AR") - (gross_ar - terms.unapplied + terms.credit_memo),
            "inventory": number(gl["inventory"], "GL inventory") - (gross_inventory + terms.freight - terms.shrink),
            "revolver": number(gl["revolver"], "GL revolver") - terms.loan,
        }
        checks = {"differences": differences, "reconciled": all(abs(v) <= terms.tolerance for v in differences.values())}
    return {
        "gross_ar": gross_ar, "ar_exclusions": dict(ar_exclusions), "eligible_ar": eligible_ar,
        "ar_availability": ar_availability, "gross_inventory": gross_inventory,
        "inventory_exclusions": dict(inventory_exclusions), "eligible_inventory": eligible_inventory,
        "inventory_availability": inventory_availability, "borrowing_base": borrowing_base,
        "maximum_borrowing": max_borrowing, "excess_availability": excess,
        "status": "OVERADVANCE" if excess < ZERO else "Within borrowing base",
        "gl_reconciliation": checks,
    }


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("--data", type=Path, default=Path(__file__).with_name("mock_data.json"))
    parser.add_argument("--loan", type=D, help="Illustrative outstanding loan")
    parser.add_argument("--concentration", type=D, help="Single-pass cap, as fraction (e.g. 0.35)")
    parser.add_argument("--ar-rate", type=D, help="AR advance rate, as fraction")
    parser.add_argument("--inventory-rate", type=D, help="Inventory advance rate, as fraction")
    parser.add_argument("--gl", type=Path, help="Optional JSON with independent ar, inventory, revolver balances")
    args = parser.parse_args()
    changes = {key: getattr(args, key) for key in ("loan", "concentration", "ar_rate", "inventory_rate")
               if getattr(args, key) is not None}
    try:
        terms = replace(Terms(), **changes)
        data = json.loads(args.data.read_text(), parse_float=D)
        gl = json.loads(args.gl.read_text(), parse_float=D) if args.gl else None
        result = calculate(data, terms, gl)
        base = calculate(data)
        result["change_in_excess_vs_default"] = result["excess_availability"] - base["excess_availability"]
        print(json.dumps(result, default=str, indent=2))
    except (ValueError, KeyError, TypeError, OSError) as exc:
        parser.error(str(exc))


if __name__ == "__main__":
    main()
