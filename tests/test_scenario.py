from copy import deepcopy
from dataclasses import replace
from datetime import timedelta
from decimal import Decimal as D
import json
from pathlib import Path
import unittest

from scenario import Terms, calculate

ROOT = Path(__file__).resolve().parents[1]
BASE = json.loads((ROOT / "mock_data.json").read_text(), parse_float=D)
GL = {"ar": D("4386034.85"), "inventory": D("2701130.70"), "revolver": D("3000000")}
EMPTY_ADJUSTMENTS = Terms(unapplied=0, shrink=0, reserve=0, loan=0, letters=0,
                          concentration=1, ar_rate=1, inventory_rate=1)


def customer(cid, country="USA", kind="Commercial", insured="No", contra=0):
    return [cid, cid, country, kind, insured, contra, "test"]


def invoice(ref, cid, days, amount):
    return {"invoice": ref, "cust": cid, "date": (Terms().as_of - timedelta(days=days)).isoformat(),
            "amount": amount}


def inventory(ref, category="Raw Materials", location="Main Warehouse", days=0):
    return {"sku": ref, "cat": category, "loc": location,
            "qty": 2, "cost": 25, "last_move": (Terms().as_of - timedelta(days=days)).isoformat()}


class ScenarioTests(unittest.TestCase):
    def test_documented_fixture_exact(self):
        r = calculate(BASE)
        # Independently published certificate totals, rounded to the nearest dollar.
        for key, expected in {
            "gross_ar": 4421735, "gross_inventory": 2691801, "eligible_ar": 2931133,
            "eligible_inventory": 1728017, "ar_availability": 2491463,
            "inventory_availability": 864009, "borrowing_base": 3280472,
            "excess_availability": 130472,
        }.items():
            with self.subTest(key=key):
                self.assertEqual(round(r[key]), expected)

    def test_fixture_conservation(self):
        r = calculate(BASE)
        self.assertEqual(r["gross_ar"], r["eligible_ar"] + sum(r["ar_exclusions"].values()))
        self.assertEqual(r["gross_inventory"], r["eligible_inventory"] + sum(r["inventory_exclusions"].values()))

    def test_default_gl_is_unverified(self):
        self.assertIsNone(calculate(BASE)["gl_reconciliation"])

    def test_gl_reconciles(self):
        check = calculate(BASE, gl=GL)["gl_reconciliation"]
        self.assertTrue(check["reconciled"])
        self.assertEqual(set(check["differences"].values()), {D(0)})

    def test_loan_stress_and_gl_exception(self):
        result = calculate(BASE, replace(Terms(), loan=3200000), GL)
        self.assertEqual(round(result["excess_availability"]), -69528)
        self.assertEqual(result["status"], "OVERADVANCE")
        self.assertFalse(result["gl_reconciliation"]["reconciled"])
        self.assertEqual(result["gl_reconciliation"]["differences"]["revolver"], -200000)

    def test_equal_cross_age_threshold_and_exclusion_precedence(self):
        rows = {"customers": [customer("A", country="Mexico"), customer("B")],
                "invoices": [invoice("1", "A", 91, 100), invoice("2", "A", 90, 100),
                             invoice("3", "B", 90, 100)], "inventory": []}
        r = calculate(rows, EMPTY_ADJUSTMENTS)
        self.assertEqual(r["ar_exclusions"]["over_age"], 100)
        self.assertEqual(r["ar_exclusions"]["cross_age"], 100)
        self.assertEqual(r["eligible_ar"], 100)
        self.assertNotIn("foreign", r["ar_exclusions"])

    def test_concentration_single_pass_after_contra(self):
        rows = {"customers": [customer("A", contra=20), customer("B")],
                "invoices": [invoice("1", "A", 30, 80), invoice("2", "B", 30, 40)], "inventory": []}
        r = calculate(rows, replace(EMPTY_ADJUSTMENTS, concentration=D("0.5")))
        self.assertEqual(r["ar_exclusions"]["contra"], 20)
        self.assertEqual(r["ar_exclusions"]["concentration"], 10)
        self.assertEqual(r["eligible_ar"], 90)

    def test_inventory_boundary_and_precedence(self):
        rows = {"customers": [], "invoices": [],
                "inventory": [inventory("1", "Work in Process", "In-Transit", 181),
                              inventory("2", days=180), inventory("3", days=181)]}
        r = calculate(rows, EMPTY_ADJUSTMENTS)
        self.assertEqual(r["inventory_exclusions"]["wip"], 50)
        self.assertEqual(r["inventory_exclusions"]["slow_moving"], 50)
        self.assertEqual(r["eligible_inventory"], 50)
        self.assertNotIn("in_transit", r["inventory_exclusions"])

    def test_facility_and_inventory_caps(self):
        r = calculate(BASE, replace(Terms(), inventory_limit=100, facility_limit=1000))
        self.assertEqual(r["inventory_availability"], 100)
        self.assertEqual(r["maximum_borrowing"], 1000)

    def test_invalid_terms(self):
        for key, value in [("ar_rate", 1.01), ("concentration", -1), ("loan", "NaN"),
                           ("ar_days", 90.5), ("inventory_rate", "Infinity")]:
            with self.subTest(key=key), self.assertRaises(ValueError):
                replace(Terms(), **{key: value})

    def test_duplicate_foreign_reference_and_future_dates(self):
        for kind in ("duplicate", "missing_customer", "future"):
            data = deepcopy(BASE)
            if kind == "duplicate":
                data["invoices"].append(data["invoices"][0])
            elif kind == "missing_customer":
                data["invoices"][0]["cust"] = "UNKNOWN"
            else:
                data["invoices"][0]["date"] = "2026-12-01"
            with self.subTest(kind=kind), self.assertRaises(ValueError):
                calculate(data)

    def test_adjustments_cannot_create_negative_eligible_collateral(self):
        with self.assertRaisesRegex(ValueError, "adjustments exceed"):
            calculate(BASE, replace(Terms(), unapplied=10000000))


if __name__ == "__main__":
    unittest.main()
