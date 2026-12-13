"""Test validators: đối chiếu chéo, compliance và gợi ý phương tiện."""

import datetime
import unittest

import pandas as pd

from validators import check_compliance, reconcile_documents, suggest_vehicle


class TestReconciliation(unittest.TestCase):
    def setUp(self):
        self.hcx = pd.DataFrame({
            "ASN": ["1000001"],
            "PO#": ["123456"],
            "CTN": [10],
            "PCS": [100],
            "CBM": [1.0],
            "GW_KG": [100.0],
            "NW_KG": [90.0],
        })
        self.bgc = pd.DataFrame({
            "ASN": ["1000001", "2000002"],
            "Buyer PO#": ["123456", "999999"],
            "ctns": [10, 5],
            "ASN qty": [100, 50],
            "cbm": [1.0, 2.0],
            "kgs": [100.0, 50.0],
        })

    def test_summary_scopes_missing_docs_to_operational_asns(self):
        result = reconcile_documents(self.hcx, self.bgc)
        self.assertEqual(result.summary["total_asn"], 2)
        self.assertEqual(result.summary["in_scope_asn"], 1)
        self.assertEqual(result.summary["ok"], 1)
        self.assertEqual(result.summary["mismatch"], 0)
        self.assertEqual(result.summary["missing"], 1)
        self.assertEqual(result.summary["book_gop_only"], 0)
        self.assertEqual(result.errors, [])

        missing = result.missing_docs
        row_bgc_only = missing[missing["asn"] == "2000002"].iloc[0]
        self.assertFalse(bool(row_bgc_only["in_scope"]))
        self.assertTrue(bool(row_bgc_only["has_book_gop"]))

    def test_detects_cbm_mismatch_beyond_tolerance(self):
        self.bgc.loc[0, "cbm"] = 1.1
        result = reconcile_documents(self.hcx, self.bgc)
        self.assertEqual(result.summary["mismatch"], 1)
        self.assertEqual(result.summary["ok"], 0)
        self.assertIn("CBM", set(result.mismatches["field"]))
        rows = result.mismatches[result.mismatches["asn"] == "1000001"].iloc[0]
        self.assertAlmostEqual(abs(rows["delta"]), 0.1, places=4)

    def test_cbm_within_tolerance_is_not_mismatch(self):
        self.bgc.loc[0, "cbm"] = 1.015
        result = reconcile_documents(self.hcx, self.bgc)
        self.assertEqual(result.summary["mismatch"], 0)

    def test_empty_input_returns_default_result(self):
        result = reconcile_documents(pd.DataFrame(), self.bgc)
        self.assertEqual(result.summary["total_asn"], 0)
        self.assertEqual(result.errors, [])


class TestCompliance(unittest.TestCase):
    def test_green_light_only_for_upcoming_non_exported_orders(self):
        today = datetime.date(2026, 11, 2)
        df = pd.DataFrame({
            "ASN": ["A1", "A2", "A3", "A4"],
            "Cargo loading date": [today + datetime.timedelta(days=5)] * 4,
            "Green light": ["", "Y", "", ""],
            "Exported": ["N", "N", "Y", "N"],
            "ETD": [None, None, None, None],
        })
        df.loc[3, "Cargo loading date"] = today + datetime.timedelta(days=30)

        alerts = check_compliance(df, today=today, lookahead_days=14, lookback_days=3)
        critical = [a for a in alerts if a.level == "CRITICAL"]
        self.assertEqual(len(critical), 1)
        self.assertEqual(critical[0].asn, "A1")

    def test_exported_order_is_skipped(self):
        today = datetime.date(2026, 11, 2)
        df = pd.DataFrame({
            "ASN": ["A3"],
            "Cargo loading date": [today + datetime.timedelta(days=5)],
            "Green light": [""],
            "Exported": ["Y"],
        })
        alerts = check_compliance(df, today=today)
        self.assertFalse(any(a.level == "CRITICAL" for a in alerts))


class TestVehicleSuggestion(unittest.TestCase):
    def test_smallest_fitting_vehicle(self):
        suggestion = suggest_vehicle(30.0, 12000.0)
        self.assertEqual(suggestion.vehicle_type, "Xe 15T")
        self.assertFalse(suggestion.is_overloaded)

    def test_high_usage_warning_threshold_is_95_percent(self):
        below = suggest_vehicle(61.0, 10000.0)  # 91% CBM
        self.assertEqual(below.vehicle_type, "40'HC")
        self.assertEqual(below.warnings, [])

        above = suggest_vehicle(64.0, 10000.0)  # 95.5% CBM
        self.assertTrue(any("CBM usage cao" in w for w in above.warnings))

    def test_overload_suggests_multiple_trips(self):
        suggestion = suggest_vehicle(100.0, 30000.0)
        self.assertTrue(suggestion.is_overloaded)
        self.assertTrue(any("chia thành" in w for w in suggestion.warnings))


if __name__ == "__main__":
    unittest.main()
