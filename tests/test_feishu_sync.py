"""Test Module 7: cross-fill, chat parser, pending filter và ghi Excel nhiều dòng."""

import io
import unittest

import pandas as pd
from openpyxl import Workbook, load_workbook

from feishu_sync import (
    apply_updates_to_shipping_note,
    auto_cross_fill,
    available_asn_update_fields,
    build_asn_update_status,
    build_rows_without_asn,
    extract_anchors,
    filter_pending_questions,
    parse_feishu_chat,
)


def make_gcl() -> pd.DataFrame:
    return pd.DataFrame({
        "ASN": ["7304070A", "7304070A", "7304071B"],
        "MPS#": ["MPS001", "MPS001", "MPS002"],
        "Buyer PO#": ["PO100", "PO100", "PO200"],
        "SONumber": ["", "", ""],
        "Cargo loading date": ["", "", ""],
        "NOTE - HBL": ["", "", ""],
        "HỆ thống book": ["", "", ""],
        "Inspection result": ["", "", ""],
        "Green light": ["", "", ""],
        "PIC": ["Chất", "Chất", "Nhâm"],
        "Exported": ["N", "N", "Y"],
    })


class TestAnchorsAndCrossFill(unittest.TestCase):
    def test_extract_anchors_keeps_all_rows_of_asn(self):
        anchors = extract_anchors(make_gcl())
        self.assertEqual(anchors["asn_to_row"]["7304070A"], 0)
        self.assertEqual(anchors["asn_to_rows"]["7304070A"], [0, 1])

    def test_cross_fill_updates_every_row_of_a_multi_row_asn(self):
        gcl = make_gcl()
        hcx = pd.DataFrame({
            "ASN": ["7304070A", "7304071B"],
            "SO": ["BX552022", "BX552023"],
            "CRD": ["05/11/2026", "06/11/2026"],
        })
        updated, changes = auto_cross_fill(gcl, hcx_df=hcx)

        # 2 dòng ASN 7304070A + 1 dòng 7304071B
        self.assertEqual(updated.loc[0, "SONumber"], "BX552022")
        self.assertEqual(updated.loc[1, "SONumber"], "BX552022")
        self.assertEqual(updated.loc[2, "SONumber"], "BX552023")
        self.assertEqual(updated.loc[0, "Cargo loading date"], "05/11/2026")
        self.assertEqual(updated.loc[1, "Cargo loading date"], "05/11/2026")
        self.assertEqual(len(changes), 6)

    def test_cross_fill_does_not_overwrite_existing_values(self):
        gcl = make_gcl()
        gcl.loc[0, "SONumber"] = "BX000001"
        hcx = pd.DataFrame({"ASN": ["7304070A"], "SO": ["BX552022"], "CRD": [""]})
        updated, _ = auto_cross_fill(gcl, hcx_df=hcx)
        self.assertEqual(updated.loc[0, "SONumber"], "BX000001")
        self.assertEqual(updated.loc[1, "SONumber"], "BX552022")


class TestAsnUpdateStatus(unittest.TestCase):
    def test_aggregates_multi_row_asn_and_lists_missing_fields(self):
        gcl = make_gcl()
        gcl.loc[0, "SONumber"] = "BX552022"
        gcl.loc[0, "Cargo loading date"] = "05/11/2026"
        gcl.loc[1, "Cargo loading date"] = "05/11/2026"
        gcl.loc[0, "Inspection result"] = "Pass"

        status, summary = build_asn_update_status(gcl)
        row = status.set_index("asn").loc["7304070A"]

        self.assertEqual(row["rows"], 2)
        self.assertEqual(row["missing_count"], 1)
        self.assertEqual(row["missing_fields"], "NOTE - HBL")
        self.assertIn("Inspection result: 1/2 dòng", row["blank_row_details"])
        self.assertEqual(summary["total_asn"], 2)
        self.assertEqual(summary["updated_asn"], 0)
        self.assertEqual(summary["incomplete_asn"], 2)
        self.assertEqual(summary["field_stats"]["SONumber"], 1)
        self.assertEqual(summary["field_stats"]["NOTE - HBL"], 2)

    def test_exported_flag_is_true_only_when_all_rows_exported(self):
        status, summary = build_asn_update_status(make_gcl())
        by_asn = status.set_index("asn")

        self.assertFalse(bool(by_asn.loc["7304070A", "exported"]))
        self.assertTrue(bool(by_asn.loc["7304071B", "exported"]))
        self.assertEqual(summary["exported_asn"], 1)
        self.assertEqual(summary["active_asn"], 1)

        # Một dòng đã xuất nhưng dòng còn lại chưa xuất => ASN vẫn đang hoạt động.
        mixed = make_gcl()
        mixed.loc[1, "Exported"] = "Y"
        mixed_status, _ = build_asn_update_status(mixed)
        self.assertFalse(
            bool(mixed_status.set_index("asn").loc["7304070A", "exported"])
        )

    def test_custom_fields_and_unknown_field_are_handled(self):
        status, summary = build_asn_update_status(
            make_gcl(), fields=["SONumber", "Green light", "Không tồn tại"]
        )

        self.assertIn("Green light", status.columns)
        self.assertIn("Không tồn tại", status.columns)
        self.assertEqual(summary["fields"], ["SONumber", "Green light", "Không tồn tại"])
        self.assertEqual(summary["field_stats"]["Green light"], 2)
        self.assertEqual(summary["field_stats"]["Không tồn tại"], 2)
        self.assertTrue((status["missing_count"] >= 1).all())

    def test_empty_or_missing_asn_input_returns_empty_status(self):
        for df in (pd.DataFrame(), pd.DataFrame({"x": [1, 2]})):
            status, summary = build_asn_update_status(df)
            self.assertTrue(status.empty)
            self.assertEqual(summary["total_asn"], 0)
            self.assertEqual(summary["field_stats"]["SONumber"], 0)

    def test_available_fields_only_returns_existing_columns(self):
        available = available_asn_update_fields(make_gcl())
        self.assertIn("SONumber", available)
        self.assertIn("HỆ thống book", available)
        self.assertNotIn("ETD", available)


class TestRowsWithoutAsn(unittest.TestCase):
    def test_returns_only_blank_asn_rows_and_keeps_sheet_order(self):
        gcl = make_gcl()
        gcl.loc[1, "ASN"] = "   "
        gcl.loc[2, "ASN"] = "N/A"

        rows, summary = build_rows_without_asn(gcl)

        self.assertEqual(len(rows), 2)
        self.assertEqual(rows["data_row"].tolist(), [2, 3])
        self.assertEqual(rows["Buyer PO#"].tolist(), ["PO100", "PO200"])
        self.assertEqual(summary["total_rows"], 2)
        self.assertEqual(summary["po_count"], 2)
        self.assertEqual(summary["by_pic"]["Chất"]["rows"], 1)
        self.assertEqual(summary["by_pic"]["Nhâm"]["rows"], 1)

    def test_summary_totals_and_pic_breakdown(self):
        df = pd.DataFrame({
            "ASN": ["", " ", "7304070A"],
            "Line": ["L1", "L2", "L3"],
            "STYLE": ["S1", "S2", "S3"],
            "MPS#": ["M1", "M2", "M3"],
            "Buyer PO#": ["PO1", "PO1", "PO3"],
            "PIC": ["Chất", "Hiền", "Chất"],
            "Order qty": [10, 20, 30],
            "ctns": [1, 2, 3],
            "cbm": [0.1, 0.2, 0.3],
            "kgs": [5, 10, 15],
        })

        rows, summary = build_rows_without_asn(df)

        self.assertEqual(len(rows), 2)
        self.assertEqual(summary["total_rows"], 2)
        self.assertEqual(summary["po_count"], 1)
        self.assertEqual(summary["line_count"], 2)
        self.assertEqual(summary["style_count"], 2)
        self.assertEqual(summary["mps_count"], 2)
        self.assertEqual(summary["qty_sum"], 30.0)
        self.assertEqual(summary["ctn_sum"], 3.0)
        self.assertAlmostEqual(summary["cbm_sum"], 0.3)
        self.assertEqual(summary["kg_sum"], 15.0)
        self.assertEqual(summary["by_pic"]["Chất"]["qty"], 10.0)
        self.assertEqual(summary["by_pic"]["Hiền"]["qty"], 20.0)

    def test_all_rows_have_asn_returns_empty(self):
        rows, summary = build_rows_without_asn(make_gcl())
        self.assertTrue(rows.empty)
        self.assertEqual(summary["total_rows"], 0)

    def test_empty_or_missing_asn_column_returns_empty(self):
        for df in (pd.DataFrame(), pd.DataFrame({"x": [1, 2]})):
            rows, summary = build_rows_without_asn(df)
            self.assertTrue(rows.empty)
            self.assertEqual(summary["total_rows"], 0)


class TestChatParser(unittest.TestCase):
    def test_heuristic_parser_links_asn_and_extracts_updates(self):
        anchors = extract_anchors(make_gcl())
        updates = parse_feishu_chat(
            "Đơn 7304070A đã pass rồi nhé, SO là BX552022",
            anchors,
        )
        fields = {u["field"] for u in updates}
        self.assertIn("Inspection result", fields)
        self.assertIn("SONumber", fields)
        for u in updates:
            self.assertEqual(u["anchor"], "7304070A")
            self.assertEqual(u["row_idx"], 0)

    def test_pending_filter_skips_exported_rows(self):
        pending = filter_pending_questions(make_gcl())
        self.assertIn("Chất", pending)
        self.assertNotIn("Nhâm", pending, "PIC Nhâm chỉ có đơn Exported=Y nên phải bị bỏ qua")
        self.assertEqual(pending["Chất"]["count"], 2)


class TestApplyUpdates(unittest.TestCase):
    @staticmethod
    def make_shipping_note_bytes() -> bytes:
        wb = Workbook()
        ws = wb.active
        ws.title = " GCL detail"
        ws.append(["ASN", "SONumber", "Cargo loading date", "NOTE - HBL"])
        ws.append(["7304070A", None, None, None])
        ws.append(["7304070A", None, None, None])
        ws.append(["7304071B", None, None, None])
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    def test_apply_updates_all_rows_of_same_asn(self):
        raw = self.make_shipping_note_bytes()
        updates = [
            {
                "approved": True, "anchor": "7304070A", "anchor_type": "ASN",
                "field": "SONumber", "new_val": "BX552022",
            },
            {
                "approved": True, "anchor": "7304070A", "anchor_type": "ASN",
                "field": "Cargo loading date", "new_val": "05/11/2026",
            },
        ]
        out, report = apply_updates_to_shipping_note(
            raw, updates, target_sheet=" GCL detail", return_report=True
        )
        self.assertEqual(report["applied"], 4)  # 2 field x 2 dòng
        self.assertEqual(report["skipped"], 0)

        wb = load_workbook(io.BytesIO(out))
        ws = wb[" GCL detail"]
        self.assertEqual(ws["B2"].value, "BX552022")
        self.assertEqual(ws["B3"].value, "BX552022")
        self.assertEqual(ws["B4"].value, None)
        self.assertEqual(ws["C2"].value.day, 5)
        self.assertEqual(ws["C2"].value.month, 11)

    def test_unapproved_update_is_skipped(self):
        raw = self.make_shipping_note_bytes()
        updates = [{
            "approved": False, "anchor": "7304070A", "anchor_type": "ASN",
            "field": "SONumber", "new_val": "BX552022",
        }]
        out, report = apply_updates_to_shipping_note(raw, updates, return_report=True)
        self.assertEqual(report["applied"], 0)
        wb = load_workbook(io.BytesIO(out))
        self.assertIsNone(wb[" GCL detail"]["B2"].value)


if __name__ == "__main__":
    unittest.main()
