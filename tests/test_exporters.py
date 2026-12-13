"""Test export báo cáo Excel: sheet tổng quan, thiếu chứng từ và filter."""

import io
import unittest

import pandas as pd
from openpyxl import load_workbook

from exporters import export_master_report


class TestMasterExport(unittest.TestCase):
    def setUp(self):
        self.master = pd.DataFrame({
            "ASN": ["1000001", "1000002"],
            "CTN": [10, 5],
            "PCS": [100, 50],
            "GW_KG": [100.0, 50.0],
            "CBM": [1.0, 2.0],
        })
        self.driver = pd.DataFrame({
            "Bien_So_Xe": ["51C-12345"],
            "Tai_Xe": ["Nguyễn Văn A"],
            "CTN": [15],
            "PCS": [150],
        })
        self.mismatch = pd.DataFrame({
            "asn": ["1000001"],
            "field": ["CBM"],
            "delta": [0.1],
        })
        self.missing = pd.DataFrame({
            "asn": ["1000001"],
            "has_cho_xuat": [True],
            "has_book_gop": [True],
            "has_si": [False],
            "has_trucksheet": [False],
            "has_vgm": [False],
            "in_scope": [True],
        })

    def test_creates_overview_and_missing_document_sheets(self):
        raw = export_master_report(
            master_cho_xuat=self.master,
            danh_sach_xe=self.driver,
            canh_bao_sai_lech=self.mismatch,
            theo_doi_booking_co=None,
            tong_hop_wip=None,
            thieu_chung_tu=self.missing,
        )
        wb = load_workbook(io.BytesIO(raw))
        self.assertEqual(
            wb.sheetnames,
            [
                "0_Tong_Quan", "1_Master_Cho_Xuat", "2_Danh_Sach_Xe_Tai_Xe",
                "3_Canh_Bao_Sai_Lech", "6_Thieu_Chung_Tu",
            ],
        )
        self.assertEqual(wb["0_Tong_Quan"]["A1"].value, "Chỉ số")
        self.assertIsNotNone(wb["1_Master_Cho_Xuat"].auto_filter.ref)

        # Tổng quan phải phản ánh đúng số liệu master
        overview = {
            wb["0_Tong_Quan"].cell(row=r, column=1).value:
            wb["0_Tong_Quan"].cell(row=r, column=2).value
            for r in range(2, wb["0_Tong_Quan"].max_row + 1)
        }
        self.assertEqual(overview["Tổng dòng Hàng chờ xuất"], 2)
        self.assertEqual(overview["Số ASN trong Hàng chờ xuất"], 2)
        self.assertEqual(overview["Tổng kiện (CTN)"], 15)
        self.assertEqual(overview["Tổng thể tích (CBM)"], 3.0)

        # Cột has_* phải giữ kiểu boolean để tô cảnh báo đúng
        ws_missing = wb["6_Thieu_Chung_Tu"]
        self.assertIs(ws_missing["D2"].value, False)
        self.assertIs(ws_missing["G2"].value, True)

    def test_empty_inputs_still_produce_overview(self):
        raw = export_master_report(None, None, None, None, None)
        wb = load_workbook(io.BytesIO(raw))
        self.assertIn("0_Tong_Quan", wb.sheetnames)
        self.assertEqual(wb["0_Tong_Quan"]["A1"].value, "Chỉ số")


if __name__ == "__main__":
    unittest.main()
