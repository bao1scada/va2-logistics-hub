"""Test các helper dùng chung trong utils.py."""

import io
import re
import unittest
import zipfile

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment

from utils import (
    _repair_xlsx_styles,
    clean_asn,
    coerce_numeric,
    is_blank,
    parse_excel_date,
)


class TestNumericHelpers(unittest.TestCase):
    def test_coerce_numeric_real_world_formats(self):
        series = pd.Series(["1,234", "(12)", " 7 ", "N/A", "", "2.5", "-"])
        result = coerce_numeric(series)
        self.assertEqual(result.iloc[0], 1234)
        self.assertEqual(result.iloc[1], -12)
        self.assertEqual(result.iloc[2], 7)
        self.assertTrue(pd.isna(result.iloc[3]))
        self.assertTrue(pd.isna(result.iloc[4]))
        self.assertEqual(result.iloc[5], 2.5)
        self.assertTrue(pd.isna(result.iloc[6]))

    def test_coerce_numeric_numeric_input_unchanged(self):
        series = pd.Series([1.5, 2, 3])
        result = coerce_numeric(series)
        self.assertTrue(result.equals(series))

    def test_is_blank(self):
        for value in (None, pd.NA, float("nan"), "", "  ", "nan", "N/A", "-"):
            self.assertTrue(is_blank(value), f"{value!r} phải là blank")
        for value in (0, "0", "OK", False):
            self.assertFalse(is_blank(value), f"{value!r} không được coi là blank")

    def test_clean_asn(self):
        self.assertEqual(clean_asn(" ASN: 7304070A "), "7304070A")
        self.assertEqual(clean_asn("7304071"), "7304071")
        self.assertEqual(clean_asn("MPS 7293815B"), "7293815B")
        self.assertEqual(clean_asn(None), "")

    def test_parse_excel_date_serial_and_text(self):
        serial = parse_excel_date(45892)
        self.assertEqual(pd.Timestamp(serial).year, 2025)
        text = parse_excel_date("05/11/2026")
        self.assertEqual(pd.Timestamp(text).day, 5)
        self.assertEqual(pd.Timestamp(text).month, 11)


class TestStyleRepair(unittest.TestCase):
    @staticmethod
    def _workbook_with_invalid_rotation() -> bytes:
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "Lacoste VA2"
        ws["A1"].alignment = Alignment(textRotation=45)
        buf = io.BytesIO()
        wb.save(buf)
        raw = buf.getvalue()

        # Ghi đè textRotation=45 thành giá trị ngoài miền hợp lệ [0, 180].
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zin:
            entries = {name: zin.read(name) for name in zin.namelist()}

        styles_name = "xl/styles.xml"
        styles_xml = entries[styles_name].decode("utf-8")
        if 'textRotation="45"' not in styles_xml:
            raise AssertionError("Không tạo được textRotation=45 để test")
        entries[styles_name] = styles_xml.replace(
            'textRotation="45"', 'textRotation="999"'
        ).encode("utf-8")

        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in entries.items():
                zout.writestr(name, data)
        return out.getvalue()

    def test_repair_text_rotation(self):
        broken = self._workbook_with_invalid_rotation()
        with self.assertRaises(ValueError):
            load_workbook(io.BytesIO(broken))

        repaired = _repair_xlsx_styles(broken)
        self.assertIsNotNone(repaired)

        wb = load_workbook(repaired)
        self.assertEqual(wb.active["A1"].value, "Lacoste VA2")
        text_rotation = wb.active["A1"].alignment.textRotation
        self.assertTrue(text_rotation is None or 0 <= int(text_rotation) <= 180)


if __name__ == "__main__":
    unittest.main()
