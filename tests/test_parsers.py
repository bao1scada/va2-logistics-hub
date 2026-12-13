"""Test parser BookGop: ưu tiên Shipping note và chống cộng đôi dữ liệu."""

import io
import unittest

from openpyxl import Workbook

from parsers import BookGopParser


class FakeUploadedFile:
    def __init__(self, name: str, data: bytes):
        self.name = name
        self._data = data
        self._buf = io.BytesIO(data)

    def read(self, *args, **kwargs):
        return self._buf.read(*args, **kwargs)

    def seek(self, *args, **kwargs):
        return self._buf.seek(*args, **kwargs)

    def getvalue(self):
        return self._data


def make_book_workbook(rows: list[list]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = " GCL detail"
    ws.append(["GCL DETAIL REPORT"])  # title row
    ws.append([
        "Line", "Buyer PO#", "ASN", "MPS#", "STYLE",
        "Color", "ctns", "cbm", "kgs", "ASN qty",
    ])
    for row in rows:
        ws.append(row)
    ws.append([None, None, None, None, None, None, 0, 0, 0, 0])  # footer rỗng
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class TestBookGopParser(unittest.TestCase):
    def test_prefers_shipping_note_and_avoids_double_counting(self):
        base_row = ["L1", "PO100", "1000001", "MPS001", "AB1234", "Blue", 10, 1.0, 100, 100]
        duplicate_row = list(base_row)
        shipping = FakeUploadedFile(
            "Shipping note - Lacoste-VA2.xlsx",
            make_book_workbook([base_row, duplicate_row]),
        )
        old_book = FakeUploadedFile(
            "Book gop-Lacoste-VA2.xlsx",
            make_book_workbook([base_row, base_row, base_row]),
        )

        sheets, warnings = BookGopParser().parse([shipping, old_book])
        gcl = sheets["GCL detail"]

        # Chỉ lấy Shipping note; dòng trùng khít bị gộp còn 1 dòng; footer rỗng bị bỏ.
        self.assertEqual(len(gcl), 1)
        self.assertEqual(float(gcl.iloc[0]["ctns"]), 10)
        self.assertTrue(any("ưu tiên file 'Shipping note'" in w for w in warnings))

    def test_uses_all_book_gop_files_when_no_shipping_note(self):
        row1 = ["L1", "PO100", "1000001", "MPS001", "AB1234", "Blue", 10, 1.0, 100, 100]
        row2 = ["L2", "PO200", "1000002", "MPS002", "AB1235", "Red", 5, 0.5, 50, 50]
        book_a = FakeUploadedFile("Book gop-Lacoste-VA2-A.xlsx", make_book_workbook([row1]))
        book_b = FakeUploadedFile("Book gop-Lacoste-VA2-B.xlsx", make_book_workbook([row2]))

        sheets, _ = BookGopParser().parse([book_a, book_b])
        self.assertEqual(len(sheets["GCL detail"]), 2)


if __name__ == "__main__":
    unittest.main()
