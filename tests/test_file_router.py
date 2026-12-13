"""Test smart file router: chống trùng và phân loại nhóm nghiệp vụ."""

import io
import unittest

from file_router import route_files


class FakeUploadedFile:
    """Giả lập Streamlit UploadedFile cho test offline."""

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


class TestFileRouter(unittest.TestCase):
    def test_classifies_all_business_groups(self):
        cases = [
            ("HÀNG LC CHỜ XUẤT -CRD 02.11 đến 07.11.xlsx", "group1"),
            ("Book gop-Lacoste-VA2-19,20,21.OCT.xlsx", "group2a"),
            ("Shipping note - Lacoste-VA2.xlsx", "group2a"),
            ("LC SS27 WIP VA2 2025 2026.10.13.xlsx", "group2b"),
            ("SI LC-GREECE BY SEA.xls", "group3"),
            ("Trucksheet_70490020809308.xlsx", "group4a"),
            ("VGM_Form_LCL_VN_70490020809308.xlsx", "group4b"),
            ("Market detail update - Supplier (JULY 2026).xlsx", "group5"),
        ]
        files = [FakeUploadedFile(name, f"unique-{idx}".encode()) for idx, (name, _) in enumerate(cases)]
        result = route_files(files)
        for idx, (name, expected) in enumerate(cases):
            self.assertIn(files[idx], getattr(result, expected), name)

    def test_dedupes_same_content_with_different_names(self):
        files = [
            FakeUploadedFile("Book gop-Lacoste-VA2.xlsx", b"same-content"),
            FakeUploadedFile("Book gop-Lacoste-VA2-backup.xlsx", b"same-content"),
        ]
        result = route_files(files)
        self.assertEqual(len(result.group2a), 1)
        self.assertEqual(len(result.duplicates), 1)
        self.assertEqual(result.duplicates[0][1], files[0].name)

    def test_dedupes_name_suffix_copy(self):
        files = [
            FakeUploadedFile("Book gop-Lacoste-VA2.xlsx", b"same-content"),
            FakeUploadedFile("Book gop-Lacoste-VA2 (1).xlsx", b"same-content"),
        ]
        result = route_files(files)
        self.assertEqual(len(result.group2a), 1)
        self.assertEqual(len(result.duplicates), 1)

    def test_ignores_temp_and_non_excel(self):
        files = [
            FakeUploadedFile("~$Book gop.xlsx", b"temp"),
            FakeUploadedFile("notes.txt", b"text"),
            FakeUploadedFile("unknown.xlsx", b"unknown"),
        ]
        result = route_files(files)
        self.assertEqual(result.total_valid, 0)
        self.assertEqual(len(result.ignored), 3)


if __name__ == "__main__":
    unittest.main()
