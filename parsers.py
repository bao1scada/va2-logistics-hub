"""
parsers.py – Bộ parser toàn diện cho VA2 Logistics Hub
======================================================
Hệ thống tự động hóa Logistics cho nhà máy may Lacoste VA2.
Gồm 7 parser classes tương ứng 5 nhóm nghiệp vụ:
  1.  HangChoXuatParser   (Nhóm 1)  – Hàng LC Chờ Xuất (nhiều sheet, nhiều sub-table xếp dọc)
  2a. BookGopParser       (Nhóm 2a) – Book gộp Lacoste (xử lý XML lỗi, Report, GCL detail)
  2b. WIPParser           (Nhóm 2b) – WIP VA2 (Summary, Prod Status, OTD, VA2)
  3.  SIPackingListParser  (Nhóm 3)  – Shipping Instruction & Packing List
  4a. TrucksheetParser    (Nhóm 4a) – Trucksheet (header xe/seal & cargo detail table)
  4b. VGMParser           (Nhóm 4b) – Verified Gross Mass form (Section 2 & khối lượng)
  5.  MarketDictParser    (Nhóm 5)  – Market detail update & forwarder lookup database
"""

import io
import os
import re
import warnings
from typing import Any, Optional, Union

import pandas as pd

# Tắt các cảnh báo không gây lỗi (UserWarning) của openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from utils import (
    coerce_date,
    coerce_numeric,
    extract_dash_code,
    find_header_row,
    make_unique_columns,
    norm_sheet_name,
    normalize_col_name,
    parse_excel_date,
    parse_noted_column,
    safe_read_excel,
)


# ============================================================================
# HELPER: ĐỌC BYTES & TÊN FILE TỪ UPLOADEDFILE HOẶC FILE PATH
# ============================================================================

def _read_bytes(uploaded_file: Any) -> tuple[bytes, str]:
    """
    Trích xuất an toàn raw bytes và tên file từ Streamlit UploadedFile,
    file-like object, hoặc đường dẫn file trên ổ đĩa.

    Parameters
    ----------
    uploaded_file : Any
        Streamlit UploadedFile, io.BytesIO, hoặc str/Path.

    Returns
    -------
    tuple[bytes, str]
        (nội dung bytes của file, tên file gốc)
    """
    if isinstance(uploaded_file, str):
        filename = os.path.basename(uploaded_file)
        with open(uploaded_file, "rb") as f:
            return f.read(), filename

    filename = getattr(uploaded_file, "name", "unknown_file.xlsx")

    # Rewind con trỏ file nếu có hỗ trợ
    if hasattr(uploaded_file, "seek"):
        try:
            uploaded_file.seek(0)
        except Exception:
            pass

    if hasattr(uploaded_file, "getvalue"):
        raw_bytes = uploaded_file.getvalue()
    elif hasattr(uploaded_file, "read"):
        raw_bytes = uploaded_file.read()
    else:
        raise ValueError(f"Không thể đọc bytes từ đối tượng kiểu {type(uploaded_file)}")

    return raw_bytes, filename


# ============================================================================
# 1. HangChoXuatParser – "HÀNG LC CHỜ XUẤT" files (Nhóm 1)
# ============================================================================

class HangChoXuatParser:
    """
    Parser cho các file 'HÀNG LC CHỜ XUẤT...xlsx' (Nhóm 1).

    Đặc điểm cấu trúc:
      - Mỗi file có nhiều sheet (LC-SEK, LC-UK, LC-FR, LC-USA, LC-CANADA...).
      - Mỗi sheet có NHIỀU sub-table xếp dọc liên tiếp, phân cách bởi các dòng tiêu đề
        chứa text như 'LIST XUẤT HÀNG...'.
      - Dòng header của mỗi sub-table chứa ≥3 keywords:
        ASN, SO, MPS, PO#, STYLE#, Color.
      - Loại bỏ: các dòng chứa 'LIST XUẤT HÀNG', dòng trống, và dòng tổng hợp
        (dòng có cả ASN và PO# đều rỗng hoặc là dòng Total).
      - Bóc tách CRD từ banner tiêu đề sub-table hoặc từ sheet/filename.
      - Sau khi gom toàn bộ sub-tables thành master DataFrame, gọi parse_noted_column()
        để trích xuất 7 cột thông tin tài xế & ghép xe từ cột NOTED.
      - Bổ sung 2 cột ngữ cảnh: Sheet, Source_File.
      - Xuất ra 22 cột chuẩn hóa theo thứ tự quy định.
    """

    # Keywords nhận diện dòng header sub-table
    HEADER_KEYWORDS: list[str] = ["ASN", "SO", "MPS", "PO#", "STYLE#", "Color"]
    MIN_KW_MATCH: int = 3

    # Thứ tự 23 cột chuẩn hóa bắt buộc
    OUTPUT_COLUMNS: list[str] = [
        "LINE", "ASN", "SO", "MPS", "PO#", "STYLE#", "Color",
        "CTN", "PCS", "GW_KG", "NW_KG", "CBM", "CRD", "NOTED",
        "Tai_Xe", "Bien_So_Xe", "SDT_Tai_Xe", "CCCD",
        "Cua_Xuat", "Tai_Trong", "Ghi_Chu_Ghep_Xe",
        "Sheet", "Source_File",
    ]

    # Regex nhận diện dòng banner phân tách
    _RE_LIST_XUAT_HANG = re.compile(
        r"LIST\s+XU[ẤA]T\s+H[ÀA]NG|DANH\s+S[ÁA]CH\s+XU[ẤA]T",
        re.IGNORECASE,
    )
    # Regex trích xuất ngày CRD từ banner / text
    _RE_CRD_DATE = re.compile(
        r"CRD\s*[:\-]?\s*(\d{1,2}[./\-]\d{1,2}(?:[./\-]\d{2,4})?)",
        re.IGNORECASE,
    )

    def _is_header_row(self, row_values: list[Any]) -> bool:
        """Kiểm tra xem dòng có chứa ≥ MIN_KW_MATCH keywords header hay không."""
        texts = [str(v).strip().lower() for v in row_values if pd.notna(v)]
        matched = sum(
            1 for kw in self.HEADER_KEYWORDS
            if any(kw.lower() in t for t in texts)
        )
        return matched >= self.MIN_KW_MATCH

    def _map_column_name(self, raw_name: Any) -> str:
        """
        Ánh xạ tên cột gốc trong file về tên cột chuẩn trong OUTPUT_COLUMNS.
        Hỗ trợ chuẩn hóa tên cột thực tế tại nhà máy may Lacoste VA2.
        """
        if pd.isna(raw_name):
            return ""
        val = str(raw_name).strip()
        v = normalize_col_name(val)

        # Tránh nhầm lẫn 'PO LINE' với 'PO#'
        if "po line" in v or "poline" in v:
            return "PO_LINE"

        # Nhận diện cột LINE / Chuyền may
        if v in ("line", "chuyền", "chuyen", "sewing line") or (v.startswith("line") and len(v) <= 8):
            return "LINE"

        # 1. Ánh xạ chuẩn theo thực tế nhà máy Lacoste VA2
        if "total quantity" in v or "total pcs" in v:
            return "PCS"
        if "total carton" in v or "total ctn" in v:
            return "CTN"
        if "gross weight" in v or "ttl gross" in v or v == "g.w":
            return "GW_KG"
        if "net weight" in v or "ttl net" in v or v == "n.w":
            return "NW_KG"

        # 2. Các pattern nhận diện mở rộng
        if "asn" in v:
            return "ASN"
        if "mps" in v:
            return "MPS"
        if "style" in v:
            return "STYLE#"
        if "color" in v or "colour" in v or "màu" in v or "mau" in v:
            return "Color"
        if "ctn" in v or "carton" in v or "kiện" in v or "thùng" in v:
            return "CTN"
        if "pcs" in v or "quantity" in v or "qty" in v or "số lượng" in v:
            return "PCS"
        if "gross" in v or "g.w" in v or "gw" in v or "trọng lượng gross" in v:
            return "GW_KG"
        if "net" in v or "n.w" in v or "nw" in v or "trọng lượng net" in v:
            return "NW_KG"
        if "cbm" in v or "cubic" in v or "số khối" in v:
            return "CBM"
        if "crd" in v:
            return "CRD"
        if "note" in v or "ghi chú" in v or "ghi chu" in v or "remark" in v:
            return "NOTED"
        if "po#" in v or "po no" in v or "buyer po" in v or v == "po" or "po number" in v:
            return "PO#"
        if "so#" in v or "so no" in v or v == "so" or "so number" in v or (
            "so" in v and len(v) <= 4 and "des" not in v
        ):
            return "SO"

        return val

    def _extract_crd_from_text(self, text: str) -> str:
        """Trích xuất chuỗi ngày CRD từ một đoạn văn bản."""
        if not text:
            return ""
        m = self._RE_CRD_DATE.search(text)
        return m.group(1).strip() if m else ""

    def _should_skip_row(self, row: pd.Series) -> bool:
        """Kiểm tra dòng banner 'LIST XUẤT HÀNG' hoặc dòng rỗng."""
        row_str = " ".join(str(v) for v in row.values if pd.notna(v))
        if self._RE_LIST_XUAT_HANG.search(row_str):
            return True
        if row.dropna().empty or row_str.strip() == "":
            return True
        return False

    def _is_summary_row(self, row: pd.Series, col_map: dict[str, int]) -> bool:
        """
        Kiểm tra dòng tổng hợp:
          1. Cả ASN và PO# đều rỗng / khoảng trắng.
          2. Hoặc giá trị ASN/PO# chứa 'TOTAL', 'TỔNG', 'GRAND TOTAL'.
        """
        asn_idx = col_map.get("ASN")
        po_idx = col_map.get("PO#")

        asn_val = row.iloc[asn_idx] if asn_idx is not None and asn_idx < len(row) else None
        po_val = row.iloc[po_idx] if po_idx is not None and po_idx < len(row) else None

        asn_str = str(asn_val).strip() if pd.notna(asn_val) else ""
        po_str = str(po_val).strip() if pd.notna(po_val) else ""

        # Dòng tổng hợp có chữ Total
        for s in (asn_str.lower(), po_str.lower()):
            if s.startswith("total") or s.startswith("tổng") or s.startswith("grand"):
                return True

        # Summary row khi cả 2 đều trống
        return (asn_str == "") and (po_str == "")

    def _parse_sheet(
        self,
        df_raw: pd.DataFrame,
        sheet_name: str,
        filename: str,
        warnings: list[str],
    ) -> pd.DataFrame:
        """
        Phân tích 1 sheet chứa nhiều sub-table xếp dọc.
        """
        all_rows: list[dict[str, Any]] = []
        current_col_map: dict[str, int] = {}
        current_crd: str = self._extract_crd_from_text(sheet_name) or self._extract_crd_from_text(filename)
        in_table: bool = False

        for idx in range(len(df_raw)):
            row = df_raw.iloc[idx]
            row_values = list(row.values)
            row_str = " ".join(str(v) for v in row_values if pd.notna(v))

            # Kiểm tra dòng banner để cập nhật CRD sub-table
            if self._RE_LIST_XUAT_HANG.search(row_str) or "CRD" in row_str.upper():
                crd_found = self._extract_crd_from_text(row_str)
                if crd_found:
                    current_crd = crd_found

            # Phát hiện dòng header mới của sub-table
            if self._is_header_row(row_values):
                current_col_map = {}
                for i, v in enumerate(row_values):
                    std_col = self._map_column_name(v)
                    if std_col and std_col not in current_col_map:
                        current_col_map[std_col] = i
                in_table = True
                continue

            if not in_table or not current_col_map:
                continue

            # Bỏ qua dòng banner, dòng rỗng
            if self._should_skip_row(row):
                continue

            # Bỏ qua dòng tổng hợp (summary row)
            if self._is_summary_row(row, current_col_map):
                continue

            # Trích xuất dữ liệu dòng hiện tại
            record: dict[str, Any] = {}
            for std_col, col_idx in current_col_map.items():
                val = row.iloc[col_idx] if col_idx < len(row) else None
                record[std_col] = val

            # Điền CRD từ banner nếu cột CRD trong bảng không có hoặc rỗng
            if not record.get("CRD") or pd.isna(record.get("CRD")) or str(record.get("CRD")).strip() == "":
                record["CRD"] = current_crd

            record["Sheet"] = sheet_name
            record["Source_File"] = filename
            all_rows.append(record)

        if not all_rows:
            return pd.DataFrame()

        return pd.DataFrame(all_rows)

    def parse(
        self, files: list[Any],
    ) -> tuple[pd.DataFrame, list[str]]:
        """
        Parse danh sách các file 'HÀNG LC CHỜ XUẤT'.

        Parameters
        ----------
        files : list[Any]
            Danh sách đối tượng UploadedFile hoặc đường dẫn file.

        Returns
        -------
        tuple[pd.DataFrame, list[str]]
            (master_df, warnings) với master_df đủ 22 cột chuẩn hóa.
        """
        warnings: list[str] = []
        all_dfs: list[pd.DataFrame] = []

        if not files:
            return pd.DataFrame(columns=self.OUTPUT_COLUMNS), warnings

        for f in files:
            try:
                raw_bytes, filename = _read_bytes(f)
            except Exception as e:
                warnings.append(f"❌ Không thể đọc file: {e}")
                continue

            try:
                sheets_dict, read_warns = safe_read_excel(raw_bytes, filename)
                warnings.extend(read_warns)

                if sheets_dict is None or not sheets_dict:
                    warnings.append(f"❌ [{filename}] Không thể parse nội dung Excel.")
                    continue

                # Phát hiện các sheet update và base tương ứng để loại bỏ duplicate, chống nhân đôi số liệu
                sheet_list = list(sheets_dict.keys())
                sheets_to_skip: set[str] = set()
                norm_to_orig = {norm_sheet_name(s): s for s in sheet_list}

                for s in sheet_list:
                    s_norm = norm_sheet_name(s)
                    if "update" in s_norm:
                        base_norm = re.sub(r"\bupdate\b", "", s_norm).strip()
                        base_norm = re.sub(r"\s+", " ", base_norm)
                        if base_norm in norm_to_orig:
                            base_orig = norm_to_orig[base_norm]
                            sheets_to_skip.add(base_orig)
                            warnings.append(
                                f"ℹ️ [{filename}] Phát hiện cặp sheet trùng lặp: Đã tự động ưu tiên '{s}' và bỏ qua sheet gốc '{base_orig}' để chống nhân đôi số liệu."
                            )

                for sheet_name, df_raw in sheets_dict.items():
                    if sheet_name in sheets_to_skip:
                        continue
                    try:
                        if df_raw.empty:
                            continue
                        df_sheet = self._parse_sheet(
                            df_raw, str(sheet_name), filename, warnings
                        )
                        if not df_sheet.empty:
                            all_dfs.append(df_sheet)
                    except Exception as e:
                        warnings.append(f"⚠️ [{filename}] Lỗi tại sheet '{sheet_name}': {e}")
                        continue

            except Exception as e:
                warnings.append(f"❌ [{filename}] Lỗi xử lý tổng thể: {e}")
                continue

        if not all_dfs:
            return pd.DataFrame(columns=self.OUTPUT_COLUMNS), warnings

        master = pd.concat(all_dfs, ignore_index=True)

        # Trích xuất 7 cột tài xế & ghép xe từ cột NOTED
        if "NOTED" in master.columns:
            try:
                noted_df = parse_noted_column(master["NOTED"])
                for c in noted_df.columns:
                    if c in master.columns:
                        master.drop(columns=[c], inplace=True)
                master = pd.concat([master, noted_df], axis=1)
            except Exception as e:
                warnings.append(f"⚠️ Lỗi bóc tách cột NOTED: {e}")

        # Chuẩn hóa kiểu dữ liệu số & ngày
        numeric_cols = ["CTN", "PCS", "GW_KG", "NW_KG", "CBM"]
        for nc in numeric_cols:
            if nc in master.columns:
                master[nc] = coerce_numeric(master[nc])

        # Đảm bảo đủ 22 cột chuẩn hóa và sắp xếp đúng thứ tự
        for col in self.OUTPUT_COLUMNS:
            if col not in master.columns:
                master[col] = None

        master = master[self.OUTPUT_COLUMNS]
        return master, warnings


# ============================================================================
# 2a. BookGopParser – "Book gop-Lacoste" (Nhóm 2a)
# ============================================================================

class BookGopParser:
    """
    Parser cho file 'Book gop-Lacoste...xlsx' (Nhóm 2a).

    Đặc điểm:
      - File có thể bị corrupt XML stylesheet -> bắt buộc dùng safe_read_excel().
      - Sheet 'Report': Chứa bảng tổng hợp theo tháng (Total, Booked, Pending booking,
        Booked but wait FWD release bkcf, Shipped, Goods awaiting export).
      - Sheets ' GCL detail' (hoặc 'GCL detail'), 'EXPORTED LIST', 'Shipped':
        Header nằm tại row index 1 (dòng thứ 2).
      - Các cột chính: Line, Season, STYLE, MPS#, MPS mở tờ khai, Buyer PO#, ASN #,
        MARKOUT DATE, VALIDATE ASN DATE, Color, Order qty, ctns, cbm, kgs, ASN qty,
        Diff, Diff %, Confirmed Delivery Date, Final Des, Ship_Mode, Booking date,
        Vendor booking > 14 days prior ex-factory date, Booking Compliance,
        Cargo loading date, COO application date, ETD, ETA, Green light, tiêu đề email.
      - Thêm 3 cột tính toán:
        * is_ecom: True nếu bất kỳ ô nào trong dòng chứa chuỗi 'ECOM'.
        * is_re: True nếu MPS# kết thúc bằng '-re' (case-insensitive).
        * dash_code: Trích xuất từ STYLE# sử dụng extract_dash_code().
    """

    REPORT_SHEET_NAME: str = "Report"
    DETAIL_SHEETS: list[str] = ["GCL detail", "EXPORTED LIST", "Shipped", "GADUK"]

    KEY_NUMERIC_COLS: list[str] = [
        "Order qty", "ctns", "cbm", "kgs", "ASN qty", "Diff", "Diff %"
    ]

    KEY_DATE_COLS: list[str] = [
        "MARKOUT DATE", "VALIDATE ASN DATE", "Confirmed Delivery Date",
        "Booking date", "Cargo loading date", "COO application date",
        "ETD", "ETA"
    ]

    @staticmethod
    def _contains_ecom(row: pd.Series) -> bool:
        """Kiểm tra xem bất kỳ cell nào trong dòng có chứa từ khóa 'ECOM' hay không."""
        for v in row.values:
            if pd.notna(v) and "ECOM" in str(v).upper():
                return True
        return False

    @staticmethod
    def _is_re(mps_val: Any) -> bool:
        """Kiểm tra MPS# có kết thúc bằng '-re' hay không."""
        if pd.isna(mps_val):
            return False
        return str(mps_val).strip().lower().endswith("-re")

    def _parse_report_sheet(
        self,
        df_raw: pd.DataFrame,
        warnings: list[str],
    ) -> pd.DataFrame:
        """
        Phân tích sheet 'Report' thành DataFrame tổng hợp tháng.
        """
        header_idx = find_header_row(
            df_raw, ["Total", "Booked", "Pending", "Shipped"], min_match=2
        )
        if header_idx == -1:
            header_idx = 1 if len(df_raw) > 1 else 0

        df = df_raw.copy()
        raw_cols = [
            str(v).strip() if pd.notna(v) else f"Col_{i}"
            for i, v in enumerate(df.iloc[header_idx].values)
        ]
        df.columns = make_unique_columns(raw_cols)
        df = df.iloc[header_idx + 1:].reset_index(drop=True)
        df = df.dropna(how="all")

        # Chuyển đổi các cột số
        for col in df.columns:
            cn = normalize_col_name(col)
            if any(k in cn for k in ["total", "booked", "pending", "shipped", "goods"]):
                df[col] = coerce_numeric(df[col])

        return df

    def _parse_detail_sheet(
        self,
        df_raw: pd.DataFrame,
        sheet_name: str,
        warnings: list[str],
    ) -> pd.DataFrame:
        """
        Phân tích các sheet detail (header tại row index 1).
        """
        if len(df_raw) < 2:
            warnings.append(f"⚠️ Sheet '{sheet_name}' quá ít dòng để phân tích.")
            return pd.DataFrame()

        header_idx = 1
        df = df_raw.copy()
        raw_cols = [
            str(v).strip() if pd.notna(v) else f"Col_{i}"
            for i, v in enumerate(df.iloc[header_idx].values)
        ]
        df.columns = make_unique_columns(raw_cols)
        df = df.iloc[header_idx + 1:].reset_index(drop=True)
        df = df.dropna(how="all")

        if df.empty:
            return df

        # 1. Tính toán cột is_ecom
        df["is_ecom"] = df.apply(self._contains_ecom, axis=1)

        # 2. Tìm cột MPS và tính is_re
        mps_col = None
        for c in df.columns:
            if normalize_col_name(c) in ("mps#", "mps"):
                mps_col = c
                break
        df["is_re"] = df[mps_col].apply(self._is_re) if mps_col else False

        # 3. Tìm cột STYLE và tính dash_code
        style_col = None
        for c in df.columns:
            if normalize_col_name(c) in ("style#", "style"):
                style_col = c
                break
        df["dash_code"] = (
            df[style_col].apply(extract_dash_code) if style_col else ""
        )

        # Coerce numeric & date cho các cột nghiệp vụ
        for col in df.columns:
            cn = normalize_col_name(col)
            for knc in self.KEY_NUMERIC_COLS:
                if cn == normalize_col_name(knc):
                    df[col] = coerce_numeric(df[col])
                    break
            for kdc in self.KEY_DATE_COLS:
                if cn == normalize_col_name(kdc):
                    df[col] = coerce_date(df[col])
                    break

        return df

    def parse(
        self, files: list[Any],
    ) -> tuple[dict[str, pd.DataFrame], list[str]]:
        """
        Parse danh sách các file Book gộp.

        Quy tắc chọn nguồn (chống nhân đôi số liệu):
          - Nếu có file ``Shipping note``: ưu tiên dùng file này (bản cập nhật
            mới nhất trong ngày) và bỏ qua các file ``Book gop`` cũ.
          - Nếu chỉ có ``Book gop``: gộp tất cả các file Book gop.
          - Các dòng trùng khóa (Line + PO + ASN + MPS + Style + Color) chỉ giữ
            một dòng để tránh cộng đôi CTN/PCS/CBM.

        Parameters
        ----------
        files : list[Any]
            Danh sách đối tượng UploadedFile hoặc đường dẫn file.

        Returns
        -------
        tuple[dict[str, pd.DataFrame], list[str]]
            (dict tên sheet -> DataFrame, danh sách cảnh báo).
        """
        warnings: list[str] = []
        result: dict[str, pd.DataFrame] = {}

        if not files:
            return result, warnings

        # ── Chọn nguồn Book gộp chính (tránh concat Shipping note + Book gop) ──
        def _fname(f: Any) -> str:
            return str(getattr(f, "name", f)).lower()

        shipping_notes = [f for f in files if "shipping note" in _fname(f) or "shipping_note" in _fname(f)]
        book_gops = [f for f in files if f not in shipping_notes]

        if shipping_notes:
            selected_files = shipping_notes
            skipped = book_gops
            if skipped:
                skipped_names = ", ".join(os.path.basename(str(getattr(f, "name", f))) for f in skipped)
                warnings.append(
                    f"ℹ️ Đã ưu tiên file 'Shipping note' làm nguồn GCL detail chính; "
                    f"bỏ qua {len(skipped)} file Book gop cũ ({skipped_names}) để chống nhân đôi số liệu."
                )
        else:
            selected_files = files

        for f in selected_files:
            try:
                raw_bytes, filename = _read_bytes(f)
            except Exception as e:
                warnings.append(f"❌ Không thể đọc file Book gộp: {e}")
                continue

            try:
                sheets_dict, read_warns = safe_read_excel(raw_bytes, filename)
                warnings.extend(read_warns)

                if sheets_dict is None or not sheets_dict:
                    warnings.append(f"❌ [{filename}] Không thể parse file Book gộp.")
                    continue

                available_sheets = list(sheets_dict.keys())

                # Xử lý sheet Report
                for sn in available_sheets:
                    if normalize_col_name(sn) == normalize_col_name(self.REPORT_SHEET_NAME):
                        try:
                            df_rep = self._parse_report_sheet(sheets_dict[sn], warnings)
                            result["Report"] = df_rep
                        except Exception as e:
                            warnings.append(f"⚠️ [{filename}] Lỗi tại sheet 'Report': {e}")
                        break

                # Xử lý các sheet detail
                processed_sheets: set[str] = set()
                for target in self.DETAIL_SHEETS:
                    for sn in available_sheets:
                        norm_sn = normalize_col_name(sn)
                        if norm_sn == normalize_col_name(target) and norm_sn not in processed_sheets:
                            processed_sheets.add(norm_sn)
                            clean_key = target.strip()
                            try:
                                df_det = self._parse_detail_sheet(sheets_dict[sn], sn, warnings)
                                if not df_det.empty:
                                    # Chuẩn hóa alias ASN # → ASN để các file/nguồn dùng chung một khóa.
                                    if "ASN #" in df_det.columns and "ASN" not in df_det.columns:
                                        df_det = df_det.rename(columns={"ASN #": "ASN"})
                                    if clean_key in result:
                                        result[clean_key] = pd.concat(
                                            [result[clean_key], df_det], ignore_index=True
                                        )
                                    else:
                                        result[clean_key] = df_det
                            except Exception as e:
                                warnings.append(f"⚠️ [{filename}] Lỗi tại sheet '{sn}': {e}")
                            break

            except Exception as e:
                warnings.append(f"❌ [{filename}] Lỗi xử lý Book gộp tổng thể: {e}")
                continue

        # ── Làm sạch GCL detail: bỏ dòng footer rỗng & dòng trùng hoàn toàn ──
        if "GCL detail" in result and not result["GCL detail"].empty:
            gcl = result["GCL detail"]
            before = len(gcl)

            # 1. Bỏ các dòng footer không có bất kỳ khóa nghiệp vụ nào
            #    (các file SAP thường có 2-3 dòng tổng 0 ở cuối sheet).
            id_cols = [c for c in ["Line", "Buyer PO#", "ASN", "MPS#", "STYLE"] if c in gcl.columns]
            if id_cols:
                empty_mask = gcl[id_cols].apply(
                    lambda s: s.map(lambda v: str(v).strip().lower() in ("", "nan", "none", "<na>"))
                ).all(axis=1)
                gcl = gcl[~empty_mask]

            # 2. Chỉ bỏ các dòng trùng khít 100% (an toàn với các dòng split
            #    có cùng Line/PO nhưng khác số kiện).
            gcl = gcl.drop_duplicates(keep="first").reset_index(drop=True)

            result["GCL detail"] = gcl
            removed = before - len(gcl)
            if removed > 0:
                warnings.append(
                    f"ℹ️ Đã tự động loại {removed} dòng GCL detail rỗng/trùng khít."
                )

        return result, warnings


# ============================================================================
# 2b. WIPParser – "LC SS27 WIP VA2" (Nhóm 2b)
# ============================================================================

class WIPParser:
    """
    Parser cho file WIP VA2 (Nhóm 2b).

    Đặc điểm:
      - Đọc các sheet: Summary, Prod Status, OTD, VA2.
      - Header nằm tại row index 1 (hoặc dòng 2-3 tùy sheet).
      - Theo dõi các cột tiến độ sản xuất:
        Under sewing, Finished sewing qty, Ready to ship (Not markout),
        Ready to ship (Done markout), ASN-Done, Shipped, OTD Delay category.
    """

    TARGET_SHEETS: list[str] = ["Summary", "Prod Status", "OTD", "VA2"]

    KEY_TRACKING_COLUMNS: list[str] = [
        "Under sewing",
        "Finished sewing qty",
        "Ready to ship (Not markout)",
        "Ready to ship (Done markout)",
        "ASN-Done",
        "Shipped",
        "OTD Delay category",
    ]

    def _parse_wip_sheet(
        self,
        df_raw: pd.DataFrame,
        sheet_name: str,
        warnings: list[str],
    ) -> pd.DataFrame:
        """
        Phân tích 1 sheet trong file WIP.
        """
        if len(df_raw) < 2:
            warnings.append(f"⚠️ Sheet WIP '{sheet_name}' quá ít dòng.")
            return pd.DataFrame()

        # Tìm dòng header phù hợp, mặc định là row index 1
        header_idx = 1
        # Thử kiểm tra nếu row 1 rỗng thì tìm dòng có nhiều non-null nhất trong 5 dòng đầu
        if df_raw.iloc[1].dropna().empty and len(df_raw) > 2:
            for r in range(min(5, len(df_raw))):
                if df_raw.iloc[r].notna().sum() >= 3:
                    header_idx = r
                    break

        df = df_raw.copy()
        raw_cols = [
            str(v).strip() if pd.notna(v) else f"Col_{i}"
            for i, v in enumerate(df.iloc[header_idx].values)
        ]
        df.columns = make_unique_columns(raw_cols)
        df = df.iloc[header_idx + 1:].reset_index(drop=True)
        df = df.dropna(how="all")

        # Chuyển đổi các cột số lượng key tracking
        for kc in self.KEY_TRACKING_COLUMNS:
            if "category" in kc.lower():
                continue
            for col in df.columns:
                if normalize_col_name(kc) in normalize_col_name(col):
                    df[col] = coerce_numeric(df[col])

        return df

    def parse(
        self, files: list[Any],
    ) -> tuple[dict[str, pd.DataFrame], list[str]]:
        """
        Parse danh sách các file WIP VA2.

        Parameters
        ----------
        files : list[Any]
            Danh sách đối tượng UploadedFile hoặc đường dẫn file.

        Returns
        -------
        tuple[dict[str, pd.DataFrame], list[str]]
            (dict tên sheet -> DataFrame, danh sách cảnh báo).
        """
        warnings: list[str] = []
        result: dict[str, pd.DataFrame] = {}

        if not files:
            return result, warnings

        for f in files:
            try:
                raw_bytes, filename = _read_bytes(f)
            except Exception as e:
                warnings.append(f"❌ Không thể đọc file WIP: {e}")
                continue

            try:
                sheets_dict, read_warns = safe_read_excel(raw_bytes, filename)
                warnings.extend(read_warns)

                if sheets_dict is None or not sheets_dict:
                    warnings.append(f"❌ [{filename}] Không thể parse file WIP.")
                    continue

                available_sheets = list(sheets_dict.keys())

                for target_name in self.TARGET_SHEETS:
                    for sn in available_sheets:
                        if normalize_col_name(sn) == normalize_col_name(target_name):
                            try:
                                df = self._parse_wip_sheet(sheets_dict[sn], sn, warnings)
                                clean_name = target_name.strip()
                                if clean_name in result:
                                    result[clean_name] = pd.concat(
                                        [result[clean_name], df], ignore_index=True
                                    )
                                else:
                                    result[clean_name] = df
                            except Exception as e:
                                warnings.append(f"⚠️ [{filename}] Lỗi tại sheet '{sn}': {e}")
                            break

            except Exception as e:
                warnings.append(f"❌ [{filename}] Lỗi xử lý WIP tổng thể: {e}")
                continue

        return result, warnings


# ============================================================================
# 3. SIPackingListParser – "SI LC-…" files (Nhóm 3)
# ============================================================================

class SIPackingListParser:
    """
    Parser cho file SI & Packing List (Nhóm 3).

    Đặc điểm:
      - Sheet 'Sheet1': Đọc bảng tổng hợp theo WO#, Price, Total.
      - Sheet 'P.List' (hoặc tương tự):
        * Trích xuất Metadata (phần trên cùng):
          Shipper, Consignee, Port of Loading, Final Destination, Carrier,
          và các số liệu tổng hợp: NO. OF CARTONS, TOTAL QUANTITY, TTL NET WEIGHT,
          TTL GROSS WEIGHT, TTL CUBIC.
        * Bảng chi tiết (Detail table):
          Nhận diện dòng header chứa ≥3 keywords:
          SEW, ASN, CTNS NO, WO#, PO, STYLE#, COLOR#, TOTAL QUANTITY, TOTAL CARTONS, G.W (KGS).
    """

    METADATA_FIELDS: list[str] = [
        "Shipper", "Consignee", "Port of Loading",
        "Final Destination", "Carrier"
    ]

    TOTAL_KEYWORDS: dict[str, list[str]] = {
        "NO. OF CARTONS": ["carton", "ctns", "no. of cartons"],
        "TOTAL QUANTITY": ["quantity", "total quantity", "total pcs"],
        "TTL NET WEIGHT": ["ttl net weight", "net weight", "ttl net"],
        "TTL GROSS WEIGHT": ["ttl gross weight", "gross weight", "ttl gross"],
        "TTL CUBIC": ["ttl cubic", "cubic weight", "cubic"],
    }

    DETAIL_HEADER_KEYWORDS: list[str] = [
        "SEW", "ASN", "CTNS NO", "WO#", "PO",
        "STYLE#", "COLOR#", "TOTAL QUANTITY", "TOTAL CARTONS", "G.W"
    ]

    def _parse_sheet1(
        self,
        df_raw: pd.DataFrame,
        warnings: list[str],
    ) -> pd.DataFrame:
        """
        Phân tích Sheet1: Bảng tóm tắt theo WO#, Price, Total.
        """
        header_idx = find_header_row(df_raw, ["WO#", "Price", "Total"], min_match=2)
        if header_idx == -1:
            header_idx = 0

        df = df_raw.copy()
        raw_cols = [
            str(v).strip() if pd.notna(v) else f"Col_{i}"
            for i, v in enumerate(df.iloc[header_idx].values)
        ]
        df.columns = make_unique_columns(raw_cols)
        df = df.iloc[header_idx + 1:].reset_index(drop=True)
        df = df.dropna(how="all")

        for col in df.columns:
            cn = normalize_col_name(col)
            if any(k in cn for k in ["price", "total", "quantity", "amount"]):
                df[col] = coerce_numeric(df[col])

        return df

    def _extract_metadata(self, df_raw: pd.DataFrame) -> dict[str, Any]:
        """
        Trích xuất phần metadata ở đầu sheet P.List.
        """
        meta: dict[str, Any] = {
            "Shipper": "",
            "Consignee": "",
            "Port of Loading": "",
            "Final Destination": "",
            "Carrier": "",
            "NO. OF CARTONS": None,
            "TOTAL QUANTITY": None,
            "TTL NET WEIGHT": None,
            "TTL GROSS WEIGHT": None,
            "TTL CUBIC": None,
        }

        scan_limit = min(len(df_raw), 40)
        totals_row_idx = -1
        totals_col_indices: dict[str, int] = {}

        for r in range(scan_limit):
            row_vals = [df_raw.iloc[r, c] for c in range(len(df_raw.columns))]

            for c, val in enumerate(row_vals):
                if pd.isna(val):
                    continue
                s = str(val).strip()

                for field in self.METADATA_FIELDS:
                    if not meta[field] and field.lower() in s.lower():
                        parts = s.split(":", 1)
                        if len(parts) > 1 and parts[1].strip():
                            meta[field] = parts[1].strip()
                        else:
                            for c2 in range(c + 1, len(row_vals)):
                                if pd.notna(row_vals[c2]) and str(row_vals[c2]).strip():
                                    meta[field] = str(row_vals[c2]).strip()
                                    break

            # Quét tìm dòng header của các chỉ số tổng (NO. OF CARTONS, TOTAL QUANTITY...)
            row_text = " ".join(str(v).lower() for v in row_vals if pd.notna(v))
            if totals_row_idx == -1 and "carton" in row_text and any(k in row_text for k in ["net", "gross", "cubic", "quantity"]):
                totals_row_idx = r
                for c, val in enumerate(row_vals):
                    if pd.isna(val):
                        continue
                    vs = str(val).lower()
                    if "carton" in vs and "NO. OF CARTONS" not in totals_col_indices:
                        totals_col_indices["NO. OF CARTONS"] = c
                    elif "quantity" in vs and "TOTAL QUANTITY" not in totals_col_indices:
                        totals_col_indices["TOTAL QUANTITY"] = c
                    elif ("net weight" in vs or "ttl net" in vs) and "TTL NET WEIGHT" not in totals_col_indices:
                        totals_col_indices["TTL NET WEIGHT"] = c
                    elif "gross" in vs and "TTL GROSS WEIGHT" not in totals_col_indices:
                        totals_col_indices["TTL GROSS WEIGHT"] = c
                    elif "cubic" in vs and "TTL CUBIC" not in totals_col_indices:
                        totals_col_indices["TTL CUBIC"] = c

        # Đọc giá trị tổng từ dòng ngay bên dưới dòng header
        if totals_row_idx != -1 and totals_row_idx + 1 < len(df_raw):
            val_row = df_raw.iloc[totals_row_idx + 1]
            for key, c_idx in totals_col_indices.items():
                if c_idx < len(val_row) and pd.notna(val_row.iloc[c_idx]):
                    val_num = coerce_numeric(pd.Series([val_row.iloc[c_idx]])).iloc[0]
                    meta[key] = val_num if pd.notna(val_num) else val_row.iloc[c_idx]

        return meta

    def _parse_packing_detail(
        self,
        df_raw: pd.DataFrame,
        warnings: list[str],
    ) -> pd.DataFrame:
        """
        Phân tích bảng chi tiết sản phẩm / đóng thùng trong sheet P.List.
        """
        header_idx = find_header_row(df_raw, self.DETAIL_HEADER_KEYWORDS, min_match=3)
        if header_idx == -1:
            warnings.append("⚠️ P.List: Không tìm thấy header bảng chi tiết (SEW, ASN, PO...).")
            return pd.DataFrame()

        df = df_raw.copy()
        raw_cols = df.iloc[header_idx].values
        clean_cols = []
        for i, v in enumerate(raw_cols):
            if pd.notna(v):
                # Làm sạch khoảng trắng & dấu xuống dòng
                s = re.sub(r"\s+", " ", str(v)).strip()
                clean_cols.append(s)
            else:
                clean_cols.append(f"Col_{i}")

        df.columns = clean_cols
        df = df.iloc[header_idx + 1:].reset_index(drop=True)

        # Lọc dòng: dừng hoặc loại bỏ khi gặp dòng tổng hợp hoặc rỗng
        valid_rows: list[int] = []
        for idx in range(len(df)):
            row = df.iloc[idx]
            row_str = " ".join(str(v) for v in row.values if pd.notna(v))
            if not row_str.strip():
                continue
            if re.search(r"\b(MEAS|TOTAL\s*CTNS|TTL\s*MEAS|GRAND\s*TOTAL)\b", row_str, re.IGNORECASE):
                break
            valid_rows.append(idx)

        df = df.iloc[valid_rows].reset_index(drop=True)

        # Coerce numeric cho các cột số
        for col in df.columns:
            cn = normalize_col_name(col)
            if any(k in cn for k in ["quantity", "carton", "g.w", "n.w", "cbm", "price", "amount"]):
                df[col] = coerce_numeric(df[col])

        return df

    def _find_plist_sheet(self, sheet_names: list[str]) -> Optional[str]:
        """Tìm sheet P.List hoặc tương tự."""
        for sn in sheet_names:
            s_low = normalize_col_name(sn)
            if "p.list" in s_low or "plist" in s_low or "packing" in s_low:
                return sn
        return None

    def parse(
        self, files: list[Any],
    ) -> tuple[list[dict[str, Any]], list[str]]:
        """
        Parse danh sách các file SI & Packing List.

        Parameters
        ----------
        files : list[Any]
            Danh sách đối tượng UploadedFile hoặc đường dẫn file.

        Returns
        -------
        tuple[list[dict], list[str]]
            (danh sách kết quả parsed của từng file SI, danh sách cảnh báo).
        """
        warnings: list[str] = []
        results: list[dict[str, Any]] = []

        if not files:
            return results, warnings

        for f in files:
            try:
                raw_bytes, filename = _read_bytes(f)
            except Exception as e:
                warnings.append(f"❌ Không thể đọc file SI: {e}")
                continue

            try:
                sheets_dict, read_warns = safe_read_excel(raw_bytes, filename)
                warnings.extend(read_warns)

                if sheets_dict is None or not sheets_dict:
                    warnings.append(f"❌ [{filename}] Không thể parse file SI.")
                    continue

                available = list(sheets_dict.keys())
                sheet1_df = pd.DataFrame()
                meta_dict: dict[str, Any] = {}
                detail_df = pd.DataFrame()

                # Sheet1
                for sn in available:
                    if normalize_col_name(sn) in ("sheet1", "sheet 1"):
                        try:
                            sheet1_df = self._parse_sheet1(sheets_dict[sn], warnings)
                        except Exception as e:
                            warnings.append(f"⚠️ [{filename}] Lỗi tại Sheet1: {e}")
                        break

                # P.List
                plist_sn = self._find_plist_sheet(available)
                if plist_sn and plist_sn in sheets_dict:
                    try:
                        df_plist = sheets_dict[plist_sn]
                        meta_dict = self._extract_metadata(df_plist)
                        detail_df = self._parse_packing_detail(df_plist, warnings)
                    except Exception as e:
                        warnings.append(f"⚠️ [{filename}] Lỗi tại sheet '{plist_sn}': {e}")
                else:
                    warnings.append(f"⚠️ [{filename}] Không tìm thấy sheet P.List.")

                # Trích xuất ASN chính để hỗ trợ cross-module match
                primary_asn = ""
                if not detail_df.empty and "ASN" in detail_df.columns:
                    valid_asns = detail_df["ASN"].dropna().astype(str).tolist()
                    if valid_asns:
                        primary_asn = valid_asns[0]

                record: dict[str, Any] = {
                    "filename": filename,
                    "sheet1_summary": sheet1_df,
                    "packing_metadata": meta_dict,
                    "packing_detail": detail_df,
                    # Thuộc tính tiện ích mở rộng
                    "ASN": primary_asn,
                    "Shipper": meta_dict.get("Shipper", ""),
                    "Consignee": meta_dict.get("Consignee", ""),
                    "Port of Loading": meta_dict.get("Port of Loading", ""),
                    "Final Destination": meta_dict.get("Final Destination", ""),
                    "Carrier": meta_dict.get("Carrier", ""),
                    "TOTAL_CARTONS": meta_dict.get("NO. OF CARTONS"),
                    "TOTAL_QUANTITY": meta_dict.get("TOTAL QUANTITY"),
                    "TTL_NET_WEIGHT": meta_dict.get("TTL NET WEIGHT"),
                    "TTL_GROSS_WEIGHT": meta_dict.get("TTL GROSS WEIGHT"),
                    "TTL_GROSS": meta_dict.get("TTL GROSS WEIGHT"),
                    "TTL_CUBIC": meta_dict.get("TTL CUBIC"),
                }
                results.append(record)

            except Exception as e:
                warnings.append(f"❌ [{filename}] Lỗi xử lý SI tổng thể: {e}")
                continue

        return results, warnings


# ============================================================================
# 4a. TrucksheetParser – "Trucksheet_…" files (Nhóm 4a)
# ============================================================================

class TrucksheetParser:
    """
    Parser cho file Trucksheet (Nhóm 4a).

    Đặc điểm:
      - Header info:
        * Booking No: Lấy từ regex tên file + các ô trong sheet.
        * VENDOR NAME, CONSIGNEE NAME: Bóc tách từ phần đầu.
        * Truck Plate Number: Số biển kiểm soát xe (ví dụ: 98H-07087).
        * Seal numbers: Toàn bộ các số seal nếu có nhiều seal (ví dụ: A8968515, A8968540).
      - Cargo detail table (từ row 10-12 trở đi):
        Booking No, PO#, NO. OF CARTON, CBM, SO#, ASN.
    """

    _RE_BOOKING_FN = re.compile(r"Trucksheet[_\s]*([A-Za-z0-9\-]+)", re.IGNORECASE)
    _RE_PLATE = re.compile(r"[\d]{2}[A-Z]\d?[\-\s]?\d{4,5}", re.IGNORECASE)
    _RE_SEAL = re.compile(r"\b([A-Z]\d{6,8})\b")

    CARGO_COLUMNS: list[str] = [
        "Booking No", "PO#", "NO. OF CARTON", "CBM", "SO#", "ASN"
    ]

    def _extract_header_info(
        self,
        df_raw: pd.DataFrame,
        filename: str,
    ) -> dict[str, Any]:
        """
        Trích xuất thông tin hành chính của chuyến xe: Booking No, Vendor, Consignee,
        Biển số xe, và danh sách Seal numbers.
        """
        info: dict[str, Any] = {
            "Booking No": "",
            "VENDOR NAME": "",
            "CONSIGNEE NAME": "",
            "Truck Plate Number": "",
            "Seal numbers": [],
        }

        # Trích xuất booking từ tên file trước
        m_fn = self._RE_BOOKING_FN.search(filename)
        if m_fn:
            info["Booking No"] = m_fn.group(1).strip()

        scan_limit = min(len(df_raw), 15)
        seals: list[str] = []

        for r in range(scan_limit):
            row_vals = [df_raw.iloc[r, c] for c in range(len(df_raw.columns))]

            for c, val in enumerate(row_vals):
                if pd.isna(val):
                    continue
                s = str(val).strip()

                # VENDOR NAME
                if re.search(r"vendor\s*name|tên\s*nhà\s*máy", s, re.IGNORECASE) and not info["VENDOR NAME"]:
                    parts = re.split(r"[:\-]", s, 1)
                    if len(parts) > 1 and parts[1].strip():
                        info["VENDOR NAME"] = parts[1].strip()
                    else:
                        for c2 in range(c + 1, len(row_vals)):
                            if pd.notna(row_vals[c2]) and str(row_vals[c2]).strip():
                                info["VENDOR NAME"] = str(row_vals[c2]).strip()
                                break

                # CONSIGNEE NAME
                if re.search(r"consignee\s*name|consignee", s, re.IGNORECASE) and not info["CONSIGNEE NAME"]:
                    parts = re.split(r"[:\-]", s, 1)
                    if len(parts) > 1 and parts[1].strip():
                        info["CONSIGNEE NAME"] = parts[1].strip()
                    else:
                        for c2 in range(c + 1, len(row_vals)):
                            if pd.notna(row_vals[c2]) and str(row_vals[c2]).strip():
                                info["CONSIGNEE NAME"] = str(row_vals[c2]).strip()
                                break

                # Truck Plate Number (Biển số xe)
                if re.search(r"truck\s*plate|số\s*xe|biển\s*số", s, re.IGNORECASE) and not info["Truck Plate Number"]:
                    # Tìm cell xung quanh (cùng dòng, hoặc 1-2 dòng bên dưới)
                    for r_offset in (0, 1, 2):
                        if r + r_offset < len(df_raw):
                            for c_search in range(len(df_raw.columns)):
                                cand_val = str(df_raw.iloc[r + r_offset, c_search]).strip()
                                m_plate = self._RE_PLATE.search(cand_val)
                                if m_plate:
                                    info["Truck Plate Number"] = m_plate.group(0)
                                    break
                            if info["Truck Plate Number"]:
                                break

                # Seal numbers
                if re.search(r"seal\s*number|số\s*seal|seal", s, re.IGNORECASE):
                    # Quét khu vực xung quanh để thu thập tất cả seal
                    for r_offset in range(0, 4):
                        if r + r_offset < len(df_raw):
                            for c_search in range(len(df_raw.columns)):
                                v_seal = str(df_raw.iloc[r + r_offset, c_search]).strip()
                                m_s = self._RE_SEAL.search(v_seal)
                                if m_s and m_s.group(1) not in seals:
                                    seals.append(m_s.group(1))

        info["Seal numbers"] = seals
        info["Seal_Numbers_Str"] = "; ".join(seals) if seals else ""
        return info

    def _extract_cargo_detail(
        self,
        df_raw: pd.DataFrame,
        default_booking: str,
        warnings: list[str],
    ) -> pd.DataFrame:
        """
        Phân tích bảng chi tiết hàng hóa (rows 10-12 onward):
        Booking No, PO#, NO. OF CARTON, CBM, SO#, ASN.
        """
        # Xác định dòng bắt đầu dữ liệu bằng cách quét các dòng từ row 9 đến 15
        start_row = -1
        col_indices: dict[str, int] = {}

        for r in range(8, min(16, len(df_raw))):
            row_vals = [df_raw.iloc[r, c] for c in range(len(df_raw.columns))]
            row_strs = [str(x).strip().lower() for x in row_vals if pd.notna(x)]

            # Kiểm tra dòng header (hỗ trợ cả typo 'bokoing no.')
            matched = sum(
                1 for kw in ["booking", "bokoing", "po", "carton", "cbm", "so", "asn", "remark"]
                if any(kw in s for s in row_strs)
            )
            if matched >= 2:
                # Tìm thấy dòng header (header gộp 2 tầng r và r+1)
                start_row = r + 1
                if r + 1 < len(df_raw):
                    next_strs = [str(x).strip().lower() for x in df_raw.iloc[r + 1].values if pd.notna(x)]
                    if any("po#" in s or "carton" in s or "cbm" in s for s in next_strs):
                        start_row = r + 2

                # Ánh xạ cột từ các dòng header r và r+1
                for r_hdr in range(r, min(start_row, len(df_raw))):
                    for c_idx in range(len(df_raw.columns)):
                        val = df_raw.iloc[r_hdr, c_idx]
                        if pd.isna(val):
                            continue
                        vs = normalize_col_name(str(val))
                        if ("booking" in vs or "bokoing" in vs) and "Booking No" not in col_indices:
                            col_indices["Booking No"] = c_idx
                        elif "po#" in vs or vs == "po" or "số po" in vs:
                            col_indices["PO#"] = c_idx
                        elif "carton" in vs or "kiện" in vs or "thùng" in vs:
                            col_indices["NO. OF CARTON"] = c_idx
                        elif "cbm" in vs or "số khối" in vs:
                            col_indices["CBM"] = c_idx
                        elif "so#" in vs or vs == "so":
                            col_indices["SO#"] = c_idx
                        elif "asn" in vs or "remark" in vs or "ghi chú" in vs or "chi chú" in vs:
                            col_indices["ASN"] = c_idx
                break

        # Nếu không tìm thấy header, fallback sang mapping mặc định mẫu nhà máy:
        # Col 1: Booking No, Col 2: PO#, Col 3: NO. OF CARTON, Col 4: CBM, Col 5: SO#, Col 6: ASN (REMARK)
        if start_row == -1:
            start_row = 13
        if len(col_indices) < 3:
            col_indices = {
                "Booking No": 1,
                "PO#": 2,
                "NO. OF CARTON": 3,
                "CBM": 4,
                "SO#": 5,
                "ASN": 6,
            }

        rows_data: list[dict[str, Any]] = []
        for r in range(start_row, len(df_raw)):
            row = df_raw.iloc[r]
            row_str = " ".join(str(v) for v in row.values if pd.notna(v))
            if not row_str.strip():
                continue
            if re.search(r"\b(TOTAL|TỔNG|GRAND\s*TOTAL|FACTORY'S\s*SIGNATURE|TRUCKER'S)\b", row_str, re.IGNORECASE):
                break

            # Kiểm tra dòng dữ liệu: Cột đầu tiên (NO #) phải là số nguyên 1, 2, 3...
            c0 = row.iloc[0] if len(row) > 0 else None
            if pd.isna(c0):
                continue
            c0_str = str(c0).strip()
            is_int_idx = False
            try:
                val_int = int(float(c0_str))
                if val_int > 0:
                    is_int_idx = True
            except (ValueError, TypeError):
                is_int_idx = False

            if not is_int_idx:
                continue

            record: dict[str, Any] = {}
            for col_name, c_idx in col_indices.items():
                record[col_name] = row.iloc[c_idx] if c_idx < len(row) else None

            # Điền fallback booking no
            if not record.get("Booking No") or pd.isna(record.get("Booking No")):
                record["Booking No"] = default_booking

            # Bỏ qua nếu PO# và ASN đều rỗng
            po_val = str(record.get("PO#", "")).strip()
            asn_val = str(record.get("ASN", "")).strip()
            if (not po_val or po_val == "nan") and (not asn_val or asn_val == "nan"):
                continue

            rows_data.append(record)

        if not rows_data:
            return pd.DataFrame(columns=self.CARGO_COLUMNS)

        df_cargo = pd.DataFrame(rows_data)
        for c in self.CARGO_COLUMNS:
            if c not in df_cargo.columns:
                df_cargo[c] = None

        df_cargo["NO. OF CARTON"] = coerce_numeric(df_cargo["NO. OF CARTON"])
        df_cargo["CBM"] = coerce_numeric(df_cargo["CBM"])
        return df_cargo[self.CARGO_COLUMNS]

    def parse(
        self, files: list[Any],
    ) -> tuple[list[dict[str, Any]], list[str]]:
        """
        Parse danh sách file Trucksheet.

        Parameters
        ----------
        files : list[Any]
            Danh sách đối tượng UploadedFile hoặc đường dẫn file.

        Returns
        -------
        tuple[list[dict], list[str]]
            (danh sách kết quả parsed của từng Trucksheet, danh sách cảnh báo).
        """
        warnings: list[str] = []
        results: list[dict[str, Any]] = []

        if not files:
            return results, warnings

        for f in files:
            try:
                raw_bytes, filename = _read_bytes(f)
            except Exception as e:
                warnings.append(f"❌ Không thể đọc file Trucksheet: {e}")
                continue

            try:
                sheets_dict, read_warns = safe_read_excel(raw_bytes, filename)
                warnings.extend(read_warns)

                if sheets_dict is None or not sheets_dict:
                    warnings.append(f"❌ [{filename}] Không thể parse Trucksheet.")
                    continue

                # Chọn sheet chứa dữ liệu chính (thường là 'Trucksheet' hoặc sheet có data lớn nhất)
                target_sheet = None
                for sn, df in sheets_dict.items():
                    if "truck" in sn.lower():
                        target_sheet = df
                        break
                if target_sheet is None:
                    # Lấy sheet có số dòng > 0 đầu tiên
                    for df in sheets_dict.values():
                        if not df.empty:
                            target_sheet = df
                            break

                if target_sheet is None or target_sheet.empty:
                    warnings.append(f"⚠️ [{filename}] Sheet Trucksheet rỗng.")
                    continue

                header_info = self._extract_header_info(target_sheet, filename)
                cargo_df = self._extract_cargo_detail(
                    target_sheet, header_info.get("Booking No", ""), warnings
                )

                record: dict[str, Any] = {
                    "filename": filename,
                    "header_info": header_info,
                    "cargo_detail": cargo_df,
                    # Thuộc tính tiện ích mở rộng
                    "Booking No": header_info.get("Booking No", ""),
                    "VENDOR NAME": header_info.get("VENDOR NAME", ""),
                    "CONSIGNEE NAME": header_info.get("CONSIGNEE NAME", ""),
                    "Truck Plate Number": header_info.get("Truck Plate Number", ""),
                    "Truck_Plate_Number": header_info.get("Truck Plate Number", ""),
                    "Seal numbers": header_info.get("Seal numbers", []),
                    "Seal_Numbers_Str": header_info.get("Seal_Numbers_Str", ""),
                }
                results.append(record)

            except Exception as e:
                warnings.append(f"❌ [{filename}] Lỗi xử lý Trucksheet tổng thể: {e}")
                continue

        return results, warnings


# ============================================================================
# 4b. VGMParser – "VGM_Form_…" files (Nhóm 4b)
# ============================================================================

class VGMParser:
    """
    Parser cho file Verified Gross Mass (VGM Form) (Nhóm 4b).

    Đặc điểm:
      - Trích xuất thông tin từ Section 2:
        Shipper, Booking No, Outer package, Qty, Total NW, Total GW, VGM (KG).
    """

    SEARCH_FIELDS: list[str] = [
        "Shipper", "Booking No", "Outer package",
        "Qty", "Total NW", "Total GW", "VGM (KG)"
    ]

    def _extract_vgm_info(
        self,
        df_raw: pd.DataFrame,
        filename: str,
    ) -> dict[str, Any]:
        """
        Trích xuất thông tin xác nhận khối lượng VGM từ Section 2.
        """
        info: dict[str, Any] = {
            "Shipper": "",
            "Booking No": "",
            "Outer package": "",
            "Qty": None,
            "Total NW": None,
            "Total GW": None,
            "VGM (KG)": None,
        }

        # 1. Trích xuất Shipper ở phần đầu form
        for r in range(min(12, len(df_raw))):
            row_vals = [df_raw.iloc[r, c] for c in range(len(df_raw.columns))]
            for c, val in enumerate(row_vals):
                if pd.isna(val):
                    continue
                s = str(val).strip()
                if re.search(r"shipper|người\s*gửi\s*hàng", s, re.IGNORECASE) and not info["Shipper"]:
                    parts = re.split(r"[:\-]", s, 1)
                    if len(parts) > 1 and parts[1].strip():
                        info["Shipper"] = parts[1].strip()
                    else:
                        for c2 in range(c + 1, len(row_vals)):
                            if pd.notna(row_vals[c2]) and str(row_vals[c2]).strip():
                                info["Shipper"] = str(row_vals[c2]).strip()
                                break

        # 2. Tìm bảng Section 2
        header_idx = -1
        col_map: dict[str, int] = {}
        target_headers = [
            ("Outer package", ["outer package", "loại bao bì"]),
            ("Qty", ["qty", "quantity", "số lượng"]),
            ("Total NW", ["total nw", "net weight", "khối lượng tịnh"]),
            ("Total GW", ["total gw", "gross weight", "khối lượng cả bì"]),
            ("VGM (KG)", ["vgm", "verified gross mass", "xác nhận khối lượng"]),
            ("Booking No", ["booking", "bkg"]),
        ]

        for r in range(min(25, len(df_raw))):
            row_strs = [str(df_raw.iloc[r, c]).strip().lower() for c in range(len(df_raw.columns)) if pd.notna(df_raw.iloc[r, c])]
            matches = sum(1 for _, kws in target_headers if any(any(kw in s for kw in kws) for s in row_strs))
            if matches >= 3:
                header_idx = r
                for c in range(len(df_raw.columns)):
                    v = str(df_raw.iloc[r, c]).strip().lower() if pd.notna(df_raw.iloc[r, c]) else ""
                    for std_name, kws in target_headers:
                        if std_name not in col_map and any(kw in v for kw in kws):
                            col_map[std_name] = c
                break

        # 3. Đọc dữ liệu từ dòng đầu tiên dưới header
        if header_idx != -1 and header_idx + 1 < len(df_raw):
            data_row = df_raw.iloc[header_idx + 1]

            if "Outer package" in col_map:
                c_idx = col_map["Outer package"]
                info["Outer package"] = str(data_row.iloc[c_idx]).strip() if pd.notna(data_row.iloc[c_idx]) else ""

            if "Qty" in col_map:
                val = data_row.iloc[col_map["Qty"]]
                info["Qty"] = coerce_numeric(pd.Series([val])).iloc[0] if pd.notna(val) else None

            if "Total NW" in col_map:
                val = data_row.iloc[col_map["Total NW"]]
                info["Total NW"] = coerce_numeric(pd.Series([val])).iloc[0] if pd.notna(val) else None

            if "Total GW" in col_map:
                val = data_row.iloc[col_map["Total GW"]]
                info["Total GW"] = coerce_numeric(pd.Series([val])).iloc[0] if pd.notna(val) else None

            if "VGM (KG)" in col_map:
                val = data_row.iloc[col_map["VGM (KG)"]]
                info["VGM (KG)"] = coerce_numeric(pd.Series([val])).iloc[0] if pd.notna(val) else None

            if "Booking No" in col_map:
                c_idx = col_map["Booking No"]
                bkg_val = str(data_row.iloc[c_idx]).strip() if pd.notna(data_row.iloc[c_idx]) else ""
                info["Booking No"] = bkg_val

        # Fallback Booking No từ tên file nếu chưa có
        if not info["Booking No"]:
            m_bk = re.search(r"(\b\d{10,16}\b)", filename)
            if m_bk:
                info["Booking No"] = m_bk.group(1)

        return info

    def parse(
        self, files: list[Any],
    ) -> tuple[list[dict[str, Any]], list[str]]:
        """
        Parse danh sách các file VGM Form.

        Parameters
        ----------
        files : list[Any]
            Danh sách đối tượng UploadedFile hoặc đường dẫn file.

        Returns
        -------
        tuple[list[dict], list[str]]
            (danh sách kết quả parsed của từng file VGM, danh sách cảnh báo).
        """
        warnings: list[str] = []
        results: list[dict[str, Any]] = []

        if not files:
            return results, warnings

        for f in files:
            try:
                raw_bytes, filename = _read_bytes(f)
            except Exception as e:
                warnings.append(f"❌ Không thể đọc file VGM: {e}")
                continue

            try:
                sheets_dict, read_warns = safe_read_excel(raw_bytes, filename)
                warnings.extend(read_warns)

                if sheets_dict is None or not sheets_dict:
                    warnings.append(f"❌ [{filename}] Không thể parse VGM form.")
                    continue

                first_sheet = None
                for df in sheets_dict.values():
                    if not df.empty:
                        first_sheet = df
                        break

                if first_sheet is None or first_sheet.empty:
                    warnings.append(f"⚠️ [{filename}] Nội dung sheet VGM rỗng.")
                    continue

                vgm_info = self._extract_vgm_info(first_sheet, filename)

                record: dict[str, Any] = {
                    "filename": filename,
                    "vgm_info": vgm_info,
                    # Thuộc tính tiện ích mở rộng
                    "Shipper": vgm_info["Shipper"],
                    "Booking No": vgm_info["Booking No"],
                    "Outer package": vgm_info["Outer package"],
                    "Qty": vgm_info["Qty"],
                    "Total NW": vgm_info["Total NW"],
                    "Total GW": vgm_info["Total GW"],
                    "Total_GW": vgm_info["Total GW"],
                    "VGM (KG)": vgm_info["VGM (KG)"],
                    "VGM_KG": vgm_info["VGM (KG)"],
                }
                results.append(record)

            except Exception as e:
                warnings.append(f"❌ [{filename}] Lỗi xử lý VGM tổng thể: {e}")
                continue

        return results, warnings


# ============================================================================
# 5. MarketDictParser – "Market detail update" (Nhóm 5)
# ============================================================================

class MarketDictParser:
    """
    Parser cho file 'Market detail update - Supplier...xlsx' (Nhóm 5).

    Đặc điểm:
      - Đọc các sheet: Market Detail, Forwarder per port and market, ship details.
      - Header nằm tại row index 1 (hoặc dòng 2-3 tùy sheet).
      - Lưu dưới dạng cơ sở dữ liệu tra cứu theo:
        * Dash code (-OP, -IN, -10, -00, -51, -52, -20...)
        * Destination / Warehouse Code.
    """

    TARGET_SHEETS: list[str] = [
        "Market Detail",
        "Forwarder per port and market",
        "Forwarder per port & market",
        "ship details",
    ]

    def _standardize_dash(self, val: Any) -> str:
        """Chuẩn hóa giá trị dash code (ví dụ '00' -> '-00', '-10' -> '-10')."""
        if pd.isna(val):
            return ""
        s = str(val).strip().upper()
        if not s:
            return ""
        if not s.startswith("-") and re.match(r"^[A-Z0-9]{2,3}$", s):
            return f"-{s}"
        return s

    def _parse_market_sheet(
        self,
        df_raw: pd.DataFrame,
        sheet_name: str,
        warnings: list[str],
    ) -> pd.DataFrame:
        """
        Phân tích 1 sheet trong file Market Detail.
        """
        if len(df_raw) < 2:
            warnings.append(f"⚠️ Sheet Market '{sheet_name}' quá ít dòng.")
            return pd.DataFrame()

        # Tìm dòng header chứa 'Dash', 'Market', 'Warehouse', 'Destination'
        header_idx = find_header_row(
            df_raw, ["Dash", "Market", "Warehouse", "Destination"], min_match=2
        )
        if header_idx == -1:
            header_idx = 1 if len(df_raw) > 1 else 0

        df = df_raw.copy()
        raw_cols = [
            str(v).strip() if pd.notna(v) else f"Col_{i}"
            for i, v in enumerate(df.iloc[header_idx].values)
        ]
        df.columns = make_unique_columns(raw_cols)
        df = df.iloc[header_idx + 1:].reset_index(drop=True)
        df = df.dropna(how="all")

        if df.empty:
            return df

        # Chuẩn hóa cột dash_code
        dash_col = None
        for c in df.columns:
            cn = normalize_col_name(c)
            if cn in ("dash", "dash code", "dash_code", "dash#"):
                dash_col = c
                break

        if dash_col:
            df["dash_code"] = df[dash_col].apply(self._standardize_dash)
        else:
            # Thử tìm cột Style nếu có
            style_col = None
            for c in df.columns:
                if "style" in normalize_col_name(c):
                    style_col = c
                    break
            df["dash_code"] = df[style_col].apply(extract_dash_code) if style_col else ""

        return df

    def parse(
        self, files: list[Any],
    ) -> tuple[dict[str, pd.DataFrame], list[str]]:
        """
        Parse danh sách các file Market detail update.

        Parameters
        ----------
        files : list[Any]
            Danh sách đối tượng UploadedFile hoặc đường dẫn file.

        Returns
        -------
        tuple[dict[str, pd.DataFrame], list[str]]
            (dict tên sheet -> DataFrame, danh sách cảnh báo).
        """
        warnings: list[str] = []
        result: dict[str, pd.DataFrame] = {}

        if not files:
            return result, warnings

        for f in files:
            try:
                raw_bytes, filename = _read_bytes(f)
            except Exception as e:
                warnings.append(f"❌ Không thể đọc file Market detail: {e}")
                continue

            try:
                sheets_dict, read_warns = safe_read_excel(raw_bytes, filename)
                warnings.extend(read_warns)

                if sheets_dict is None or not sheets_dict:
                    warnings.append(f"❌ [{filename}] Không thể parse file Market detail.")
                    continue

                available = list(sheets_dict.keys())

                for target_name in self.TARGET_SHEETS:
                    for sn in available:
                        # Chuẩn hóa tên sheet để so khớp '&' và 'and'
                        norm_sn = normalize_col_name(sn).replace("&", "and")
                        norm_target = normalize_col_name(target_name).replace("&", "and")

                        if norm_sn == norm_target:
                            clean_key = "Forwarder per port and market" if "forwarder" in norm_target else target_name.strip()
                            if clean_key in result:
                                break  # Đã có sheet này
                            try:
                                df = self._parse_market_sheet(sheets_dict[sn], sn, warnings)
                                if not df.empty:
                                    result[clean_key] = df
                            except Exception as e:
                                warnings.append(f"⚠️ [{filename}] Lỗi tại sheet '{sn}': {e}")
                            break

            except Exception as e:
                warnings.append(f"❌ [{filename}] Lỗi xử lý Market detail tổng thể: {e}")
                continue

        return result, warnings
