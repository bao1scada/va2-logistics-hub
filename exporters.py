"""
exporters.py — Excel Export Module for Lacoste VA2 Logistics Automation Platform.
================================================================================
Provides professional, multi-sheet Excel report generation with openpyxl styling
for Streamlit download buttons. All public functions return raw bytes via
io.BytesIO so they can be handed straight to `st.download_button(data=..., ...)`.

Sheets produced by `export_master_report`:
    0_Tong_Quan                — Executive summary metrics
    1_Master_Cho_Xuat          — Full hàng chờ xuất master table with NOTED extraction
    2_Danh_Sach_Xe_Tai_Xe      — Driver & vehicle list for today
    3_Canh_Bao_Sai_Lech        — All mismatches from reconciliation
    4_Theo_Doi_Booking_CO      — Booking compliance + CO/REX/EUR1 checklist
    5_Tong_Hop_WIP_OTD         — WIP progress + delay reasons

Form Helpers:
    generate_trucksheet_excel  — Pre-filled Trucksheet template
    generate_vgm_excel         — Pre-filled VGM template
"""

from __future__ import annotations

import datetime
import io
import re
import warnings
from typing import Any, List, Optional, Set, Tuple, Union

import pandas as pd
from openpyxl import Workbook

# Tắt các cảnh báo không gây lỗi (UserWarning) của openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Side,
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# ──────────────────────────────────────────────────────────────────────────────
# Styling Constants (Colors, Fonts, Fills, Borders)
# ──────────────────────────────────────────────────────────────────────────────

_COLOR_HEADER_NAVY = "1F4E79"
_COLOR_ALT_BLUE = "D6E4F7"
_COLOR_WHITE = "FFFFFF"
_COLOR_WARN_LIGHT_RED = "FFCCCC"
_COLOR_WARN_DARK_RED = "9C0006"
_COLOR_BORDER_GRAY = "BFBFBF"

# Tab colors (hex without '#')
_TAB_GREEN = "00B050"   # Master / Vehicle
_TAB_RED = "FF0000"     # Warnings / Mismatches
_TAB_ORANGE = "FFC000"  # Tracking / Compliance
_TAB_PURPLE = "7030A0"  # WIP / OTD
_TAB_BLUE = "4472C4"    # Form templates (Trucksheet, VGM)

# Fonts
_FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_FONT_DATA = Font(name="Calibri", size=10, bold=False, color="000000")
_FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
_FONT_WARN = Font(name="Calibri", size=10, bold=True, color=_COLOR_WARN_DARK_RED)
_FONT_TITLE = Font(name="Calibri", size=14, bold=True, color=_COLOR_HEADER_NAVY)
_FONT_SUBTITLE = Font(name="Calibri", size=11, italic=True, bold=True, color=_COLOR_HEADER_NAVY)
_FONT_SECTION = Font(name="Calibri", size=11, bold=True, color="000000")
_FONT_LABEL = Font(name="Calibri", size=10, bold=True, color="333333")
_FONT_MUTED = Font(name="Calibri", size=9, italic=True, color="555555")

# Fills
_FILL_HEADER = PatternFill(start_color=_COLOR_HEADER_NAVY, end_color=_COLOR_HEADER_NAVY, fill_type="solid")
_FILL_ALT_A = PatternFill(start_color=_COLOR_ALT_BLUE, end_color=_COLOR_ALT_BLUE, fill_type="solid")
_FILL_ALT_B = PatternFill(start_color=_COLOR_WHITE, end_color=_COLOR_WHITE, fill_type="solid")
_FILL_WARN = PatternFill(start_color=_COLOR_WARN_LIGHT_RED, end_color=_COLOR_WARN_LIGHT_RED, fill_type="solid")
_FILL_TOTAL = PatternFill(start_color=_COLOR_ALT_BLUE, end_color=_COLOR_ALT_BLUE, fill_type="solid")

# Borders
_THIN_SIDE = Side(style="thin", color=_COLOR_BORDER_GRAY)
_BORDER_DATA = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_BORDER_TOTAL = Border(
    left=_THIN_SIDE,
    right=_THIN_SIDE,
    top=Side(style="thin", color="000000"),
    bottom=Side(style="double", color="000000"),
)

# Number / Date Formats
_FMT_INTEGER = "#,##0"
_FMT_DECIMAL = "#,##0.00"
_FMT_CBM = "#,##0.000"
_FMT_DATE = "DD/MM/YYYY"


# ──────────────────────────────────────────────────────────────────────────────
# NOTED Column Fallback Parser (Ensures self-contained robustness)
# ──────────────────────────────────────────────────────────────────────────────

_RE_TAI_XE = re.compile(
    r"(?:Tlx|Tài\s*xế|TX)\s*[:\-]?\s*([A-ZÀ-Ỹa-zà-ỹ\s]{2,30}?)(?=\s*(?:Bks|Sdt|Số|$|\d|,|;))",
    re.IGNORECASE,
)
_RE_BIEN_SO = re.compile(
    r"(?:Bks\s*[:\-]?\s*)?([\d]{2}[A-Z]\d?[\-\s]?\d{4,5})",
    re.IGNORECASE,
)
_RE_SDT = re.compile(r"(?:Sdt\s*[:\-]?\s*)?(0[3-9]\d{8})")
_RE_CCCD = re.compile(r"(?:Số\s*cccd\s*[:\-]?\s*)?(\b\d{12}\b)", re.IGNORECASE)
_RE_CUA_XUAT = re.compile(r"Số\s*cửa\s*[:\-]?\s*(\d+)", re.IGNORECASE)
_RE_TAI_TRONG = re.compile(r"Tt\s*[:\-]?\s*([\d.,]+\s*[Tt]?)", re.IGNORECASE)
_RE_GHEP_XE = re.compile(r"(chung\s+xe\s+.*?(?:kiện|thùng|ctns?))", re.IGNORECASE)


def _safe_regex_extract(pattern: re.Pattern, text: str) -> str:
    """Safely search pattern in text and return captured group 1."""
    if not text:
        return ""
    m = pattern.search(text)
    return m.group(1).strip() if m else ""


def _extract_noted_series(series: pd.Series) -> pd.DataFrame:
    """Parse a NOTED series into 7 standardized columns."""
    records = []
    for val in series.fillna("").astype(str):
        records.append(
            {
                "Tai_Xe": _safe_regex_extract(_RE_TAI_XE, val),
                "Bien_So_Xe": _safe_regex_extract(_RE_BIEN_SO, val),
                "SDT_Tai_Xe": _safe_regex_extract(_RE_SDT, val),
                "CCCD": _safe_regex_extract(_RE_CCCD, val),
                "Cua_Xuat": _safe_regex_extract(_RE_CUA_XUAT, val),
                "Tai_Trong": _safe_regex_extract(_RE_TAI_TRONG, val),
                "Ghi_Chu_Ghep_Xe": _safe_regex_extract(_RE_GHEP_XE, val),
            }
        )
    return pd.DataFrame(records, index=series.index)


def _ensure_noted_extraction(df: pd.DataFrame | None) -> pd.DataFrame | None:
    """Ensure that master_cho_xuat contains the 7 extracted NOTED columns."""
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return df

    # If Tai_Xe is already present, extraction is already complete
    if "Tai_Xe" in df.columns:
        return df

    # Locate NOTED or equivalent column
    noted_col = None
    for col in df.columns:
        clean = str(col).strip().upper()
        if clean in ("NOTED", "NOTE", "GHI_CHU", "GHI CHÚ"):
            noted_col = col
            break

    if noted_col is None:
        return df

    try:
        # Try project's parse_noted_column from utils first
        try:
            from utils import parse_noted_column
            parsed = parse_noted_column(df[noted_col])
        except Exception:
            parsed = _extract_noted_series(df[noted_col])

        # Avoid column name collision
        cols_to_add = [c for c in parsed.columns if c not in df.columns]
        if cols_to_add:
            return pd.concat([df, parsed[cols_to_add]], axis=1)
        return df
    except Exception:
        return df


# ──────────────────────────────────────────────────────────────────────────────
# Helper Utilities (Type Checking, Value Coercion, Warning Detection)
# ──────────────────────────────────────────────────────────────────────────────

def _is_date_col_name(col_name: str) -> bool:
    """Check if a column name suggests a date/timestamp field."""
    norm = col_name.strip().lower()
    date_kw = ["crd", "etd", "eta", "date", "ngay", "ngày", "deadline", "crd_date"]
    return any(k in norm for k in date_kw)


def _is_cbm_col_name(col_name: str) -> bool:
    """Check if a column represents CBM (cubic meters)."""
    norm = col_name.strip().lower()
    return "cbm" in norm or "so_khoi" in norm


def _is_numeric_series(series: pd.Series) -> bool:
    """Return True if a Series has numeric dtype."""
    return pd.api.types.is_numeric_dtype(series)


def _is_date_series(series: pd.Series) -> bool:
    """Return True if a Series is datetime dtype or matches date column conventions."""
    if pd.api.types.is_datetime64_any_dtype(series):
        return True
    return _is_date_col_name(str(series.name or ""))


def _safe_str_len(val: Any) -> int:
    """Calculate maximum line length for cell width auto-fitting."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return 0
    try:
        lines = str(val).split("\n")
        return max(len(line) for line in lines)
    except Exception:
        return 0


def _is_warning_cell(col_name: str, val: Any, warn_columns: Optional[Set[str]] = None) -> bool:
    """
    Intelligently determine whether a cell represents an issue/warning.

    Highlights cells with problems (delays, errors, mismatches, non-zero deltas)
    while avoiding false positives on successful/normal values (OK, PASS, ĐẠT).
    """
    if val is None or pd.isna(val):
        return False

    val_str = str(val).strip()
    if not val_str or val_str in ("-", "--", "N/A", "nan", "None", "0"):
        # For delta columns, 0 is OK, so handled below
        if any(k in col_name.lower() for k in ["delta", "chenh_lech", "sai_lech"]):
            return False
        if not val_str or val_str in ("-", "--", "N/A", "nan", "None"):
            return False

    norm_col = col_name.strip().lower()
    val_upper = val_str.upper()

    # 0. Missing-document matrix: FALSE / "Không" means the document is missing
    if norm_col.startswith("has_"):
        return val is False or val_upper in ("FALSE", "0", "NO", "N", "KHÔNG", "KHONG")

    # 1. Obvious OK / Normal values are NEVER warnings
    safe_values = {
        "OK", "PASS", "PASSED", "ĐẠT", "DAT", "HOÀN THÀNH",
        "HOAN THANH", "COMPLETED", "NORMAL", "ĐÃ CÓ", "ĐÃ DUYỆT",
        "TRUE" if "is_ok" in norm_col else "",
    }
    if val_upper in safe_values:
        return False

    # 2. Delta / Difference columns: non-zero is an issue
    if any(k in norm_col for k in ["delta", "chenh_lech", "sai_lech", "diff"]):
        try:
            num = float(val_str.replace(",", ""))
            return abs(num) > 1e-4
        except (ValueError, TypeError):
            return True

    # 3. Explicit keywords indicating error, failure, delay, or discrepancy
    issue_keywords = [
        "FAIL", "ERROR", "LỖI", "MISMATCH", "SAI LỆCH", "SAI", "LỆCH",
        "CHÊNH LỆCH", "CHÊNH", "TRỄ", "DELAY", "LATE", "WARNING",
        "CẢNH BÁO", "CRITICAL", "NGHIÊM TRỌNG", "OVERLOAD", "QUÁ TẢI",
        "CHƯA CÓ", "CHƯA", "PENDING", "MISSING", "THIẾU", "KHÔNG KHỚP",
        "KHÔNG ĐẠT", "NOT OK", "NOK", "QUÁ HẠN", "TRỄ HẠN",
    ]
    if any(k in val_upper for k in issue_keywords):
        return True

    # 4. Specific alert/delay reason columns with non-empty content
    always_warn_col_kw = ["delay_reason", "ly_do_tre", "loai_sai_lech", "mismatch_type", "canh_bao", "warning"]
    if any(k in norm_col for k in always_warn_col_kw):
        return True

    # 5. Overloaded flag
    if norm_col in ("is_overloaded", "overloaded", "qua_tai"):
        if val is True or val_upper in ("TRUE", "1", "YES", "CÓ"):
            return True

    # 6. Explicitly passed warn_columns
    if warn_columns and col_name in warn_columns:
        if any(sc in norm_col for sc in ["status", "trang_thai"]):
            return val_upper not in safe_values
        return True

    return False


def _coerce_cell_value(
    val: Any,
    is_date: bool,
    is_numeric: bool,
    is_cbm: bool,
) -> Tuple[Any, Optional[str], Optional[str]]:
    """
    Coerce a pandas cell value to a suitable openpyxl object and formatting rule.

    Returns:
        (coerced_value, number_format_string, alignment_horizontal)
    """
    if val is None or pd.isna(val):
        return None, None, None

    # Boolean handling (e.g. has_cho_xuat / approved) — keep as TRUE/FALSE
    if pd.api.types.is_bool(val):
        return bool(val), None, "center"

    # Datetime handling
    if isinstance(val, pd.Timestamp):
        dt = val.to_pydatetime()
        if dt.hour == 0 and dt.minute == 0 and dt.second == 0:
            return dt.date(), _FMT_DATE, "center"
        return dt, _FMT_DATE, "center"

    if isinstance(val, datetime.datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            return val.date(), _FMT_DATE, "center"
        return val, _FMT_DATE, "center"

    if isinstance(val, datetime.date):
        return val, _FMT_DATE, "center"

    # String date parsing if date column
    if is_date and isinstance(val, str):
        trimmed = val.strip()
        if trimmed:
            try:
                parsed = pd.to_datetime(trimmed, dayfirst=True, errors="coerce")
                if not pd.isna(parsed):
                    return parsed.to_pydatetime().date(), _FMT_DATE, "center"
            except Exception:
                pass
        return trimmed, None, "center"

    # Numeric handling
    if isinstance(val, (int, float)):
        if isinstance(val, float):
            if is_cbm:
                return val, _FMT_CBM, "right"
            if abs(val - round(val)) < 1e-6:
                return int(round(val)), _FMT_INTEGER, "right"
            return val, _FMT_DECIMAL, "right"
        return int(val), _FMT_INTEGER, "right"

    # Try numeric string parse if numeric column
    if is_numeric and isinstance(val, str):
        trimmed = val.strip().replace(",", "")
        try:
            f = float(trimmed)
            if is_cbm:
                return f, _FMT_CBM, "right"
            if abs(f - round(f)) < 1e-6:
                return int(round(f)), _FMT_INTEGER, "right"
            return f, _FMT_DECIMAL, "right"
        except (ValueError, TypeError):
            pass

    return val, None, None


# ──────────────────────────────────────────────────────────────────────────────
# Public Worksheet Styling Engine
# ──────────────────────────────────────────────────────────────────────────────

def auto_fit_columns(ws: Worksheet, max_width: int = 50) -> None:
    """
    Auto-fit every column in an openpyxl Worksheet based on content width.

    Parameters
    ----------
    ws : Worksheet
        Worksheet whose column widths will be adjusted.
    max_width : int, optional
        Maximum column width cap in characters (default 50).
    """
    try:
        # Avoid considering cells that are part of multi-column merges (like headers/titles)
        multi_col_merged: Set[Tuple[int, int]] = set()
        for rng in ws.merged_cells.ranges:
            if rng.min_col != rng.max_col:
                for r in range(rng.min_row, rng.max_row + 1):
                    for c in range(rng.min_col, rng.max_col + 1):
                        multi_col_merged.add((r, c))

        for col_cells in ws.columns:
            if not col_cells:
                continue
            first_cell = col_cells[0]
            col_letter = get_column_letter(first_cell.column)

            best_len = 0
            for cell in col_cells:
                if (cell.row, cell.column) in multi_col_merged:
                    continue
                length = _safe_str_len(cell.value)
                if length > best_len:
                    best_len = length

            # Add padding and clamp between 10 and max_width
            adjusted_width = min(best_len + 3, max_width)
            ws.column_dimensions[col_letter].width = max(adjusted_width, 10)
    except Exception:
        # Fallback: set reasonable default width for all columns
        for col_idx in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col_idx)].width = 16


def style_dataframe_to_sheet(
    ws: Worksheet,
    df: pd.DataFrame,
    tab_color: str,
    warn_columns: Optional[List[str]] = None,
) -> None:
    """
    Write a pandas DataFrame into an openpyxl Worksheet with full corporate styling.

    Requirements enforced:
    - Header row: background #1F4E79, white bold font, freeze panes at row 2
    - Alternate row coloring: #D6E4F7 and white
    - Number columns: right-aligned, formatted #,##0 (or decimals for CBM/weight)
    - Date columns: center-aligned, formatted DD/MM/YYYY
    - Warning cells: background #FFCCCC (light red) with bold dark red text
    - Thin borders on all data cells
    - Auto-fit column widths capped at 50 chars

    Parameters
    ----------
    ws : Worksheet
        Target openpyxl worksheet.
    df : pd.DataFrame
        DataFrame to export.
    tab_color : str
        Six-character hex color code for worksheet tab.
    warn_columns : list[str] | None, optional
        Column names to check for warning conditions.
    """
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return

    warn_cols_set = set(warn_columns or [])
    ws.sheet_properties.tabColor = tab_color

    # ── 1. Write Header Row ──────────────────────────────────────────────
    ws.row_dimensions[1].height = 26
    for col_idx, col_name in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=col_idx, value=str(col_name))
        cell.fill = _FILL_HEADER
        cell.font = _FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER_DATA

    # Freeze panes at row 2 so headers remain visible when scrolling
    ws.freeze_panes = "A2"

    # ── 2. Detect column types ───────────────────────────────────────────
    date_cols: Set[int] = set()
    num_cols: Set[int] = set()
    cbm_cols: Set[int] = set()

    for col_idx, col_name in enumerate(df.columns, start=1):
        series = df[col_name]
        col_name_str = str(col_name)

        if _is_date_series(series):
            date_cols.add(col_idx)
        elif _is_numeric_series(series):
            num_cols.add(col_idx)

        if _is_cbm_col_name(col_name_str):
            cbm_cols.add(col_idx)

    # ── 3. Write Data Rows ───────────────────────────────────────────────
    for row_offset, (_, row_data) in enumerate(df.iterrows()):
        excel_row = row_offset + 2
        ws.row_dimensions[excel_row].height = 20
        alt_fill = _FILL_ALT_A if row_offset % 2 == 0 else _FILL_ALT_B

        for col_idx, raw_value in enumerate(row_data, start=1):
            col_name = str(df.columns[col_idx - 1])
            is_date = col_idx in date_cols
            is_num = col_idx in num_cols
            is_cbm = col_idx in cbm_cols

            val, fmt, horiz_align = _coerce_cell_value(raw_value, is_date, is_num, is_cbm)
            cell = ws.cell(row=excel_row, column=col_idx, value=val)

            # Base styling
            cell.font = _FONT_DATA
            cell.border = _BORDER_DATA
            cell.fill = alt_fill

            # Alignment and text wrapping for long content
            wrap_text = _safe_str_len(val) > 40 or ("\n" in str(val or ""))
            if horiz_align:
                cell.alignment = Alignment(horizontal=horiz_align, vertical="center", wrap_text=wrap_text)
            else:
                cell.alignment = Alignment(vertical="center", wrap_text=wrap_text)

            # Number formatting
            if fmt:
                cell.number_format = fmt

            # Warning cell highlighting
            if _is_warning_cell(col_name, val, warn_cols_set):
                cell.fill = _FILL_WARN
                cell.font = _FONT_WARN

    # ── 4. Auto-fit column widths ────────────────────────────────────────
    auto_fit_columns(ws, max_width=50)

    # ── 5. Usability: filter, print titles & page setup ─────────────────
    try:
        last_col = get_column_letter(max(1, len(df.columns)))
        last_row = max(1, len(df) + 1)
        ws.auto_filter.ref = f"A1:{last_col}{last_row}"
        ws.print_title_rows = "1:1"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True
    except Exception:
        # Trang trí in ấn không được phép làm hỏng việc xuất dữ liệu.
        pass


def _sum_numeric_column(df: pd.DataFrame | None, candidates: list[str]) -> float:
    """Cộng một cột số (nếu có) với tên cột gần đúng, trả 0.0 khi không tìm thấy."""
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return 0.0
    norm_map = {re.sub(r"[\s_]+", "", str(c).lower()): c for c in df.columns}
    for cand in candidates:
        key = re.sub(r"[\s_]+", "", cand.lower())
        if key in norm_map:
            try:
                return float(pd.to_numeric(
                    df[norm_map[key]].astype(str).str.replace(",", "", regex=False),
                    errors="coerce",
                ).sum())
            except Exception:
                return 0.0
    return 0.0


def _count_unique(df: pd.DataFrame | None, candidates: list[str]) -> int:
    """Đếm giá trị duy nhất của một cột (ASN/PO) với tên cột gần đúng."""
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return 0
    norm_map = {re.sub(r"[\s_]+", "", str(c).lower()): c for c in df.columns}
    for cand in candidates:
        key = re.sub(r"[\s_]+", "", cand.lower())
        if key in norm_map:
            series = df[norm_map[key]].astype(str).str.strip()
            series = series[(series != "") & (series.str.lower() != "nan")]
            return int(series.nunique())
    return 0


def _build_overview_df(
    master_cho_xuat: pd.DataFrame | None,
    danh_sach_xe: pd.DataFrame | None,
    canh_bao_sai_lech: pd.DataFrame | None,
    theo_doi_booking_co: pd.DataFrame | None,
    tong_hop_wip: pd.DataFrame | None,
) -> pd.DataFrame:
    """Tạo bảng tổng quan (0_Tong_Quan) từ các DataFrame đầu vào."""
    rows: list[dict[str, Any]] = [
        {
            "Chỉ số": "Thời điểm xuất báo cáo",
            "Giá trị": datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            "Ghi chú": "Múi giờ máy tính",
        },
        {
            "Chỉ số": "Tổng dòng Hàng chờ xuất",
            "Giá trị": len(master_cho_xuat) if isinstance(master_cho_xuat, pd.DataFrame) else 0,
            "Ghi chú": "Bảng master",
        },
        {
            "Chỉ số": "Số ASN trong Hàng chờ xuất",
            "Giá trị": _count_unique(master_cho_xuat, ["ASN", "ASN#", "ASN #"]),
            "Ghi chú": "ASN duy nhất",
        },
        {
            "Chỉ số": "Tổng kiện (CTN)",
            "Giá trị": round(_sum_numeric_column(master_cho_xuat, ["CTN", "Carton", "TOTAL CARTON (CTN)"]), 0),
            "Ghi chú": "Cộng toàn bộ dòng",
        },
        {
            "Chỉ số": "Tổng số lượng (PCS)",
            "Giá trị": round(_sum_numeric_column(master_cho_xuat, ["PCS", "Quantity", "TOTAL QUANTITY (PCS)"]), 0),
            "Ghi chú": "Cộng toàn bộ dòng",
        },
        {
            "Chỉ số": "Tổng trọng lượng (GW kg)",
            "Giá trị": round(_sum_numeric_column(master_cho_xuat, ["GW_KG", "GW", "GROSS WEIGHT"]), 2),
            "Ghi chú": "Cộng toàn bộ dòng",
        },
        {
            "Chỉ số": "Tổng thể tích (CBM)",
            "Giá trị": round(_sum_numeric_column(master_cho_xuat, ["CBM", "TTL_CUBIC"]), 3),
            "Ghi chú": "Cộng toàn bộ dòng",
        },
        {
            "Chỉ số": "Điểm sai lệch chứng từ",
            "Giá trị": len(canh_bao_sai_lech) if isinstance(canh_bao_sai_lech, pd.DataFrame) else 0,
            "Ghi chú": "Từ đối chiếu chéo",
        },
        {
            "Chỉ số": "Dòng danh sách xe / tài xế",
            "Giá trị": len(danh_sach_xe) if isinstance(danh_sach_xe, pd.DataFrame) else 0,
            "Ghi chú": "Điều phối xuất kho",
        },
        {
            "Chỉ số": "Dòng theo dõi Booking / CO",
            "Giá trị": len(theo_doi_booking_co) if isinstance(theo_doi_booking_co, pd.DataFrame) else 0,
            "Ghi chú": "SLA & chứng từ",
        },
        {
            "Chỉ số": "Dòng tổng hợp WIP / OTD",
            "Giá trị": len(tong_hop_wip) if isinstance(tong_hop_wip, pd.DataFrame) else 0,
            "Ghi chú": "Tiến độ xưởng may",
        },
    ]
    return pd.DataFrame(rows, columns=["Chỉ số", "Giá trị", "Ghi chú"])


def _write_sheet_if_present(
    wb: Workbook,
    sheet_name: str,
    df: pd.DataFrame | None,
    tab_color: str,
    warn_columns: Optional[List[str]] = None,
) -> bool:
    """Create a sheet in wb and style it only if df is non-empty. Returns True if created."""
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return False
    ws = wb.create_sheet(title=sheet_name)
    style_dataframe_to_sheet(ws, df, tab_color=tab_color, warn_columns=warn_columns)
    return True


# ──────────────────────────────────────────────────────────────────────────────
# Main Function: export_master_report()
# ──────────────────────────────────────────────────────────────────────────────

def export_master_report(
    master_cho_xuat: pd.DataFrame | None,
    danh_sach_xe: pd.DataFrame | None,
    canh_bao_sai_lech: pd.DataFrame | None,
    theo_doi_booking_co: pd.DataFrame | None,
    tong_hop_wip: pd.DataFrame | None,
    tong_quan: pd.DataFrame | None = None,
    thieu_chung_tu: pd.DataFrame | None = None,
) -> bytes:
    """
    Build a multi-sheet corporate Excel workbook returned as raw bytes.

    Created specifically for Streamlit's `st.download_button(data=...)`.
    Sheets are only created when their corresponding DataFrame is present and non-empty:
        0. 0_Tong_Quan             — Bảng tổng quan số liệu & thời điểm xuất báo cáo
        1. 1_Master_Cho_Xuat      — Full hàng chờ xuất master table with NOTED extraction
        2. 2_Danh_Sach_Xe_Tai_Xe  — Driver & vehicle list for today
        3. 3_Canh_Bao_Sai_Lech    — All mismatches from reconciliation
        4. 4_Theo_Doi_Booking_CO  — Booking compliance + CO/REX/EUR1 checklist
        5. 5_Tong_Hop_WIP_OTD     — WIP progress + delay reasons
        6. 6_Thieu_Chung_Tu      — Missing-document matrix (nếu có)

    Parameters
    ----------
    master_cho_xuat : pd.DataFrame | None
        Master goods pending export (Hang Cho Xuat). NOTED column will be auto-parsed if not yet extracted.
    danh_sach_xe : pd.DataFrame | None
        Driver & vehicle scheduling list for today.
    canh_bao_sai_lech : pd.DataFrame | None
        Cross-reconciliation discrepancies and missing document alerts.
    theo_doi_booking_co : pd.DataFrame | None
        Booking SLA compliance and certificate tracking (CO/REX/EUR1).
    tong_hop_wip : pd.DataFrame | None
        Work-in-progress status and delay reason breakdown.
    tong_quan : pd.DataFrame | None, optional
        Bảng tổng quan tuỳ chỉnh. Nếu None, hệ thống tự sinh từ các bảng đầu vào.
    thieu_chung_tu : pd.DataFrame | None, optional
        Ma trận ASN thiếu chứng từ (từ reconcile_documents).

    Returns
    -------
    bytes
        XLSX file raw binary data ready for download.
    """
    try:
        wb = Workbook()
        # Remove default blank sheet created by openpyxl
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]

        created_sheets = 0

        # ── 0. Tổng Quan (Blue Tab) ─────────────────────────────────────
        overview_df = tong_quan if isinstance(tong_quan, pd.DataFrame) and not tong_quan.empty \
            else _build_overview_df(
                master_cho_xuat, danh_sach_xe, canh_bao_sai_lech,
                theo_doi_booking_co, tong_hop_wip,
            )
        if _write_sheet_if_present(
            wb,
            "0_Tong_Quan",
            overview_df,
            tab_color=_TAB_BLUE,
            warn_columns=[],
        ):
            created_sheets += 1

        # ── 1. Master Chờ Xuất (Green Tab) ──────────────────────────────
        prepared_master = _ensure_noted_extraction(master_cho_xuat)
        if _write_sheet_if_present(
            wb,
            "1_Master_Cho_Xuat",
            prepared_master,
            tab_color=_TAB_GREEN,
            warn_columns=["NOTED", "Ghi_Chu", "Note", "Canh_Bao"],
        ):
            created_sheets += 1

        # ── 2. Danh Sách Xe / Tài Xế (Green Tab) ────────────────────────
        if _write_sheet_if_present(
            wb,
            "2_Danh_Sach_Xe_Tai_Xe",
            danh_sach_xe,
            tab_color=_TAB_GREEN,
            warn_columns=["Ghi_Chu", "Warning", "Qua_Tai", "is_overloaded"],
        ):
            created_sheets += 1

        # ── 3. Cảnh Báo Sai Lệch (Red Tab) ──────────────────────────────
        if _write_sheet_if_present(
            wb,
            "3_Canh_Bao_Sai_Lech",
            canh_bao_sai_lech,
            tab_color=_TAB_RED,
            warn_columns=[
                "delta", "Chenh_Lech", "Sai_Lech", "Loai_Sai_Lech",
                "Mismatch_Type", "field", "diff", "warning",
            ],
        ):
            created_sheets += 1

        # ── 4. Theo Dõi Booking / CO (Orange Tab) ───────────────────────
        if _write_sheet_if_present(
            wb,
            "4_Theo_Doi_Booking_CO",
            theo_doi_booking_co,
            tab_color=_TAB_ORANGE,
            warn_columns=[
                "Trang_Thai", "Status", "CO_Status", "REX_Status",
                "EUR1_Status", "Booking_Status", "SLA_Status", "Alert",
            ],
        ):
            created_sheets += 1

        # ── 5. Tổng Hợp WIP / OTD (Purple Tab) ──────────────────────────
        if _write_sheet_if_present(
            wb,
            "5_Tong_Hop_WIP_OTD",
            tong_hop_wip,
            tab_color=_TAB_PURPLE,
            warn_columns=["Delay_Reason", "Ly_Do_Tre", "Trang_Thai", "OTD_Status", "Alert"],
        ):
            created_sheets += 1

        # ── 6. Thiếu Chứng Từ (Red Tab) ─────────────────────────────────
        if _write_sheet_if_present(
            wb,
            "6_Thieu_Chung_Tu",
            thieu_chung_tu,
            tab_color=_TAB_RED,
            warn_columns=[],
        ):
            created_sheets += 1

        # Edge case: If all DataFrames were empty or None, ensure at least one visible sheet
        if created_sheets == 0:
            ws = wb.create_sheet(title="Thong_Bao")
            ws.sheet_properties.tabColor = _TAB_GREEN
            ws.row_dimensions[1].height = 30
            cell = ws.cell(row=1, column=1, value="BÁO CÁO LOGISTICS LACOSTE VA2 — KHÔNG CÓ DỮ LIỆU ĐỂ XUẤT")
            cell.font = _FONT_TITLE
            cell.alignment = Alignment(vertical="center")
            ws.cell(
                row=3,
                column=1,
                value="Vui lòng tải lên và xử lý các file Excel dữ liệu trước khi xuất báo cáo tổng hợp.",
            ).font = _FONT_DATA
            auto_fit_columns(ws)

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()

    except Exception as exc:
        # Graceful fallback: produce an informative error workbook
        fallback_wb = Workbook()
        ws = fallback_wb.active
        ws.title = "Report_Error"
        ws.sheet_properties.tabColor = _TAB_RED
        ws.cell(row=1, column=1, value="LỖI KHI XUẤT BÁO CÁO EXCEL").font = _FONT_TITLE
        ws.cell(row=3, column=1, value=f"Chi tiết lỗi: {exc}").font = _FONT_DATA
        ws.cell(
            row=4,
            column=1,
            value=f"Thời gian: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
        ).font = _FONT_MUTED
        auto_fit_columns(ws)

        buf = io.BytesIO()
        fallback_wb.save(buf)
        buf.seek(0)
        return buf.getvalue()


# ──────────────────────────────────────────────────────────────────────────────
# Form Helper 1: generate_trucksheet_excel()
# ──────────────────────────────────────────────────────────────────────────────

def generate_trucksheet_excel(
    booking_no: str,
    vendor_name: str,
    consignee_name: str,
    truck_plate: str,
    seal_numbers: list[str],
    cargo_details: pd.DataFrame,
) -> bytes:
    """
    Generate a pre-filled corporate Trucksheet template as XLSX bytes.

    Follows the Lacoste VA2 standard layout:
        Header Block: Title, Vendor, Consignee, Truck Plate, Seal numbers, Date
        Cargo Table: NO #, Booking No., PO#, NO. OF CARTON, CBM, SO#, ASN
        Totals Row: Sum of cartons and total CBM
        Signatures: Factory Representative, Driver, Warehouse

    Parameters
    ----------
    booking_no : str
        Booking confirmation number.
    vendor_name : str
        Name of factory/vendor (e.g. "ARTIVERSE APPAREL CO., LTD / LACOSTE VA2").
    consignee_name : str
        Name of consignee / destination buyer.
    truck_plate : str
        Vehicle license plate number.
    seal_numbers : list[str]
        List of container/truck seal numbers.
    cargo_details : pd.DataFrame
        DataFrame with line items. Expected columns:
        `Booking_No, PO, NO_OF_CARTON, CBM, SO, ASN` (or flexible variants).

    Returns
    -------
    bytes
        Raw XLSX binary content.
    """
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Trucksheet"
        ws.sheet_properties.tabColor = _TAB_BLUE

        # ── 1. Document Title ─────────────────────────────────────────
        ws.merge_cells("A1:G1")
        title_cell = ws.cell(row=1, column=1, value="TRUCK SHEET / VENDOR DECLARATIONS")
        title_cell.font = _FONT_TITLE
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        ws.merge_cells("A2:G2")
        sub_cell = ws.cell(row=2, column=1, value="(SƠ ĐỒ ĐÓNG HÀNG TRÊN XE / CONTAINER — LACOSTE VA2)")
        sub_cell.font = _FONT_SUBTITLE
        sub_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 20

        # ── 2. Metadata Information Block ────────────────────────────
        seal_str = ", ".join(str(s).strip() for s in (seal_numbers or []) if str(s).strip())
        current_date_str = datetime.date.today().strftime("%d/%m/%Y")

        meta_rows = [
            ("VENDOR NAME (Nhà máy):", vendor_name or "ARTIVERSE APPAREL CO., LTD", "CONSIGNEE (Người nhận):", consignee_name or ""),
            ("BOOKING NO.:", booking_no or "", "DATE (Ngày xuất):", current_date_str),
            ("TRUCK PLATE (Số xe):", truck_plate or "", "SEAL NUMBER (Số Seal):", seal_str or "N/A"),
        ]

        for idx, (lbl1, val1, lbl2, val2) in enumerate(meta_rows, start=4):
            ws.row_dimensions[idx].height = 22

            # Left pair
            c_lbl1 = ws.cell(row=idx, column=1, value=lbl1)
            c_lbl1.font = _FONT_LABEL
            c_lbl1.alignment = Alignment(vertical="center")

            ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
            c_val1 = ws.cell(row=idx, column=2, value=val1)
            c_val1.font = _FONT_BOLD
            c_val1.alignment = Alignment(vertical="center")

            # Right pair
            c_lbl2 = ws.cell(row=idx, column=5, value=lbl2)
            c_lbl2.font = _FONT_LABEL
            c_lbl2.alignment = Alignment(vertical="center")

            ws.merge_cells(start_row=idx, start_column=6, end_row=idx, end_column=7)
            c_val2 = ws.cell(row=idx, column=6, value=val2)
            c_val2.font = _FONT_BOLD
            c_val2.alignment = Alignment(vertical="center")

        # ── 3. Cargo Table Header ─────────────────────────────────────
        table_start_row = 8
        headers = ["NO #", "Booking No.", "PO#", "NO. OF CARTON", "CBM", "SO#", "ASN"]
        ws.row_dimensions[table_start_row].height = 26

        for col_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=table_start_row, column=col_idx, value=h_text)
            cell.fill = _FILL_HEADER
            cell.font = _FONT_HEADER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = _BORDER_DATA

        # ── 4. Cargo Table Data Rows ──────────────────────────────────
        current_row = table_start_row + 1
        total_cartons = 0
        total_cbm = 0.0

        if cargo_details is not None and isinstance(cargo_details, pd.DataFrame) and not cargo_details.empty:
            # Map flexible column names to standard keys
            col_map = {str(c).strip().lower(): c for c in cargo_details.columns}

            def _get_val(row_dict: dict, keys: list[str]) -> Any:
                for k in keys:
                    real = col_map.get(k)
                    if real is not None and real in row_dict:
                        v = row_dict[real]
                        if not pd.isna(v):
                            return v
                return ""

            for row_offset, (_, row_item) in enumerate(cargo_details.iterrows()):
                r_dict = row_item.to_dict()
                row_num = current_row + row_offset
                ws.row_dimensions[row_num].height = 20
                alt_fill = _FILL_ALT_A if row_offset % 2 == 0 else _FILL_ALT_B

                # Extract field values with flexible aliases
                b_no = _get_val(r_dict, ["booking_no", "booking no.", "booking", "so_booking"]) or booking_no
                po_val = _get_val(r_dict, ["po", "po#", "so_po"])
                ctn_val = _get_val(r_dict, ["no_of_carton", "ctn", "carton", "so_kien", "so_thung"])
                cbm_val = _get_val(r_dict, ["cbm", "the_tich", "so_khoi"])
                so_val = _get_val(r_dict, ["so", "so#", "sales_order"])
                asn_val = _get_val(r_dict, ["asn", "so_asn", "remark", "ghi_chu"])

                # Coerce numbers
                try:
                    ctn_num = int(float(str(ctn_val).replace(",", ""))) if str(ctn_val).strip() else 0
                except Exception:
                    ctn_num = 0
                total_cartons += ctn_num

                try:
                    cbm_num = float(str(cbm_val).replace(",", "")) if str(cbm_val).strip() else 0.0
                except Exception:
                    cbm_num = 0.0
                total_cbm += cbm_num

                row_vals = [
                    (row_offset + 1, "center", _FMT_INTEGER),
                    (b_no, "center", None),
                    (po_val, "center", None),
                    (ctn_num, "right", _FMT_INTEGER),
                    (cbm_num, "right", _FMT_CBM),
                    (so_val, "center", None),
                    (asn_val, "left", None),
                ]

                for col_idx, (c_val, h_align, num_fmt) in enumerate(row_vals, start=1):
                    cell = ws.cell(row=row_num, column=col_idx, value=c_val)
                    cell.font = _FONT_DATA
                    cell.border = _BORDER_DATA
                    cell.fill = alt_fill
                    cell.alignment = Alignment(horizontal=h_align, vertical="center")
                    if num_fmt:
                        cell.number_format = num_fmt

            current_row += len(cargo_details)
        else:
            # Empty cargo placeholder row
            ws.row_dimensions[current_row].height = 22
            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=7)
            empty_cell = ws.cell(row=current_row, column=1, value="Chưa có dữ liệu danh sách kiện hàng.")
            empty_cell.font = _FONT_MUTED
            empty_cell.alignment = Alignment(horizontal="center", vertical="center")
            current_row += 1

        # ── 5. Totals Row ─────────────────────────────────────────────
        total_row_idx = current_row
        ws.row_dimensions[total_row_idx].height = 24

        # Total label
        ws.merge_cells(start_row=total_row_idx, start_column=1, end_row=total_row_idx, end_column=3)
        tot_lbl = ws.cell(row=total_row_idx, column=1, value="TOTAL / TỔNG CỘNG:")
        tot_lbl.font = _FONT_BOLD
        tot_lbl.alignment = Alignment(horizontal="right", vertical="center")

        # Cartons sum
        tot_ctn = ws.cell(row=total_row_idx, column=4, value=total_cartons)
        tot_ctn.font = _FONT_BOLD
        tot_ctn.number_format = _FMT_INTEGER
        tot_ctn.alignment = Alignment(horizontal="right", vertical="center")

        # CBM sum
        tot_cbm = ws.cell(row=total_row_idx, column=5, value=total_cbm)
        tot_cbm.font = _FONT_BOLD
        tot_cbm.number_format = _FMT_CBM
        tot_cbm.alignment = Alignment(horizontal="right", vertical="center")

        # Apply borders and total fill across entire total row
        for c_idx in range(1, 8):
            cell = ws.cell(row=total_row_idx, column=c_idx)
            cell.border = _BORDER_TOTAL
            cell.fill = _FILL_TOTAL

        # ── 6. Footer Notes & Signatures ──────────────────────────────
        note_row = total_row_idx + 2
        ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=7)
        note_cell = ws.cell(
            row=note_row,
            column=1,
            value="* Ghi chú: Trường hợp đại diện nhà máy không ghi số seal, bên kho mặc định xe khi nhập trong tình trạng không có seal trên xe.",
        )
        note_cell.font = _FONT_MUTED
        note_cell.alignment = Alignment(vertical="center")

        sig_row = note_row + 2
        ws.row_dimensions[sig_row].height = 20
        ws.row_dimensions[sig_row + 1].height = 40

        ws.merge_cells(start_row=sig_row, start_column=1, end_row=sig_row, end_column=2)
        s1 = ws.cell(row=sig_row, column=1, value="ĐẠI DIỆN NHÀ MÁY\n(Factory Rep)")
        s1.font = _FONT_SECTION
        s1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.merge_cells(start_row=sig_row, start_column=3, end_row=sig_row, end_column=5)
        s2 = ws.cell(row=sig_row, column=3, value="TÀI XẾ VẬN CHUYỂN\n(Driver)")
        s2.font = _FONT_SECTION
        s2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.merge_cells(start_row=sig_row, start_column=6, end_row=sig_row, end_column=7)
        s3 = ws.cell(row=sig_row, column=6, value="THỦ KHO TIẾP NHẬN\n(Warehouse Receiver)")
        s3.font = _FONT_SECTION
        s3.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        # Freeze at table data rows
        ws.freeze_panes = f"A{table_start_row + 1}"
        auto_fit_columns(ws, max_width=50)

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()

    except Exception as exc:
        fallback_wb = Workbook()
        ws = fallback_wb.active
        ws.title = "Trucksheet_Error"
        ws.cell(row=1, column=1, value="LỖI TẠO TRUCKSHEET EXCEL").font = _FONT_TITLE
        ws.cell(row=3, column=1, value=f"Chi tiết lỗi: {exc}").font = _FONT_DATA
        buf = io.BytesIO()
        fallback_wb.save(buf)
        buf.seek(0)
        return buf.getvalue()


# ──────────────────────────────────────────────────────────────────────────────
# Form Helper 2: generate_vgm_excel()
# ──────────────────────────────────────────────────────────────────────────────

def generate_vgm_excel(
    shipper: str,
    booking_no: str,
    cargo_details: pd.DataFrame,
    vgm_kg: float,
) -> bytes:
    """
    Generate a pre-filled Verified Gross Mass (VGM) declaration form as XLSX bytes.

    Complies with SOLAS LCL export requirements for Lacoste VA2:
        Header Block: Title, Shipper, Booking No, Declared VGM, Declaration Date
        Cargo Table: No., Outer package, Qty, Total NW, Total GW
        Totals Row: Sum of Qty, NW, and GW
        VGM Confirmation: Highlighted VGM weight + Legal commitment + Signature blocks

    Parameters
    ----------
    shipper : str
        Shipper name (e.g. "ARTIVERSE APPAREL CO., LTD / LACOSTE VA2").
    booking_no : str
        Carrier booking confirmation number.
    cargo_details : pd.DataFrame
        DataFrame with cargo package details. Expected columns:
        `Outer_package, Qty, Total_NW, Total_GW` (or flexible variants).
    vgm_kg : float
        Total declared Verified Gross Mass in kilograms.

    Returns
    -------
    bytes
        Raw XLSX binary content.
    """
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "VGM_Declaration"
        ws.sheet_properties.tabColor = _TAB_BLUE

        # ── 1. Document Title ─────────────────────────────────────────
        ws.merge_cells("A1:E1")
        title_cell = ws.cell(row=1, column=1, value="BẢN XÁC NHẬN KHỐI LƯỢNG HÀNG HÓA VẬN CHUYỂN QUỐC TẾ")
        title_cell.font = _FONT_TITLE
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        ws.merge_cells("A2:E2")
        sub_cell = ws.cell(row=2, column=1, value="VERIFIED GROSS MASS OF LCL CARGO ON INTERNATIONAL TRANSPORT (VGM)")
        sub_cell.font = _FONT_SUBTITLE
        sub_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 20

        # ── 2. Shipper & Booking Info Block ──────────────────────────
        ws.cell(row=4, column=1, value="1. Tên người gửi hàng & Thông tin lô hàng / Shipper & Shipment info:").font = _FONT_SECTION

        try:
            vgm_val = float(vgm_kg)
        except Exception:
            vgm_val = 0.0

        current_date_str = datetime.date.today().strftime("%d/%m/%Y")
        meta_items = [
            ("Shipper (Người gửi hàng):", shipper or "ARTIVERSE APPAREL CO., LTD", "Booking No.:", booking_no or ""),
            ("Date (Ngày khai báo):", current_date_str, "Declared VGM (kg):", f"{vgm_val:,.2f} kg"),
        ]

        for idx, (lbl1, val1, lbl2, val2) in enumerate(meta_items, start=5):
            ws.row_dimensions[idx].height = 22

            ws.cell(row=idx, column=1, value=lbl1).font = _FONT_LABEL
            ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=3)
            ws.cell(row=idx, column=2, value=val1).font = _FONT_BOLD

            ws.cell(row=idx, column=4, value=lbl2).font = _FONT_LABEL
            ws.cell(row=idx, column=5, value=val2).font = _FONT_BOLD

        # ── 3. Cargo Declaration Table Header ────────────────────────
        ws.cell(row=8, column=1, value="2. Khai báo chi tiết khối lượng LÔ HÀNG LCL / Packed Shipment Specification:").font = _FONT_SECTION

        table_start_row = 9
        headers = ["No.", "Outer package", "Qty (Pcs)", "Total NW (kg)", "Total GW (kg)"]
        ws.row_dimensions[table_start_row].height = 26

        for col_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=table_start_row, column=col_idx, value=h_text)
            cell.fill = _FILL_HEADER
            cell.font = _FONT_HEADER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = _BORDER_DATA

        # ── 4. Cargo Table Data Rows ──────────────────────────────────
        current_row = table_start_row + 1
        total_qty = 0
        total_nw = 0.0
        total_gw = 0.0

        if cargo_details is not None and isinstance(cargo_details, pd.DataFrame) and not cargo_details.empty:
            col_map = {str(c).strip().lower(): c for c in cargo_details.columns}

            def _get_val(row_dict: dict, keys: list[str]) -> Any:
                for k in keys:
                    real = col_map.get(k)
                    if real is not None and real in row_dict:
                        v = row_dict[real]
                        if not pd.isna(v):
                            return v
                return ""

            for row_offset, (_, row_item) in enumerate(cargo_details.iterrows()):
                r_dict = row_item.to_dict()
                row_num = current_row + row_offset
                ws.row_dimensions[row_num].height = 20
                alt_fill = _FILL_ALT_A if row_offset % 2 == 0 else _FILL_ALT_B

                outer_pkg = _get_val(r_dict, ["outer_package", "outer package", "package_type", "dong_goi", "loai_thung"]) or "Carton / Thùng"
                qty_val = _get_val(r_dict, ["qty", "pcs", "so_luong"])
                nw_val = _get_val(r_dict, ["total_nw", "total nw", "nw_kg", "nw", "net_weight"])
                gw_val = _get_val(r_dict, ["total_gw", "total gw", "gw_kg", "gw", "gross_weight"])

                try:
                    q_num = int(float(str(qty_val).replace(",", ""))) if str(qty_val).strip() else 0
                except Exception:
                    q_num = 0
                total_qty += q_num

                try:
                    nw_num = float(str(nw_val).replace(",", "")) if str(nw_val).strip() else 0.0
                except Exception:
                    nw_num = 0.0
                total_nw += nw_num

                try:
                    gw_num = float(str(gw_val).replace(",", "")) if str(gw_val).strip() else 0.0
                except Exception:
                    gw_num = 0.0
                total_gw += gw_num

                row_vals = [
                    (row_offset + 1, "center", _FMT_INTEGER),
                    (outer_pkg, "center", None),
                    (q_num, "right", _FMT_INTEGER),
                    (nw_num, "right", _FMT_DECIMAL),
                    (gw_num, "right", _FMT_DECIMAL),
                ]

                for col_idx, (c_val, h_align, num_fmt) in enumerate(row_vals, start=1):
                    cell = ws.cell(row=row_num, column=col_idx, value=c_val)
                    cell.font = _FONT_DATA
                    cell.border = _BORDER_DATA
                    cell.fill = alt_fill
                    cell.alignment = Alignment(horizontal=h_align, vertical="center")
                    if num_fmt:
                        cell.number_format = num_fmt

            current_row += len(cargo_details)
        else:
            # Fallback single row from vgm_kg if detailed items missing
            ws.row_dimensions[current_row].height = 22
            total_gw = vgm_val
            fallback_items = [
                (1, "center", _FMT_INTEGER),
                ("Flat Pack / LCL", "center", None),
                (0, "right", _FMT_INTEGER),
                (0.0, "right", _FMT_DECIMAL),
                (vgm_val, "right", _FMT_DECIMAL),
            ]
            for col_idx, (c_val, h_align, num_fmt) in enumerate(fallback_items, start=1):
                cell = ws.cell(row=current_row, column=col_idx, value=c_val)
                cell.font = _FONT_DATA
                cell.border = _BORDER_DATA
                cell.fill = _FILL_ALT_A
                cell.alignment = Alignment(horizontal=h_align, vertical="center")
                if num_fmt:
                    cell.number_format = num_fmt
            current_row += 1

        # ── 5. Totals Row ─────────────────────────────────────────────
        total_row_idx = current_row
        ws.row_dimensions[total_row_idx].height = 24

        ws.merge_cells(start_row=total_row_idx, start_column=1, end_row=total_row_idx, end_column=2)
        tot_lbl = ws.cell(row=total_row_idx, column=1, value="TOTAL / TỔNG CỘNG:")
        tot_lbl.font = _FONT_BOLD
        tot_lbl.alignment = Alignment(horizontal="right", vertical="center")

        t_qty = ws.cell(row=total_row_idx, column=3, value=total_qty)
        t_qty.font = _FONT_BOLD
        t_qty.number_format = _FMT_INTEGER
        t_qty.alignment = Alignment(horizontal="right", vertical="center")

        t_nw = ws.cell(row=total_row_idx, column=4, value=total_nw)
        t_nw.font = _FONT_BOLD
        t_nw.number_format = _FMT_DECIMAL
        t_nw.alignment = Alignment(horizontal="right", vertical="center")

        t_gw = ws.cell(row=total_row_idx, column=5, value=total_gw)
        t_gw.font = _FONT_BOLD
        t_gw.number_format = _FMT_DECIMAL
        t_gw.alignment = Alignment(horizontal="right", vertical="center")

        for c_idx in range(1, 6):
            cell = ws.cell(row=total_row_idx, column=c_idx)
            cell.border = _BORDER_TOTAL
            cell.fill = _FILL_TOTAL

        # ── 6. VGM Declaration Footer & Commitment ────────────────────
        vgm_row = total_row_idx + 2
        ws.row_dimensions[vgm_row].height = 28
        ws.merge_cells(start_row=vgm_row, start_column=1, end_row=vgm_row, end_column=2)

        dec_lbl = ws.cell(row=vgm_row, column=1, value="KHỐI LƯỢNG VGM XÁC NHẬN:")
        dec_lbl.font = Font(name="Calibri", size=12, bold=True, color=_COLOR_HEADER_NAVY)
        dec_lbl.alignment = Alignment(horizontal="right", vertical="center")

        vgm_disp_val = vgm_val if vgm_val > 0 else total_gw
        val_cell = ws.cell(row=vgm_row, column=3, value=vgm_disp_val)
        val_cell.font = Font(name="Calibri", size=13, bold=True, color=_COLOR_WARN_DARK_RED)
        val_cell.number_format = _FMT_DECIMAL
        val_cell.alignment = Alignment(horizontal="right", vertical="center")

        unit_cell = ws.cell(row=vgm_row, column=4, value="kg")
        unit_cell.font = _FONT_BOLD
        unit_cell.alignment = Alignment(horizontal="left", vertical="center")

        # Legal commitment statement
        commit_row = vgm_row + 2
        ws.merge_cells(start_row=commit_row, start_column=1, end_row=commit_row, end_column=5)
        com1 = ws.cell(
            row=commit_row,
            column=1,
            value="Chúng tôi cam kết và chịu trách nhiệm việc xác nhận khối lượng toàn bộ lô hàng trên là đúng sự thật.",
        )
        com1.font = _FONT_SECTION
        com1.alignment = Alignment(vertical="center")

        ws.merge_cells(start_row=commit_row + 1, start_column=1, end_row=commit_row + 1, end_column=5)
        com2 = ws.cell(
            row=commit_row + 1,
            column=1,
            value="We hereby declare and certify that the Verified Gross Mass of the shipment is true and accurate according to SOLAS regulations.",
        )
        com2.font = _FONT_MUTED
        com2.alignment = Alignment(vertical="center")

        # Signature blocks
        sig_row = commit_row + 3
        ws.row_dimensions[sig_row].height = 22
        ws.row_dimensions[sig_row + 1].height = 40

        ws.merge_cells(start_row=sig_row, start_column=1, end_row=sig_row, end_column=2)
        s1 = ws.cell(row=sig_row, column=1, value="ĐƠN VỊ CÂN / WEIGHING SCALE\n(Ký và đóng dấu)")
        s1.font = _FONT_SECTION
        s1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.merge_cells(start_row=sig_row, start_column=4, end_row=sig_row, end_column=5)
        s2 = ws.cell(row=sig_row, column=4, value="NGƯỜI GỬI HÀNG / SHIPPER\n(Ký và đóng dấu)")
        s2.font = _FONT_SECTION
        s2.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.freeze_panes = f"A{table_start_row + 1}"
        auto_fit_columns(ws, max_width=50)

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()

    except Exception as exc:
        fallback_wb = Workbook()
        ws = fallback_wb.active
        ws.title = "VGM_Error"
        ws.cell(row=1, column=1, value="LỖI TẠO VGM EXCEL").font = _FONT_TITLE
        ws.cell(row=3, column=1, value=f"Chi tiết lỗi: {exc}").font = _FONT_DATA
        buf = io.BytesIO()
        fallback_wb.save(buf)
        buf.seek(0)
        return buf.getvalue()


# ──────────────────────────────────────────────────────────────────────────────
# Template Injection Functions (Điền dữ liệu trực tiếp vào mẫu gốc của nhà máy)
# ──────────────────────────────────────────────────────────────────────────────

def inject_trucksheet_template(
    template_source: Union[bytes, str],
    booking_no: str,
    vendor_name: str,
    truck_plate: str,
    seal_numbers: list[str],
    cargo_details: pd.DataFrame,
    consignee_name: str = "",
) -> bytes:
    """
    Tiêm dữ liệu vào file Trucksheet template gốc của nhà máy Lacoste VA2:
    - B4: Tên nhà máy / Vendor Name
    - F4: Tên Consignee (nếu có)
    - B9: Biển số xe tải (Truck Plate Number)
    - G9, G10: Số Seal nhà máy
    - Bắt đầu từ dòng 14: Điền chi tiết từng dòng hàng (No, Booking, PO, CTN, CBM, SO, REMARK/ASN)
    """
    import openpyxl
    try:
        if isinstance(template_source, (bytes, bytearray)):
            wb = openpyxl.load_workbook(io.BytesIO(template_source))
        else:
            wb = openpyxl.load_workbook(template_source)

        # Tìm sheet Trucksheet (không phân biệt hoa thường)
        ws = None
        for s in wb.sheetnames:
            if "trucksheet" in s.strip().lower():
                ws = wb[s]
                break
        if ws is None:
            ws = wb.active

        # Điền Header Block
        if vendor_name:
            ws["B4"] = vendor_name
        if consignee_name:
            ws["F4"] = f"CONSIGNEE NAME : {consignee_name}"
        if truck_plate:
            ws["B9"] = truck_plate
        if seal_numbers:
            if len(seal_numbers) >= 1 and seal_numbers[0]:
                ws["G9"] = seal_numbers[0]
            if len(seal_numbers) >= 2 and seal_numbers[1]:
                ws["G10"] = seal_numbers[1]

        # Điền Cargo Details bắt đầu từ row 14
        start_row = 14
        if cargo_details is not None and not cargo_details.empty:
            col_map = {str(c).strip().lower(): c for c in cargo_details.columns}

            def _get(row_d, keys):
                for k in keys:
                    c = col_map.get(k)
                    if c is not None and c in row_d:
                        v = row_d[c]
                        if not pd.isna(v):
                            return v
                return ""

            for idx, (_, r_item) in enumerate(cargo_details.iterrows()):
                r_num = start_row + idx
                r_dict = r_item.to_dict()

                po_val = _get(r_dict, ["po#", "po", "buyer po#", "buyer po"])
                ctn_val = _get(r_dict, ["no. of carton", "no_of_carton", "ctn", "carton", "total carton (ctn)"])
                cbm_val = _get(r_dict, ["cbm", "số khối"])
                so_val = _get(r_dict, ["so#", "so", "so number", "sonumber"])
                asn_val = _get(r_dict, ["asn", "remark", "asn#", "ghi chú"])

                ws.cell(row=r_num, column=1, value=idx + 1)
                ws.cell(row=r_num, column=2, value=booking_no)
                ws.cell(row=r_num, column=3, value=po_val)

                try:
                    ws.cell(row=r_num, column=4, value=int(float(str(ctn_val).replace(",", ""))))
                except Exception:
                    ws.cell(row=r_num, column=4, value=ctn_val)

                try:
                    ws.cell(row=r_num, column=5, value=float(str(cbm_val).replace(",", "")))
                except Exception:
                    ws.cell(row=r_num, column=5, value=cbm_val)

                ws.cell(row=r_num, column=6, value=so_val)
                ws.cell(row=r_num, column=7, value=asn_val)

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()
    except Exception as exc:
        return generate_trucksheet_excel(
            booking_no=booking_no,
            vendor_name=vendor_name,
            consignee_name=consignee_name,
            truck_plate=truck_plate,
            seal_numbers=seal_numbers,
            cargo_details=cargo_details,
        )


def inject_vgm_template(
    template_source: Union[bytes, str],
    shipper: str,
    booking_no: str,
    cargo_details: pd.DataFrame,
    vgm_kg: float,
) -> bytes:
    """
    Tiêm dữ liệu vào file VGM Form template gốc của nhà máy Lacoste VA2:
    - C6: Tên người gửi hàng (Shipper)
    - Dòng 11: Chi tiết đóng gói (No, Package No, Outer package, Qty, Total NW, Total GW)
    - Giữ nguyên công thức SUM và phần cam kết pháp lý của mẫu gốc.
    """
    import openpyxl
    try:
        if isinstance(template_source, (bytes, bytearray)):
            wb = openpyxl.load_workbook(io.BytesIO(template_source))
        else:
            wb = openpyxl.load_workbook(template_source)

        ws = wb.active

        # Điền Shipper
        if shipper:
            ws["C6"] = shipper

        start_row = 11
        if cargo_details is not None and not cargo_details.empty:
            col_map = {str(c).strip().lower(): c for c in cargo_details.columns}

            def _get(row_d, keys):
                for k in keys:
                    c = col_map.get(k)
                    if c is not None and c in row_d:
                        v = row_d[c]
                        if not pd.isna(v):
                            return v
                return ""

            for idx, (_, r_item) in enumerate(cargo_details.iterrows()):
                r_num = start_row + idx
                r_dict = r_item.to_dict()

                pkg_val = _get(r_dict, ["outer package", "outer_package", "package_type"]) or "Flat pack"
                qty_val = _get(r_dict, ["qty", "pcs", "total quantity (pcs)"])
                nw_val = _get(r_dict, ["total nw", "nw_kg", "nw", "net weight"])
                gw_val = _get(r_dict, ["total gw", "gw_kg", "gw", "gross weight"])

                ws.cell(row=r_num, column=1, value=idx + 1)
                ws.cell(row=r_num, column=2, value=1)
                ws.cell(row=r_num, column=3, value=pkg_val)

                try:
                    ws.cell(row=r_num, column=4, value=int(float(str(qty_val).replace(",", ""))))
                except Exception:
                    ws.cell(row=r_num, column=4, value=qty_val)

                try:
                    ws.cell(row=r_num, column=5, value=float(str(nw_val).replace(",", "")))
                except Exception:
                    ws.cell(row=r_num, column=5, value=nw_val)

                try:
                    ws.cell(row=r_num, column=6, value=float(str(gw_val).replace(",", "")))
                except Exception:
                    ws.cell(row=r_num, column=6, value=gw_val)

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()
    except Exception as exc:
        return generate_vgm_excel(
            shipper=shipper,
            booking_no=booking_no,
            cargo_details=cargo_details,
            vgm_kg=vgm_kg,
        )
