"""
utils.py – Helpers dùng chung cho VA2 Logistics Hub
====================================================
- XML Auto-Repair Engine (triple-fallback đọc file Excel)
- Regex Engine bóc tách cột NOTED
- MD5 hash cho duplicate detection
"""

import datetime
import hashlib
import io
import re
import warnings
import zipfile
from typing import Any, Optional

import pandas as pd

# Tắt các cảnh báo không gây lỗi (UserWarning) của openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")


# ============================================================================
# 1. XML AUTO-REPAIR ENGINE
# ============================================================================

def _try_calamine(file_bytes: bytes, sheet_name=None) -> Optional[dict]:
    """Thử đọc bằng engine calamine (nhanh, chịu lỗi XML tốt)."""
    try:
        buf = io.BytesIO(file_bytes)
        if sheet_name is not None:
            df = pd.read_excel(buf, engine="calamine", sheet_name=sheet_name, header=None)
            if isinstance(df, dict):
                return df
            return {sheet_name: df}
        return pd.read_excel(buf, engine="calamine", sheet_name=None, header=None)
    except Exception:
        return None


_MINIMAL_STYLES_XML = b"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"""

# Bắt mọi giá trị textRotation dù dùng nháy đơn, nháy kép hay có khoảng trắng.
_RE_TEXT_ROTATION = re.compile(r"""(?P<prefix>textRotation\s*=\s*["'])(?P<value>-?\d+)(?P<suffix>["'])""")


def _sanitize_text_rotation(match: re.Match) -> str:
    """Chỉ sửa các textRotation nằm ngoài khoảng hợp lệ 0..180 của openpyxl."""
    try:
        value = int(match.group("value"))
    except (TypeError, ValueError):
        return match.group(0)
    if 0 <= value <= 180:
        return match.group(0)
    return f'{match.group("prefix")}0{match.group("suffix")}'


def _repair_xlsx_styles(file_bytes: bytes, fallback_minimal: bool = False) -> Optional[io.BytesIO]:
    """
    Sửa lỗi XML stylesheet của file xlsx:
    1. Ưu tiên sửa vi phẫu (surgical repair): Khắc phục lỗi textRotation ngoài khoảng 0..180
       (vd textRotation="247", "255", "-15") trong xl/styles.xml thành textRotation="0",
       giúp openpyxl đọc được toàn bộ styles/fonts/colors mà không crash.
    2. Fallback: Thay thế bằng MINIMAL_STYLES_XML nếu không sửa được.
       Lưu ý: fallback này có thể làm mất màu/font gốc nên chỉ dùng khi bắt buộc.
    """
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes), "r") as src:
            out_buf = io.BytesIO()
            with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as dst:
                for item in src.infolist():
                    data = src.read(item.filename)
                    if item.filename == "xl/styles.xml":
                        if not fallback_minimal:
                            text = data.decode("utf-8", errors="ignore")
                            text = _RE_TEXT_ROTATION.sub(_sanitize_text_rotation, text)
                            data = text.encode("utf-8")
                        else:
                            data = _MINIMAL_STYLES_XML
                    # Giữ nguyên metadata gốc (ngày giờ, quyền) của từng entry.
                    dst.writestr(item, data)
            out_buf.seek(0)
            return out_buf
    except Exception:
        return None


def _try_openpyxl(file_bytes: bytes, sheet_name=None) -> tuple[Optional[dict], bool]:
    """
    Thử đọc bằng openpyxl (có hỗ trợ repair trước).

    Returns:
        (sheets_dict | None, was_repaired)
    """
    try:
        buf = io.BytesIO(file_bytes)
        if sheet_name is not None:
            df = pd.read_excel(buf, engine="openpyxl", sheet_name=sheet_name, header=None)
            if isinstance(df, dict):
                return df, False
            return {sheet_name: df}, False
        return pd.read_excel(buf, engine="openpyxl", sheet_name=None, header=None), False
    except Exception:
        # Thử repair rồi đọc lại
        repaired = _repair_xlsx_styles(file_bytes)
        if repaired is None:
            return None, False
        try:
            if sheet_name is not None:
                df = pd.read_excel(repaired, engine="openpyxl", sheet_name=sheet_name, header=None)
                if isinstance(df, dict):
                    return df, True
                return {sheet_name: df}, True
            return pd.read_excel(repaired, engine="openpyxl", sheet_name=None, header=None), True
        except Exception:
            return None, True


def _try_xlrd(file_bytes: bytes, sheet_name=None) -> Optional[dict]:
    """Thử đọc bằng xlrd (cho file .xls cũ)."""
    try:
        buf = io.BytesIO(file_bytes)
        if sheet_name is not None:
            df = pd.read_excel(buf, engine="xlrd", sheet_name=sheet_name, header=None)
            if isinstance(df, dict):
                return df
            return {sheet_name: df}
        return pd.read_excel(buf, engine="xlrd", sheet_name=None, header=None)
    except Exception:
        return None


def safe_read_excel(
    file_bytes: bytes,
    filename: str,
    sheet_name=None,
) -> tuple[Optional[dict], list[str]]:
    """
    Đọc file Excel với triple-fallback: calamine → openpyxl (+ repair) → xlrd.

    Returns:
        (dict_of_dataframes | None, list_of_warnings)
        dict keys = sheet names, values = DataFrames (header=None)
    """
    warnings_list: list[str] = []
    is_xls = filename.lower().endswith(".xls")

    # Fallback 1: calamine
    if not is_xls:
        result = _try_calamine(file_bytes, sheet_name)
        if result is not None:
            return result, warnings_list

    # Fallback 2: openpyxl (with XML repair)
    if not is_xls:
        result, repaired = _try_openpyxl(file_bytes, sheet_name)
        if result is not None:
            if repaired:
                warnings_list.append(
                    f"⚠️ [{filename}] Đã sửa tự động lỗi XML stylesheet (textRotation ngoài 0..180) trước khi đọc."
                )
            return result, warnings_list

    # Fallback 3: xlrd (cho .xls hoặc khi cả 2 trên đều thất bại)
    result = _try_xlrd(file_bytes, sheet_name)
    if result is not None:
        if not is_xls:
            warnings_list.append(f"⚠️ [{filename}] Đọc bằng xlrd fallback.")
        return result, warnings_list

    return None, [f"❌ [{filename}] Không thể đọc file bằng bất kỳ engine nào."]


def get_sheet_names(file_bytes: bytes, filename: str) -> list[str]:
    """Lấy danh sách tên sheet mà không đọc dữ liệu."""
    result, _ = safe_read_excel(file_bytes, filename)
    if result is not None:
        return list(result.keys())
    return []


# ============================================================================
# 2. REGEX ENGINE BÓC TÁCH CỘT NOTED
# ============================================================================

# Patterns
_RE_TAI_XE = re.compile(
    r"(?:Tlx|Tài\s*xế|TX)\s*[:\-]?\s*([A-ZÀ-Ỹa-zà-ỹ\s]{2,30}?)(?=\s*(?:Bks|Sdt|Số|$|\d|,|;))",
    re.IGNORECASE,
)
_RE_BIEN_SO = re.compile(
    r"(?:Bks\s*[:\-]?\s*)?(\b\d{2}[A-Z]\d?[-\s\.]?\d{4,5}\b)", re.IGNORECASE
)
_RE_SDT = re.compile(r"(?:Sdt\s*[:\-]?\s*)?(0[3-9]\d{8})")
_RE_CCCD = re.compile(r"(?:Số\s*cccd\s*[:\-]?\s*)?(\b\d{12}\b)", re.IGNORECASE)
_RE_CUA_XUAT = re.compile(r"Số\s*cửa\s*[:\-]?\s*(\d+)", re.IGNORECASE)
_RE_TAI_TRONG = re.compile(r"Tt\s*[:\-]?\s*([\d.,]+\s*[Tt]?)", re.IGNORECASE)
_RE_GHEP_XE = re.compile(
    r"(chung\s+xe\s+.*?(?:kiện|thùng|ctns?))", re.IGNORECASE
)


def _safe_search(pattern: re.Pattern, text: str) -> str:
    """Trả về group(1) hoặc '' nếu không match."""
    m = pattern.search(text)
    return m.group(1).strip() if m else ""


def parse_noted_column(series: pd.Series) -> pd.DataFrame:
    """
    Bóc tách cột NOTED thành 7 cột mới.

    Returns:
        DataFrame với cột: Tai_Xe, Bien_So_Xe, SDT_Tai_Xe, CCCD,
                            Cua_Xuat, Tai_Trong, Ghi_Chu_Ghep_Xe
    """
    records = []
    for val in series.fillna("").astype(str):
        records.append(
            {
                "Tai_Xe": _safe_search(_RE_TAI_XE, val),
                "Bien_So_Xe": _safe_search(_RE_BIEN_SO, val),
                "SDT_Tai_Xe": _safe_search(_RE_SDT, val),
                "CCCD": _safe_search(_RE_CCCD, val),
                "Cua_Xuat": _safe_search(_RE_CUA_XUAT, val),
                "Tai_Trong": _safe_search(_RE_TAI_TRONG, val),
                "Ghi_Chu_Ghep_Xe": _safe_search(_RE_GHEP_XE, val),
            }
        )
    return pd.DataFrame(records, index=series.index)


# ============================================================================
# 3. MD5 HASH
# ============================================================================

def compute_md5(file_bytes: bytes) -> str:
    """Tính MD5 hash cho nội dung file."""
    return hashlib.md5(file_bytes).hexdigest()


# ============================================================================
# 4. HELPERS CHUẨN HÓA
# ============================================================================

def normalize_col_name(col: str) -> str:
    """Chuẩn hóa tên cột: strip, lowercase, bỏ ký tự thừa."""
    if not isinstance(col, str):
        col = str(col)
    col = col.strip().lower()
    col = re.sub(r"\s+", " ", col)
    return col


def is_blank(value: Any) -> bool:
    """True nếu value là None/NaN/chuỗi rỗng/'nan'/'none'."""
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return str(value).strip().lower() in ("", "nan", "nat", "none", "null", "<na>", "n/a", "-")


def clean_asn(value: Any) -> str:
    """
    Chuẩn hóa mã ASN về dạng thống nhất (ví dụ ``7304070A``).

    - Bỏ khoảng trắng, chuyển uppercase
    - Bóc phần số ASN 6-8 chữ số kèm 0-1 chữ cái nếu chuỗi chứa tiền tố/hậu tố
    - Trả về chuỗi rỗng với giá trị rỗng
    """
    if is_blank(value):
        return ""
    text = str(value).strip().upper()
    match = re.search(r"\b(\d{6,8}[A-Z]?)\b", text)
    return match.group(1) if match else text


def find_header_row(df: pd.DataFrame, keywords: list[str], min_match: int = 3) -> int:
    """
    Tìm dòng chứa ≥ min_match keywords (case-insensitive) → coi là header.
    Trả về index dòng, hoặc -1 nếu không tìm thấy.
    """
    kw_lower = [k.lower().strip() for k in keywords]
    for idx in range(min(len(df), 50)):  # Chỉ quét 50 dòng đầu
        row_vals = [str(v).strip().lower() for v in df.iloc[idx].values if pd.notna(v)]
        matched = sum(1 for kw in kw_lower if any(kw in v for v in row_vals))
        if matched >= min_match:
            return idx
    return -1


def coerce_numeric(series: pd.Series) -> pd.Series:
    """
    Chuyển về số, lỗi thì NaN.

    Hỗ trợ thêm các định dạng thực tế từ file Excel/ERP:
      - Dấu phẩy phân tách hàng nghìn: ``"1,234"`` → ``1234``
      - Khoảng trắng thừa / non-breaking space
      - Số âm trong ngoặc đơn: ``"(12)"`` → ``-12``
      - Chuỗi rỗng, "-", "N/A", "nan" → ``NaN``
    """
    if series is None:
        return pd.Series(dtype="float64")
    if not isinstance(series, pd.Series):
        series = pd.Series(series)

    if pd.api.types.is_numeric_dtype(series):
        return series

    cleaned = (
        series.astype("string")
        .str.replace("\u00a0", "", regex=False)
        .str.replace("\u202f", "", regex=False)
        .str.replace(",", "", regex=False)
        .str.strip()
    )
    cleaned = cleaned.str.replace(r"^\(\s*([\d.]+)\s*\)$", r"-\1", regex=True)
    cleaned = cleaned.replace(
        {
            "": pd.NA,
            "-": pd.NA,
            "--": pd.NA,
            "n/a": pd.NA,
            "N/A": pd.NA,
            "nan": pd.NA,
            "NaN": pd.NA,
            "None": pd.NA,
            "none": pd.NA,
        }
    )
    return pd.to_numeric(cleaned, errors="coerce")


def norm_sheet_name(name: str) -> str:
    """Chuẩn hóa tên sheet: strip khoảng trắng thừa và lowercase."""
    return str(name).strip().lower()


def parse_excel_date(val: Any) -> Any:
    """
    Chuyển đổi giá trị ngày tháng từ Excel:
    Nếu là số serial trong khoảng 40000 - 55000: dùng pd.to_datetime(val, unit='D', origin='1899-12-30').
    Nếu là chuỗi hoặc datetime: parse thông thường (hỗ trợ dayfirst).
    Trả về pd.Timestamp hoặc pd.NaT.
    """
    if pd.isna(val) or val is None or val == "" or str(val).strip() == "":
        return pd.NaT
    if isinstance(val, (pd.Timestamp, datetime.datetime, datetime.date)):
        return pd.to_datetime(val)
    # Kiểm tra số serial Excel (ví dụ 45892, 46099)
    try:
        num = float(val)
        if 40000 <= num <= 55000:
            return pd.to_datetime(num, unit="D", origin="1899-12-30")
    except (ValueError, TypeError):
        pass
    # Chuyển đổi chuỗi thông thường
    val_str = str(val).strip()
    if re.match(r"^\d{4}[-/]", val_str):
        return pd.to_datetime(val_str, errors="coerce", dayfirst=False)
    return pd.to_datetime(val_str, errors="coerce", dayfirst=True)


def coerce_date(series: pd.Series) -> pd.Series:
    """
    Chuyển về datetime, hỗ trợ cả chuỗi ngày tháng (dayfirst=True),
    datetime object và số serial Excel trong khoảng 40000 - 55000.
    """
    return series.apply(parse_excel_date)


def extract_dash_code(style: str) -> str:
    """Tách Dash code từ STYLE# (ví dụ PF5462-10 → -10)."""
    if not isinstance(style, str):
        return ""
    m = re.search(r"(-[A-Za-z0-9]{2,3})$", style.strip())
    return m.group(1) if m else ""


def make_unique_columns(cols: list[Any]) -> list[str]:
    """
    Đảm bảo danh sách tên cột luôn duy nhất (unique), không bị trùng lặp.
    Nếu gặp tên trùng, tự động gắn hậu tố _1, _2, _3...
    Chống lỗi PyArrow ValueError: Duplicate column names found khi Streamlit render bảng.
    """
    seen: dict[str, int] = {}
    unique_cols = []
    for i, col in enumerate(cols):
        base = str(col).strip() if pd.notna(col) and str(col).strip() != "" else f"Col_{i}"
        if base in seen:
            seen[base] += 1
            unique_cols.append(f"{base}_{seen[base]}")
        else:
            seen[base] = 0
            unique_cols.append(base)
    return unique_cols
