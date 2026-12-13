"""
feishu_sync.py – Module 7: Feishu Smart Updater & AI Cross-Sync Engine
=====================================================================
Hệ thống tự động hóa đồng bộ & cập nhật hai chiều giữa nhóm chat Feishu/Zalo
với file nghiệp vụ 'Shipping note - Lacoste-VA2.xlsx' (sheet ' GCL detail').

Bao gồm các tính năng chính:
  1. extract_anchors()                  — Trích xuất hệ thống khóa neo (ASN, PO, MPS, Line)
  2. auto_cross_fill()                  — Tự động điền chéo dữ liệu từ HCX, Trucksheet, SI
  3. filter_pending_questions()         — Lọc việc tồn theo từng PIC & tạo mẫu câu hỏi Feishu
  4. build_asn_update_status()          — Tổng hợp ASN còn thiếu thông tin trong Shipping note
  5. build_rows_without_asn()           — Liệt kê các dòng còn trống mã ASN trong Shipping note
  6. parse_feishu_chat()                — Bộ phân tích Hybrid (Gemini AI + Heuristic Slang)
  7. apply_updates_to_shipping_note()   — Áp dụng các cập nhật được duyệt vào file Excel gốc
"""

from __future__ import annotations

import datetime
import io
import json
import re
import urllib.error
import urllib.request
import warnings
import zipfile
from typing import Any, Optional, Union

import openpyxl
import pandas as pd

# Tắt các cảnh báo không gây lỗi (UserWarning) của openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from utils import (
    _repair_xlsx_styles,
    clean_asn as clean_asn_value,
    coerce_numeric,
    is_blank,
    norm_sheet_name,
    normalize_col_name,
    parse_excel_date,
)


# ============================================================================
# CẤU HÌNH CÁC TRƯỜNG ĐÁNH GIÁ "ASN ĐÃ CẬP NHẬT"
# ============================================================================

# Nhãn hiển thị -> danh sách alias tên cột có thể gặp trong các phiên bản
# Shipping note / Book gop. Thứ tự trong dict cũng là thứ tự gợi ý trên UI.
ASN_UPDATE_FIELD_ALIASES: dict[str, list[str]] = {
    "SONumber": ["sonumber", "so number", "so"],
    "Cargo loading date": ["cargo loading date", "crd"],
    "NOTE - HBL": ["note - hbl", "note-hbl", "hbl"],
    "HỆ thống book": ["hệ thống book", "he thong book"],
    "Inspection result": ["inspection result"],
    "Green light": ["green light"],
    "ETD": ["etd"],
    "Booking date": ["booking date"],
}

# Bốn trường vận hành cốt lõi. Green light/ETD thường trống toàn bộ trong
# dữ liệu thật nên chỉ để người dùng tự chọn khi cần.
DEFAULT_ASN_UPDATE_FIELDS: list[str] = [
    "SONumber",
    "Cargo loading date",
    "NOTE - HBL",
    "Inspection result",
]

# Cột hiển thị cho danh sách dòng chưa có mã ASN.
# (nhãn hiển thị, danh sách alias tên cột trong các phiên bản file khác nhau)
MISSING_ASN_COLUMN_SPECS: list[tuple[str, list[str]]] = [
    ("No", ["no"]),
    ("Line", ["line", "chuyen"]),
    ("STYLE", ["style", "style#"]),
    ("MPS#", ["mps#", "mps"]),
    ("Buyer PO#", ["buyer po#", "buyer po", "po#", "po"]),
    ("Color", ["color"]),
    ("Order qty", ["order qty", "order qty."]),
    ("ctns", ["ctns", "ctn", "carton"]),
    ("cbm", ["cbm"]),
    ("kgs", ["kgs", "kg", "gw_kg"]),
    ("SONumber", ["sonumber", "so number", "so"]),
    ("PIC", ["pic"]),
    ("HỆ thống book", ["hệ thống book", "he thong book"]),
    ("Cargo loading date", ["cargo loading date", "crd"]),
    ("NOTE - HBL", ["note - hbl", "note-hbl", "hbl"]),
    ("Inspection result", ["inspection result"]),
    ("Destination2", ["destination2", "destination"]),
    ("Final Des", ["final des"]),
]

MISSING_ASN_OUTPUT_COLUMNS: list[str] = [
    "data_row",
    *[label for label, _ in MISSING_ASN_COLUMN_SPECS],
]


# ============================================================================
# 1. TRÍCH XUẤT HỆ THỐNG ANCHORS TỪ GCL DETAIL
# ============================================================================

def extract_anchors(gcl_df: pd.DataFrame) -> dict[str, Any]:
    """
    Trích xuất danh mục khóa neo (Anchors) từ DataFrame sheet ' GCL detail'.

    Hỗ trợ mapping:
      - ASN -> NHIỀU row index (một ASN thường trải trên nhiều dòng color/size)
      - Buyer PO# -> row index
      - MPS# -> row index
      - Line -> row index

    Lưu ý: ``asn_to_row`` chỉ giữ dòng đầu tiên để tương thích code cũ;
    ``asn_to_rows`` là danh sách đầy đủ và được dùng cho cross-fill/update.
    """
    anchors = {
        "asn_to_row": {},      # asn_str -> int row_idx (first match)
        "asn_to_rows": {},     # asn_str -> list[int] (all matching rows)
        "po_to_rows": {},      # po_str -> list[int]
        "mps_to_rows": {},     # mps_str -> list[int]
        "line_to_rows": {},    # line_str -> list[int]
        "all_asns": set(),
        "all_pos": set(),
        "all_mps": set(),
        "row_data": {},        # row_idx -> dict of column values
    }

    if gcl_df is None or gcl_df.empty:
        return anchors

    col_map = {normalize_col_name(c): c for c in gcl_df.columns}

    c_asn = col_map.get("asn") or col_map.get("asn#")
    c_po = col_map.get("buyer po#") or col_map.get("buyer po") or col_map.get("po#")
    c_mps = col_map.get("mps#") or col_map.get("mps")
    c_line = col_map.get("line") or col_map.get("chuyen")

    for idx, row in gcl_df.iterrows():
        r_dict = row.to_dict()
        anchors["row_data"][idx] = r_dict

        if c_asn and pd.notna(row.get(c_asn)):
            clean_asn = clean_asn_value(row[c_asn])
            if clean_asn:
                anchors["asn_to_row"].setdefault(clean_asn, idx)
                anchors["asn_to_rows"].setdefault(clean_asn, []).append(idx)
                anchors["all_asns"].add(clean_asn)

        if c_po and pd.notna(row.get(c_po)):
            val_po = str(row[c_po]).strip()
            if val_po.endswith(".0"):
                val_po = val_po[:-2]
            if val_po and val_po.lower() != "nan":
                anchors["po_to_rows"].setdefault(val_po, []).append(idx)
                anchors["all_pos"].add(val_po)

        if c_mps and pd.notna(row.get(c_mps)):
            val_mps = str(row[c_mps]).strip().upper()
            if val_mps and val_mps != "NAN":
                anchors["mps_to_rows"].setdefault(val_mps, []).append(idx)
                anchors["all_mps"].add(val_mps)

        if c_line and pd.notna(row.get(c_line)):
            val_line = str(row[c_line]).strip()
            if val_line and val_line.lower() != "nan":
                anchors["line_to_rows"].setdefault(val_line, []).append(idx)

    return anchors


# ============================================================================
# 2. AUTO CROSS-FILL TỪ CÁC NGUỒN CHỨNG TỪ VÀO GCL DETAIL
# ============================================================================

def auto_cross_fill(
    gcl_df: pd.DataFrame,
    hcx_df: Optional[pd.DataFrame] = None,
    trucksheet_data: Optional[list] = None,
    si_data: Optional[list] = None,
) -> tuple[pd.DataFrame, list[dict[str, Any]]]:
    """
    Tự động đối chiếu chéo và điền dữ liệu còn thiếu vào ' GCL detail':
      - SONumber từ Hàng Chờ Xuất (cột SO)
      - Cargo loading date từ Hàng Chờ Xuất (cột CRD hoặc ngày xuất)
      - NOTE - HBL / HỆ thống book từ Trucksheet (Booking No) hoặc SI

    Điểm quan trọng: một ASN có thể nằm trên nhiều dòng (nhiều color/size).
    Hàm này cập nhật **tất cả** các dòng thuộc ASN, không chỉ dòng đầu tiên.

    Returns:
      (updated_df, proposed_changes)
    """
    if gcl_df is None or gcl_df.empty:
        return pd.DataFrame(), []

    updated_df = gcl_df.copy()
    changes_log: list[dict[str, Any]] = []
    applied_keys: set[tuple[Any, str]] = set()

    anchors = extract_anchors(updated_df)
    col_map = {normalize_col_name(c): c for c in updated_df.columns}

    col_so = col_map.get("sonumber")
    col_hbl = col_map.get("note - hbl") or col_map.get("note-hbl")
    col_bk_sys = col_map.get("hệ thống book") or col_map.get("he thong book")
    col_load_date = col_map.get("cargo loading date")
    col_note = col_map.get("note")

    def _propose(
        row_idx: Any,
        col_name: Optional[str],
        new_val: Any,
        field_label: str,
        source: str,
        confidence: float,
        raw_text: str,
    ) -> None:
        """Chỉ điền khi ô đang trống và chưa có đề xuất trùng cho cùng dòng/cột."""
        if not col_name or col_name not in updated_df.columns:
            return
        if is_blank(new_val) or (row_idx, col_name) in applied_keys:
            return
        current = updated_df.at[row_idx, col_name]
        if not is_blank(current):
            return
        updated_df.at[row_idx, col_name] = new_val
        applied_keys.add((row_idx, col_name))
        changes_log.append({
            "approved": True,
            "row_idx": row_idx,
            "anchor": anchor_label,
            "anchor_type": "ASN",
            "field": field_label,
            "old_val": "",
            "new_val": new_val,
            "source": source,
            "confidence": confidence,
            "raw_text": raw_text,
        })

    # 1. Điền từ Hàng Chờ Xuất (HCX)
    if hcx_df is not None and not hcx_df.empty:
        for _, h_row in hcx_df.iterrows():
            anchor_label = clean_asn_value(h_row.get("ASN", ""))
            if not anchor_label:
                continue
            target_rows = anchors["asn_to_rows"].get(anchor_label, [])
            if not target_rows:
                continue

            so_val = str(h_row.get("SO", "")).strip()
            crd_val = str(h_row.get("CRD", "")).strip()

            for r_idx in target_rows:
                if so_val and so_val.lower() != "nan":
                    _propose(
                        r_idx, col_so, so_val, "SONumber", "Hàng Chờ Xuất", 0.99,
                        f"Bóc tách từ cột SO của ASN {anchor_label} trong Hàng Chờ Xuất",
                    )
                if crd_val and crd_val.lower() != "nan":
                    _propose(
                        r_idx, col_load_date, crd_val, "Cargo loading date", "Hàng Chờ Xuất", 0.95,
                        f"Cập nhật ngày đóng hàng từ CRD {crd_val}",
                    )

    # 2. Điền từ Trucksheet
    if trucksheet_data:
        for ts_item in trucksheet_data:
            if not isinstance(ts_item, dict):
                continue
            hdr = ts_item.get("header_info", {}) or {}
            bk_no = str(hdr.get("Booking No") or hdr.get("Booking") or "").strip()
            cargo = ts_item.get("cargo_detail")
            if not isinstance(cargo, pd.DataFrame) or cargo.empty or not bk_no:
                continue

            cargo_cols = {normalize_col_name(c): c for c in cargo.columns}
            asn_col = cargo_cols.get("asn") or cargo_cols.get("remark")
            if not asn_col:
                continue

            for _, c_row in cargo.iterrows():
                anchor_label = clean_asn_value(c_row.get(asn_col, ""))
                if not anchor_label:
                    continue
                for r_idx in anchors["asn_to_rows"].get(anchor_label, []):
                    _propose(
                        r_idx, col_hbl, bk_no, "NOTE - HBL", "Trucksheet", 0.98,
                        f"Gán Booking No {bk_no} từ Trucksheet",
                    )
                    _propose(
                        r_idx, col_bk_sys, bk_no, "HỆ thống book", "Trucksheet", 0.95,
                        f"Gán Booking No {bk_no} vào hệ thống book",
                    )

    # 3. Điền Booking No từ SI nếu SI có metadata (một số file SI ghi booking trong header)
    if si_data:
        for si_item in si_data:
            if not isinstance(si_item, dict):
                continue
            meta = si_item.get("packing_metadata") or {}
            bk_no = str(meta.get("Booking No") or meta.get("Booking No.") or "").strip()
            detail = si_item.get("packing_detail")
            if not bk_no or not isinstance(detail, pd.DataFrame) or detail.empty:
                continue
            detail_cols = {normalize_col_name(c): c for c in detail.columns}
            asn_col = detail_cols.get("asn") or detail_cols.get("remark")
            if not asn_col:
                continue
            for _, d_row in detail.iterrows():
                anchor_label = clean_asn_value(d_row.get(asn_col, ""))
                for r_idx in anchors["asn_to_rows"].get(anchor_label, []):
                    _propose(
                        r_idx, col_hbl, bk_no, "NOTE - HBL", "Shipping Instruction", 0.90,
                        f"Gán Booking No {bk_no} từ SI",
                    )

    return updated_df, changes_log


# ============================================================================
# 3. LỌC VIỆC TỒN THEO PIC & TẠO TIN NHẮN MẪU CHO FEISHU
# ============================================================================

def filter_pending_questions(
    gcl_df: pd.DataFrame,
    pics: Optional[list[str]] = None,
    max_items: int = 15,
) -> dict[str, dict[str, Any]]:
    """
    Lọc danh sách các đơn hàng còn thiếu thông tin quan trọng theo từng PIC
    (Chất, Nhâm, Hiền...) và tạo mẫu tin nhắn hỏi việc định dạng sẵn để copy lên Feishu.

    Quy tắc:
      - Bỏ qua các dòng đã xuất (``Exported = Y``) hoặc đã shipped — không còn
        cần nhắc việc.
      - Một đơn chỉ được tính là thiếu khi thật sự trống, không tính giá trị
        ``"nan"`` / ``"-"``.
    """
    results: dict[str, dict[str, Any]] = {}
    if gcl_df is None or gcl_df.empty:
        return results

    col_map = {normalize_col_name(c): c for c in gcl_df.columns}

    c_pic = col_map.get("pic")
    c_asn = col_map.get("asn") or col_map.get("asn#")
    c_po = col_map.get("buyer po#") or col_map.get("buyer po") or col_map.get("po#")
    c_style = col_map.get("style") or col_map.get("style#")
    c_line = col_map.get("line")
    c_so = col_map.get("sonumber")
    c_inspect = col_map.get("inspection result")
    c_green = col_map.get("green light")
    c_crd = col_map.get("cargo loading date")
    c_exported = col_map.get("exported") or col_map.get("shipped")

    if not c_pic:
        return results

    available_pics = [str(p).strip() for p in gcl_df[c_pic].dropna().unique() if str(p).strip()]
    target_pics = pics if pics else available_pics

    for pic in target_pics:
        sub = gcl_df[gcl_df[c_pic].astype(str).str.strip().str.lower() == pic.lower()].copy()
        if sub.empty:
            continue

        pending_items: list[dict[str, Any]] = []

        def _disp(value: Any) -> str:
            return "" if is_blank(value) else str(value).strip()

        for idx, row in sub.iterrows():
            # Bỏ qua đơn đã xuất / đã shipped
            if c_exported:
                exported_val = str(row.get(c_exported, "")).strip().upper()
                if exported_val in ("Y", "YES", "TRUE", "1", "EXPORTED", "SHIPPED", "DONE"):
                    continue

            missing_reasons = []

            # Kiểm tra SO Number
            if c_so and is_blank(row.get(c_so)):
                missing_reasons.append("Thiếu SONumber")

            # Kiểm tra Inspection result
            if c_inspect:
                ins_val = str(row.get(c_inspect, "")).strip()
                if is_blank(ins_val) or "chờ" in ins_val.lower() or "kiểm lại" in ins_val.lower():
                    missing_reasons.append("Chưa có kết quả kiểm hàng / Cần kiểm lại")

            # Kiểm tra Green light
            if c_green and is_blank(row.get(c_green)):
                missing_reasons.append("Chưa có Green light")

            # Kiểm tra Ngày đóng hàng
            if c_crd and is_blank(row.get(c_crd)):
                missing_reasons.append("Chưa có ngày đóng hàng (Cargo loading date)")

            if missing_reasons:
                pending_items.append({
                    "row_idx": idx,
                    "ASN": _disp(row.get(c_asn)) if c_asn else "",
                    "PO#": _disp(row.get(c_po)) if c_po else "",
                    "STYLE#": _disp(row.get(c_style)) if c_style else "",
                    "Line": _disp(row.get(c_line)) if c_line else "",
                    "Missing": ", ".join(missing_reasons),
                })

        if not pending_items:
            continue

        # Tạo mẫu tin nhắn định dạng cho Feishu
        draft_lines = [
            f"📢 [NHẮC VIỆC XUẤT HÀNG LACOSTE VA2] - Kính gửi @{pic}",
            f"Bộ phận Logistics rà soát hồ sơ xuất khẩu thấy còn {len(pending_items)} đơn hàng cần Quý bạn cập nhật gấp thông tin:",
            "",
        ]

        for i, item in enumerate(pending_items[:max_items], 1):
            draft_lines.append(
                f"{i}. ASN: {item['ASN']} | PO: {item['PO#']} | Style: {item['STYLE#']} (Chuyền: {item['Line']})\n"
                f"   👉 Tình trạng: {item['Missing']}"
            )

        if len(pending_items) > max_items:
            draft_lines.append(f"... và còn {len(pending_items) - max_items} đơn hàng khác nữa trong danh sách đính kèm.")

        draft_lines.append("")
        draft_lines.append("Nhờ bạn phản hồi trực tiếp vào tin nhắn này để hệ thống tự động ghi nhận nhé. Cảm ơn bạn!")

        results[pic] = {
            "count": len(pending_items),
            "df": pd.DataFrame(pending_items),
            "draft": "\n".join(draft_lines),
        }

    return results


# ============================================================================
# 4. TỔNG HỢP TRẠNG THÁI CẬP NHẬT ASN TRONG SHIPPING NOTE
# ============================================================================

def available_asn_update_fields(gcl_df: pd.DataFrame) -> list[str]:
    """
    Trả về các nhãn trường có thể kiểm tra dựa trên những cột thực tế có trong
    DataFrame. Dùng để dựng multiselect trên UI mà không hiển thị trường không
    tồn tại.
    """
    if gcl_df is None or gcl_df.empty:
        return []
    available_cols = {normalize_col_name(c) for c in gcl_df.columns}
    return [
        label
        for label, aliases in ASN_UPDATE_FIELD_ALIASES.items()
        if any(normalize_col_name(alias) in available_cols for alias in aliases)
    ]


def build_asn_update_status(
    gcl_df: pd.DataFrame,
    fields: Optional[list[str]] = None,
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """
    Tổng hợp trạng thái cập nhật thông tin theo **từng ASN** trong GCL detail.

    Một ASN thường trải trên nhiều dòng color/size. Hàm gộp tất cả các dòng
    đó lại và coi một trường là "đã cập nhật" khi ASN có **ít nhất một dòng**
    mang giá trị. Các dòng còn trống vẫn được thống kê trong
    ``blank_row_details`` để phát hiện trường hợp cập nhật chưa đồng đều.

    Parameters
    ----------
    gcl_df : pd.DataFrame
        DataFrame sheet `` GCL detail`` đã parse.
    fields : list[str] | None
        Danh sách nhãn trường cần kiểm tra. Mặc định dùng
        ``DEFAULT_ASN_UPDATE_FIELDS``. Nhãn không có cột tương ứng sẽ được
        coi là thiếu ở mọi ASN (không gây lỗi).

    Returns
    -------
    tuple[pd.DataFrame, dict[str, Any]]
        - DataFrame cấp ASN, sắp xếp ASN thiếu nhiều trường lên trước.
        - Summary gồm tổng ASN, số đã xuất, số đã cập nhật đủ/chưa đủ và
          thống kê thiếu theo từng trường.
    """
    if fields is None:
        requested_fields = list(DEFAULT_ASN_UPDATE_FIELDS)
    elif isinstance(fields, str):
        requested_fields = [fields]
    else:
        requested_fields = list(fields)
    # Giữ thứ tự nhưng loại nhãn trùng lặp.
    requested_fields = list(dict.fromkeys(requested_fields))

    empty_columns = [
        "asn", "po", "style", "line", "pic", "rows", "exported",
        *requested_fields,
        "missing_count", "missing_fields", "blank_row_details", "status",
    ]
    empty_summary: dict[str, Any] = {
        "total_asn": 0,
        "active_asn": 0,
        "exported_asn": 0,
        "updated_asn": 0,
        "incomplete_asn": 0,
        "fields": requested_fields,
        "field_stats": {label: 0 for label in requested_fields},
        "field_missing_rows": {label: 0 for label in requested_fields},
    }

    if gcl_df is None or gcl_df.empty:
        return pd.DataFrame(columns=empty_columns), empty_summary

    col_map = {normalize_col_name(c): c for c in gcl_df.columns}
    c_asn = col_map.get("asn") or col_map.get("asn#")
    if not c_asn:
        return pd.DataFrame(columns=empty_columns), empty_summary

    def _resolve_field(label: str) -> Optional[str]:
        for alias in ASN_UPDATE_FIELD_ALIASES.get(label, [label]):
            col = col_map.get(normalize_col_name(alias))
            if col is not None:
                return col
        return None

    resolved_fields = {label: _resolve_field(label) for label in requested_fields}

    # Chuẩn hóa ASN và bỏ các dòng không có mã.
    base = gcl_df.copy()
    base["_asn"] = base[c_asn].map(clean_asn_value)
    base = base[base["_asn"].astype(str).str.strip().ne("")]
    if base.empty:
        return pd.DataFrame(columns=empty_columns), empty_summary

    blank_tokens = {"", "nan", "nat", "none", "null", "<na>", "n/a", "-"}

    def _blank_mask(series: pd.Series) -> pd.Series:
        text = series.astype(str).str.strip().str.lower()
        return series.isna() | text.isin(blank_tokens)

    def _cell_text(value: Any) -> str:
        if is_blank(value):
            return ""
        if isinstance(value, (datetime.datetime, datetime.date)):
            return value.strftime("%d/%m/%Y")
        return str(value).strip()

    grouped = base.groupby("_asn", sort=False)
    out = pd.DataFrame({"rows": grouped.size()})
    out.index.name = "asn"

    def _first_values(col: Optional[str]) -> pd.Series:
        if col is None:
            return pd.Series("", index=out.index, dtype="object")
        blank = _blank_mask(base[col])
        values = base.loc[~blank].groupby("_asn", sort=False)[col].first()
        return values.reindex(out.index).map(_cell_text)

    c_po = (
        col_map.get("buyer po#")
        or col_map.get("buyer po")
        or col_map.get("po#")
        or col_map.get("po")
    )
    c_style = col_map.get("style") or col_map.get("style#")
    c_line = col_map.get("line") or col_map.get("chuyen")
    c_pic = col_map.get("pic")
    c_exported = col_map.get("exported") or col_map.get("shipped")

    out["po"] = _first_values(c_po)
    out["style"] = _first_values(c_style)
    out["line"] = _first_values(c_line)
    out["pic"] = _first_values(c_pic)

    if c_exported:
        exported_text = base[c_exported].astype(str).str.strip().str.upper()
        exported_values = {"Y", "YES", "TRUE", "1", "EXPORTED", "SHIPPED", "DONE"}
        exported_mask = exported_text.isin(exported_values)
        out["exported"] = (
            exported_mask.groupby(base["_asn"], sort=False)
            .all()
            .reindex(out.index, fill_value=False)
            .astype(bool)
        )
    else:
        out["exported"] = False

    missing_flags: dict[str, pd.Series] = {}
    blank_row_counts: dict[str, pd.Series] = {}

    for label in requested_fields:
        col = resolved_fields.get(label)
        if col is None:
            out[label] = ""
            missing_flags[label] = pd.Series(True, index=out.index)
            blank_row_counts[label] = out["rows"].astype(int)
            continue

        out[label] = _first_values(col)
        blank = _blank_mask(base[col])
        present = (
            (~blank).groupby(base["_asn"], sort=False)
            .any()
            .reindex(out.index, fill_value=False)
            .astype(bool)
        )
        missing_flags[label] = ~present
        blank_row_counts[label] = (
            blank.groupby(base["_asn"], sort=False)
            .sum()
            .reindex(out.index, fill_value=0)
            .astype(int)
        )

    missing_df = pd.DataFrame(missing_flags, index=out.index)
    out["missing_count"] = missing_df.sum(axis=1).astype(int)
    out["missing_fields"] = missing_df.apply(
        lambda r: ", ".join(label for label in requested_fields if bool(r[label])),
        axis=1,
    )

    details: list[str] = []
    for asn_value in out.index:
        total_rows = int(out.at[asn_value, "rows"])
        parts: list[str] = []
        for label in requested_fields:
            n_blank = int(blank_row_counts[label].loc[asn_value])
            if n_blank > 0:
                parts.append(f"{label}: {n_blank}/{total_rows} dòng")
        details.append("; ".join(parts))
    out["blank_row_details"] = details

    out["status"] = out["missing_count"].map(
        lambda n: "Đã cập nhật" if int(n) == 0 else "Chưa cập nhật"
    )

    out = out.reset_index()
    ordered_cols = [
        "asn", "po", "style", "line", "pic", "rows", "exported",
        *requested_fields,
        "missing_count", "missing_fields", "blank_row_details", "status",
    ]
    out = out[ordered_cols]
    out = out.sort_values(
        ["missing_count", "asn"], ascending=[False, True], kind="stable"
    ).reset_index(drop=True)

    summary: dict[str, Any] = {
        "total_asn": int(len(out)),
        "active_asn": int((~out["exported"].astype(bool)).sum()),
        "exported_asn": int(out["exported"].astype(bool).sum()),
        "updated_asn": int((out["missing_count"] == 0).sum()),
        "incomplete_asn": int((out["missing_count"] > 0).sum()),
        "fields": requested_fields,
        "field_stats": {
            label: int(missing_df[label].sum()) for label in requested_fields
        },
        "field_missing_rows": {
            label: int(blank_row_counts[label].sum()) for label in requested_fields
        },
    }
    return out, summary


# ============================================================================
# 5. DANH SÁCH CÁC DÒNG CHƯA CÓ MÃ ASN
# ============================================================================

def build_rows_without_asn(
    gcl_df: pd.DataFrame,
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """
    Liệt kê các dòng trong sheet `` GCL detail`` đang để trống ô ASN.

    Đây là các dòng hàng thật (có Line / Style / PO / Color / số lượng) nhưng
    chưa được gán mã ASN, nên bị loại khỏi mọi kiểm tra cấp ASN, điền chéo và
    đối chiếu chứng từ. Hàm giữ nguyên thứ tự dòng trong sheet để người dùng dễ
    đối chiếu lại với file Excel gốc.

    Returns
    -------
    tuple[pd.DataFrame, dict[str, Any]]
        - DataFrame chỉ gồm các dòng trống ASN, kèm cột ``data_row`` (thứ tự
          dòng dữ liệu, 1-based) và các cột nhận diện chính.
        - Summary: tổng số dòng, số PO/Line/Style/MPS, tổng số lượng/CTN/CBM/kg
          và phân bố theo PIC.
    """
    summary: dict[str, Any] = {
        "total_rows": 0,
        "po_count": 0,
        "line_count": 0,
        "style_count": 0,
        "mps_count": 0,
        "qty_sum": 0.0,
        "ctn_sum": 0.0,
        "cbm_sum": 0.0,
        "kg_sum": 0.0,
        "by_pic": {},
    }
    empty_df = pd.DataFrame(columns=MISSING_ASN_OUTPUT_COLUMNS)

    if gcl_df is None or gcl_df.empty:
        return empty_df, summary

    col_map = {normalize_col_name(c): c for c in gcl_df.columns}
    c_asn = col_map.get("asn") or col_map.get("asn#")
    if not c_asn:
        return empty_df, summary

    blank_mask = gcl_df[c_asn].map(clean_asn_value).eq("")
    missing = gcl_df.loc[blank_mask]
    if missing.empty:
        return empty_df, summary

    data_rows = [
        position
        for position, is_missing in enumerate(blank_mask.tolist(), start=1)
        if is_missing
    ]
    output = pd.DataFrame({"data_row": data_rows})

    resolved: dict[str, str] = {}
    for label, aliases in MISSING_ASN_COLUMN_SPECS:
        actual = next(
            (
                col_map[normalize_col_name(alias)]
                for alias in aliases
                if normalize_col_name(alias) in col_map
            ),
            None,
        )
        if actual is not None:
            resolved[label] = actual
            output[label] = missing[actual].to_numpy()
        else:
            output[label] = ""

    def _distinct_count(label: str) -> int:
        actual = resolved.get(label)
        if actual is None:
            return 0
        values = missing[actual].map(
            lambda v: "" if is_blank(v) else str(v).strip()
        )
        return int(values[values.ne("")].nunique())

    def _numeric_sum(label: str) -> float:
        actual = resolved.get(label)
        if actual is None:
            return 0.0
        return float(coerce_numeric(missing[actual]).fillna(0).sum())

    summary["total_rows"] = int(len(output))
    summary["po_count"] = _distinct_count("Buyer PO#")
    summary["line_count"] = _distinct_count("Line")
    summary["style_count"] = _distinct_count("STYLE")
    summary["mps_count"] = _distinct_count("MPS#")
    summary["qty_sum"] = _numeric_sum("Order qty")
    summary["ctn_sum"] = _numeric_sum("ctns")
    summary["cbm_sum"] = _numeric_sum("cbm")
    summary["kg_sum"] = _numeric_sum("kgs")

    pic_actual = resolved.get("PIC")
    if pic_actual is not None:
        work = pd.DataFrame({
            "_pic": missing[pic_actual].map(
                lambda v: "" if is_blank(v) else str(v).strip()
            ),
        })
        for key, label in (
            ("qty", "Order qty"),
            ("ctns", "ctns"),
            ("cbm", "cbm"),
            ("kgs", "kgs"),
        ):
            actual = resolved.get(label)
            work[key] = (
                coerce_numeric(missing[actual]).fillna(0)
                if actual is not None
                else 0.0
            )
        work = work[work["_pic"].ne("")]
        by_pic: dict[str, dict[str, float]] = {}
        for pic, group in work.groupby("_pic", sort=False):
            by_pic[str(pic)] = {
                "rows": int(len(group)),
                "qty": float(group["qty"].sum()),
                "ctns": float(group["ctns"].sum()),
                "cbm": float(group["cbm"].sum()),
                "kgs": float(group["kgs"].sum()),
            }
        summary["by_pic"] = by_pic

    return output.reset_index(drop=True), summary


# ============================================================================
# 6. HYBRID AI & HEURISTIC SLANG CHAT PARSER CHO FEISHU
# ============================================================================

# Từ điển tiếng lóng & thuật ngữ thực tế tại nhà máy Lacoste VA2
FACTORY_SLANG_RULES = [
    # 1. Inspection result
    (re.compile(r"\b(pass|pass\s*rồi|đạt|ok\s*kiểm|kết\s*quả\s*pass)\b", re.IGNORECASE), "Inspection result", "Pass", 0.95),
    (re.compile(r"\b(\d{1,2}[./]\d{1,2}\s+tentac|tentac|tentative)\b", re.IGNORECASE), "Inspection result", "Tentac", 0.90),
    (re.compile(r"\b(test\s*fail|fail|kiểm\s*lại|rớt|hỏng)\b", re.IGNORECASE), "Inspection result", "Kiểm lại", 0.90),

    # 2. Reason / Ghi chú sản xuất
    (re.compile(r"\b(vải\s*chưa\s*về|chưa\s*có\s*vải|thiếu\s*vải|chờ\s*vải)\b", re.IGNORECASE), "REASON", "Vải chưa về", 0.92),
    (re.compile(r"\b(short\s*close|shortclose|hủy\s*phần\s*thiếu)\b", re.IGNORECASE), "Note", "Short close", 0.95),
    (re.compile(r"\b(đủ\s*hàng|bù\s*xong|đã\s*bù|giao\s*đủ)\b", re.IGNORECASE), "Note", "Đủ hàng", 0.90),

    # 3. Green light
    (re.compile(r"\b(green\s*light|gl\s*ok|bật\s*đèn\s*xanh|cho\s*xuất)\b", re.IGNORECASE), "Green light", "Green light", 0.95),

    # 4. Cargo loading date (ví dụ: "xuất ngày 05/11", "CRD 02.11.2026")
    (re.compile(
        r"(?:xuất\s*hàng|xuất|giao\s*hàng|loading|crd)\s*(?:ngày|date)?\s*[:\-]?\s*"
        r"(\d{1,2}[./]\d{1,2}(?:[./]\d{2,4})?)",
        re.IGNORECASE,
    ), "Cargo loading date", "{match}", 0.85),

    # 5. SO Number pattern
    (re.compile(r"\b(BX\d{6}|\b2026\d{8}\b|\b2026\d{6}\b)\b", re.IGNORECASE), "SONumber", "{match}", 0.98),
]


def _call_gemini_api(
    prompt_text: str,
    api_key: str,
    model: str = "gemini-1.5-flash",
) -> Optional[str]:
    """Gọi Gemini REST API trực tiếp bằng urllib chuẩn của Python."""
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    payload = {
        "contents": [
            {
                "parts": [
                    {"text": prompt_text}
                ]
            }
        ],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json",
        }
    }
    req = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            candidates = data.get("candidates", [])
            if candidates:
                return candidates[0]["content"]["parts"][0]["text"]
    except Exception:
        return None
    return None


def parse_feishu_chat(
    chat_text: str,
    anchors_dict: dict[str, Any],
    api_key: Optional[str] = None,
    model: str = "gemini-1.5-flash",
) -> list[dict[str, Any]]:
    """
    Phân tích đoạn chat phi cấu trúc từ nhóm Feishu/Zalo thành danh sách cập nhật chuẩn xác.
    
    Tự động mang theo ngữ cảnh (Context Carry-Over):
    Nếu dòng tin nhắn nói 'đã pass nhé', hệ thống tự gán vào mã đơn vừa được nhắc đến ở câu trước.
    """
    if not chat_text or not chat_text.strip():
        return []

    results: list[dict[str, Any]] = []

    # 1. THỬ DÙNG GEMINI AI NẾU CÓ API KEY
    if api_key and api_key.strip():
        ai_prompt = f"""
Bạn là chuyên gia dữ liệu logistics nhà máy may mặc Lacoste VA2.
Hãy bóc tách các cập nhật thông tin đơn hàng từ đoạn chat Feishu sau.
Danh sách các cột có thể cập nhật: 'SONumber', 'Inspection result', 'Green light', 'REASON', 'Note', 'Cargo loading date'.
Đặc biệt:
- 'pass' hoặc 'đạt' -> Inspection result: 'Pass'
- 'tentac' -> Inspection result: 'Tentac'
- 'vải chưa về' -> REASON: 'Vải chưa về'
- 'shortclose' -> Note: 'Short close'
- 'đủ hàng' / 'bù xong' -> Note: 'Đủ hàng'
- Số SO có dạng BX123456 hoặc dãy 12 chữ số.

Trả về mảng JSON với cấu trúc:
[
  {{
    "anchor": "Mã ASN hoặc PO hoặc Style",
    "anchor_type": "ASN hoặc PO hoặc STYLE",
    "field": "Tên cột cần cập nhật",
    "new_val": "Giá trị mới",
    "confidence": 0.95,
    "raw_text": "Trích đoạn câu chat"
  }}
]

Đoạn chat:
\"\"\"
{chat_text}
\"\"\"
"""
        raw_json = _call_gemini_api(ai_prompt, api_key.strip(), model=model)
        if raw_json:
            try:
                parsed_list = json.loads(raw_json)
                if isinstance(parsed_list, list):
                    for item in parsed_list:
                        anc = str(item.get("anchor", "")).strip().upper()
                        # Link vào row_idx
                        r_idx = anchors_dict.get("asn_to_row", {}).get(anc)
                        if r_idx is None:
                            pos = anchors_dict.get("po_to_rows", {}).get(anc, [])
                            if pos:
                                r_idx = pos[0]

                        item["approved"] = True
                        item["row_idx"] = r_idx
                        results.append(item)
                    if results:
                        return results
            except Exception:
                pass

    # 2. HEURISTIC OFFLINE PARSER + SLANG DICTIONARY (CỰC KỲ MẠNH MẼ, CHẠY TỨC THÌ)
    lines = [line.strip() for line in chat_text.splitlines() if line.strip()]
    last_anchor = ""
    last_anchor_type = ""

    for line in lines:
        # Tìm anchor trong dòng: MPS, ASN, PO, Style hoặc SO
        mps_match = re.search(r"\bMPS\s*[#:\s]*(\d{6,8})\b", line, re.IGNORECASE)
        po_match = re.search(r"\b(?:PO|po|Po)[#:\s]*(\d{6,8})\b", line)
        asn_match = re.search(r"\b(\d{6,8}[A-Za-z]?)\b", line)
        style_match = re.search(r"\b([A-Z]{2}\d{4}(?:-[A-Za-z0-9]{2,3})?)\b", line)

        current_anchor = ""
        current_type = ""

        if mps_match:
            current_anchor = mps_match.group(1).strip().upper()
            current_type = "MPS#"
        elif po_match:
            current_anchor = po_match.group(1).strip()
            current_type = "PO#"
        elif asn_match:
            cand = clean_asn_value(asn_match.group(1))
            if cand in anchors_dict.get("all_asns", set()) or len(cand) >= 7:
                current_anchor = cand
                current_type = "ASN"
        elif style_match:
            current_anchor = style_match.group(1).strip().upper()
            current_type = "STYLE#"

        if current_anchor:
            last_anchor = current_anchor
            last_anchor_type = current_type
        else:
            current_anchor = last_anchor
            current_type = last_anchor_type

        # Áp dụng bộ lọc Slang & Rules
        for pattern, field, val_template, conf in FACTORY_SLANG_RULES:
            m = pattern.search(line)
            if m:
                if "{match}" in val_template:
                    new_val = m.group(1).strip()
                else:
                    new_val = val_template

                # Tìm row_idx tương ứng (hỗ trợ cả ASN nhiều dòng)
                r_idx = None
                if current_type == "ASN":
                    rows = anchors_dict.get("asn_to_rows", {}).get(current_anchor, [])
                    r_idx = rows[0] if rows else anchors_dict.get("asn_to_row", {}).get(current_anchor)
                elif current_type == "PO#":
                    pos = anchors_dict.get("po_to_rows", {}).get(current_anchor, [])
                    r_idx = pos[0] if pos else None
                elif current_type == "MPS#":
                    rows = anchors_dict.get("mps_to_rows", {}).get(current_anchor, [])
                    r_idx = rows[0] if rows else None

                old_val = ""
                if r_idx is not None and r_idx in anchors_dict.get("row_data", {}):
                    old_val = str(anchors_dict["row_data"][r_idx].get(field, "")).strip()

                results.append({
                    "approved": True,
                    "anchor": current_anchor or "Chung",
                    "anchor_type": current_type or "Context",
                    "row_idx": r_idx,
                    "field": field,
                    "old_val": old_val if old_val != "nan" else "",
                    "new_val": new_val,
                    "confidence": conf,
                    "raw_text": line,
                })

    return results


# ============================================================================
# 5. GHI ĐÈ CẬP NHẬT VÀO FILE EXCEL GỐC BẢO TOÀN ĐỊNH DẠNG (SURGICAL WRITE)
# ============================================================================

def _find_header_row(ws, max_scan: int = 15) -> int:
    """Tìm dòng header của sheet GCL detail (thường là dòng 2, nhưng có thể lệch)."""
    keywords = ("asn", "buyer po", "po#", "mps", "style", "line")
    best_row, best_score = 2, -1
    for r in range(1, min(max_scan, ws.max_row) + 1):
        values = [
            normalize_col_name(str(ws.cell(row=r, column=c).value))
            for c in range(1, ws.max_column + 1)
            if ws.cell(row=r, column=c).value is not None
        ]
        score = sum(1 for kw in keywords if any(kw in v for v in values))
        if score > best_score:
            best_row, best_score = r, score
    return best_row


def _coerce_update_value(field_name: str, value: Any) -> Any:
    """Chuẩn hóa giá trị trước khi ghi vào Excel (đặc biệt là cột ngày)."""
    if is_blank(value):
        return None
    date_keywords = ("date", "crd", "load", "etd", "eta", "coo", "booking")
    if any(k in field_name for k in date_keywords):
        parsed = parse_excel_date(value)
        if pd.notna(parsed):
            py_dt = pd.Timestamp(parsed).to_pydatetime()
            return py_dt.date() if (py_dt.hour, py_dt.minute, py_dt.second) == (0, 0, 0) else py_dt
    return value


def apply_updates_to_shipping_note(
    original_bytes: bytes,
    approved_updates: list[dict[str, Any]],
    target_sheet: str = " GCL detail",
    return_report: bool = False,
) -> Any:
    """
    Ghi đè trực tiếp các ô được duyệt vào file 'Shipping note - Lacoste-VA2.xlsx':
      - Tự động sửa lỗi XML textRotation bằng vi phẫu (surgical styles fix)
      - Bảo toàn 100% định dạng, màu sắc, phông chữ và công thức của các sheets còn lại
      - Cập nhật **tất cả các dòng** thuộc cùng một ASN (một ASN thường có
        nhiều dòng color/size)
      - Hỗ trợ anchor theo ASN, Buyer PO# hoặc MPS#
      - Trả về bytes sẵn sàng download

    Parameters
    ----------
    return_report : bool
        Nếu True, trả về ``(excel_bytes, report_dict)`` để UI hiển thị số ô đã ghi.
    """
    if not approved_updates:
        return (original_bytes, {"applied": 0, "skipped": 0, "details": []}) if return_report else original_bytes

    # Bước 1: Vi phẫu XML styles trước khi openpyxl load
    repaired_buf = _repair_xlsx_styles(original_bytes)
    load_source = repaired_buf if repaired_buf is not None else io.BytesIO(original_bytes)

    wb = openpyxl.load_workbook(load_source)

    # Bước 2: Tìm sheet GCL detail
    ws = None
    target_norm = norm_sheet_name(target_sheet)
    for sn in wb.sheetnames:
        if norm_sheet_name(sn) == target_norm or "gcl" in norm_sheet_name(sn):
            ws = wb[sn]
            break

    if ws is None:
        ws = wb.active

    # Bước 3: Tìm dòng Header và map tên cột → chỉ số cột
    header_row = _find_header_row(ws)
    col_name_to_col_idx: dict[str, int] = {}
    for col_idx in range(1, ws.max_column + 1):
        cell_val = ws.cell(row=header_row, column=col_idx).value
        if cell_val is not None:
            col_name_to_col_idx[normalize_col_name(str(cell_val))] = col_idx

    # Bước 4: Index ASN / PO / MPS → danh sách dòng Excel (1-based)
    asn_col_idx = col_name_to_col_idx.get("asn")
    po_col_idx = (
        col_name_to_col_idx.get("buyer po#")
        or col_name_to_col_idx.get("buyer po")
        or col_name_to_col_idx.get("po#")
        or col_name_to_col_idx.get("po")
    )
    mps_col_idx = col_name_to_col_idx.get("mps#") or col_name_to_col_idx.get("mps")
    style_col_idx = col_name_to_col_idx.get("style") or col_name_to_col_idx.get("style#")

    asn_to_rows: dict[str, list[int]] = {}
    po_to_rows: dict[str, list[int]] = {}
    mps_to_rows: dict[str, list[int]] = {}
    style_to_rows: dict[str, list[int]] = {}

    for r in range(header_row + 1, ws.max_row + 1):
        if asn_col_idx:
            clean = clean_asn_value(ws.cell(row=r, column=asn_col_idx).value)
            if clean:
                asn_to_rows.setdefault(clean, []).append(r)
        if po_col_idx:
            po = str(ws.cell(row=r, column=po_col_idx).value or "").strip()
            if po.endswith(".0"):
                po = po[:-2]
            if po and po.lower() != "nan":
                po_to_rows.setdefault(po, []).append(r)
        if mps_col_idx:
            mps = str(ws.cell(row=r, column=mps_col_idx).value or "").strip().upper()
            if mps and mps.lower() != "nan":
                mps_to_rows.setdefault(mps, []).append(r)
        if style_col_idx:
            style = str(ws.cell(row=r, column=style_col_idx).value or "").strip().upper()
            if style and style.lower() != "nan":
                style_to_rows.setdefault(style, []).append(r)

    # Alias cột: chat có thể dùng tên gần đúng
    def _resolve_column(field_name: str) -> Optional[int]:
        norm = normalize_col_name(field_name)
        if norm in col_name_to_col_idx:
            return col_name_to_col_idx[norm]
        fuzzy = {
            "inspection": "inspection result",
            "inspect": "inspection result",
            "sonumber": "sonumber",
            "so number": "sonumber",
            "so": "sonumber",
            "note - hbl": "note - hbl",
            "hbl": "note - hbl",
            "he thong book": "hệ thống book",
            "hệ thống book": "hệ thống book",
            "cargo loading date": "cargo loading date",
            "crd": "cargo loading date",
            "load": "cargo loading date",
            "reason": "reason",
            "note": "note",
            "green light": "green light",
            "greenlight": "green light",
            "booking date": "booking date",
            "coo application date": "coo application date",
            "coo": "coo application date",
        }
        for key, target in fuzzy.items():
            if key in norm:
                if target in col_name_to_col_idx:
                    return col_name_to_col_idx[target]
        return None

    # Bước 5: Áp dụng các cập nhật
    report: dict[str, Any] = {"applied": 0, "skipped": 0, "details": []}
    written_cells: set[tuple[int, int]] = set()

    for item in approved_updates:
        if not item.get("approved", True):
            continue

        field_raw = str(item.get("field", ""))
        field_name = normalize_col_name(field_raw)
        new_val = item.get("new_val")
        target_col = _resolve_column(field_raw)

        if target_col is None or is_blank(new_val):
            report["skipped"] += 1
            report["details"].append({"field": field_raw, "reason": "Không tìm thấy cột hoặc giá trị rỗng"})
            continue

        anchor = str(item.get("anchor", "")).strip().upper()
        anchor_type = str(item.get("anchor_type", "")).strip().upper()

        target_rows: list[int] = []
        if anchor_type == "ASN" or not anchor_type:
            target_rows = asn_to_rows.get(clean_asn_value(anchor), [])
        if not target_rows and anchor_type in ("PO#", "PO", ""):
            target_rows = po_to_rows.get(anchor, [])
        if not target_rows and anchor_type in ("MPS#", "MPS", ""):
            target_rows = mps_to_rows.get(anchor, [])
        if not target_rows and anchor_type in ("STYLE#", "STYLE", ""):
            target_rows = style_to_rows.get(anchor, [])

        # Fallback: dùng row_idx (0-based theo DataFrame sau header)
        if not target_rows and item.get("row_idx") is not None:
            r_calc = header_row + 1 + int(item["row_idx"])
            if header_row < r_calc <= ws.max_row:
                target_rows = [r_calc]

        if not target_rows:
            report["skipped"] += 1
            report["details"].append({"field": field_raw, "anchor": anchor, "reason": "Không tìm thấy dòng dữ liệu"})
            continue

        coerced = _coerce_update_value(field_name, new_val)
        if coerced is None:
            report["skipped"] += 1
            continue

        for target_row in target_rows:
            if (target_row, target_col) in written_cells:
                continue
            ws.cell(row=target_row, column=target_col, value=coerced)
            written_cells.add((target_row, target_col))
            report["applied"] += 1

        report["details"].append({
            "field": field_raw,
            "anchor": anchor,
            "rows": len(target_rows),
            "new_val": coerced,
        })

    # Bước 6: Lưu ra bytes
    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    result_bytes = out_buf.getvalue()

    if return_report:
        return result_bytes, report
    return result_bytes
