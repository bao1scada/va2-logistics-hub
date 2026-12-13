"""
validators.py – Cross-Reconciliation, Compliance & Vehicle Advisor
===================================================================
VA2 Logistics Hub – Lacoste VA2 garment factory

Three main components:
1. reconcile_documents()  — Multi-doc cross-reconciliation
2. check_compliance()     — Compliance & SLA checker
3. suggest_vehicle()      — Container load advisor
"""

import datetime
import re
from dataclasses import dataclass, field
from typing import Any, Optional, Union

import pandas as pd

from utils import coerce_date, coerce_numeric, extract_dash_code


# ============================================================================
# DATA CLASSES
# ============================================================================

@dataclass
class ReconciliationResult:
    """Result of multi-document cross-reconciliation."""
    matched: list[str] = field(default_factory=list)
    mismatches: pd.DataFrame = field(default_factory=lambda: pd.DataFrame(
        columns=["asn", "po", "booking_no", "field", "source_a", "value_a",
                 "source_b", "value_b", "delta"]
    ))
    missing_docs: pd.DataFrame = field(default_factory=lambda: pd.DataFrame(
        columns=["asn", "po", "has_cho_xuat", "has_book_gop",
                 "has_si", "has_trucksheet", "has_vgm", "in_scope"]
    ))
    diff_warnings: pd.DataFrame = field(default_factory=pd.DataFrame)
    re_exports: pd.DataFrame = field(default_factory=pd.DataFrame)
    summary: dict = field(default_factory=lambda: {
        "total_asn": 0, "ok": 0, "mismatch": 0, "missing": 0,
    })
    errors: list[str] = field(default_factory=list)


@dataclass
class ComplianceAlert:
    """A single compliance/SLA alert."""
    level: str        # 'CRITICAL', 'WARNING', 'INFO'
    category: str     # 'green_light', 'booking_sla', 'co_reu', 'gaduk', 'pending'
    asn: str
    mps: str
    style: str
    message: str
    details: dict = field(default_factory=dict)


@dataclass
class VehicleSuggestion:
    """Container / vehicle recommendation."""
    vehicle_type: str       # e.g. "40'HC"
    max_cbm: float
    max_gw_kg: float
    cbm_usage_pct: float
    gw_usage_pct: float
    is_overloaded: bool
    warnings: list[str] = field(default_factory=list)


# ============================================================================
# INTERNAL HELPERS
# ============================================================================

def _safe_str(val: Any) -> str:
    """Convert a value to stripped string, handling NaN / NaT / None."""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    s = str(val).strip()
    if s.lower() in ("nan", "nat", "none", "<na>"):
        return ""
    return s


def _safe_float(val: Any) -> Optional[float]:
    """Coerce a single value to float, returning None on failure."""
    if val is None:
        return None
    try:
        if pd.isna(val):
            return None
    except Exception:
        pass
    try:
        if isinstance(val, str):
            val = val.replace(",", "").strip()
        f = float(val)
        return None if pd.isna(f) else f
    except (ValueError, TypeError):
        return None


def _norm_asn(val: Any) -> str:
    """Normalize ASN: strip whitespace, convert to uppercase."""
    s = _safe_str(val).upper()
    m = re.search(r"\b(\d{6,8}[A-Za-z]?)\b", s)
    return m.group(1) if m else s


def _norm_po(val: Any) -> str:
    """Normalize PO: strip whitespace, remove trailing .0 if float-like."""
    s = _safe_str(val)
    if not s:
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    return s.strip()


def _norm_booking(val: Any) -> str:
    """Normalize Booking No: strip whitespace, remove trailing .0 if float-like."""
    s = _safe_str(val)
    if not s:
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    return s.strip()


def _norm_plate(val: Any) -> str:
    """Normalize vehicle license plate: strip spaces, dashes, dots, uppercase."""
    s = _safe_str(val)
    return re.sub(r"[\s\-\.]", "", s).upper() if s else ""


def _get_col_by_candidates(df: pd.DataFrame, candidates: list[str]) -> Optional[str]:
    """Find the first column whose normalized name matches candidates."""
    if df is None or df.empty:
        return None
    col_map = {re.sub(r"[\s_]+", "", c.lower()): c for c in df.columns}
    for cand in candidates:
        norm_cand = re.sub(r"[\s_]+", "", cand.lower())
        if norm_cand in col_map:
            return col_map[norm_cand]
    return None


def _build_key_col(df: pd.DataFrame, candidates: list[str]) -> pd.Series:
    """Extract a key column as stripped string Series."""
    if df is None or df.empty:
        return pd.Series(dtype=str)
    real_col = _get_col_by_candidates(df, candidates)
    if real_col is not None:
        return df[real_col].astype(str).str.strip().replace("nan", "")
    return pd.Series([""] * len(df), index=df.index, dtype=str)


def _sum_col(df: pd.DataFrame, candidates: list[str]) -> Optional[float]:
    """Sum the first matching numeric column across rows."""
    if df is None or df.empty:
        return None
    real_col = _get_col_by_candidates(df, candidates)
    if real_col is not None:
        series = coerce_numeric(df[real_col])
        s = series.sum()
        return float(s) if pd.notna(s) else None
    return None


def _first_str_col(df: pd.DataFrame, candidates: list[str]) -> str:
    """Get the first non-empty string value from matching column."""
    if df is None or df.empty:
        return ""
    real_col = _get_col_by_candidates(df, candidates)
    if real_col is not None:
        for val in df[real_col]:
            s = _safe_str(val)
            if s and s.lower() != "nan":
                return s
    return ""


def _add_mismatch(
    records: list[dict],
    asn: str,
    po: str,
    booking_no: str,
    field_name: str,
    source_a: str,
    value_a: Any,
    source_b: str,
    value_b: Any,
) -> None:
    """Append a mismatch record with computed delta."""
    fa = _safe_float(value_a)
    fb = _safe_float(value_b)
    delta = round(fa - fb, 4) if fa is not None and fb is not None else None
    records.append({
        "asn": asn,
        "po": po,
        "booking_no": booking_no,
        "field": field_name,
        "source_a": source_a,
        "value_a": value_a,
        "source_b": source_b,
        "value_b": value_b,
        "delta": delta,
    })


def _numeric_mismatch(a: Any, b: Any, tol: float = 0.0) -> bool:
    """Return True when two numeric values differ beyond tolerance."""
    fa, fb = _safe_float(a), _safe_float(b)
    if fa is None or fb is None:
        return False
    # Cho phép sai số epsilon cực nhỏ cho số nguyên/float
    effective_tol = max(tol, 1e-6) if tol == 0.0 else tol
    return abs(fa - fb) > effective_tol


def _unpack_si(si_packing: Optional[list[dict]]) -> pd.DataFrame:
    """
    Safely unpack SI & Packing List results into a unified DataFrame.
    Maintains row-level line items without duplicating metadata totals across rows.
    """
    if not si_packing:
        return pd.DataFrame()
    rows: list[dict] = []
    for item in si_packing:
        if not isinstance(item, dict):
            continue
        # Case A: parser output structure
        if "packing_detail" in item and isinstance(item["packing_detail"], pd.DataFrame):
            detail_df = item["packing_detail"]
            meta = item.get("packing_metadata", {})
            if not detail_df.empty:
                for _, d_row in detail_df.iterrows():
                    rows.append(d_row.to_dict())
            elif meta:
                # Detail table empty, but metadata totals exist
                rows.append({
                    "TOTAL_CARTONS": meta.get("NO. OF CARTONS"),
                    "TOTAL_QUANTITY": meta.get("TOTAL QUANTITY"),
                    "TTL_CUBIC": meta.get("TTL CUBIC"),
                    "TTL_GROSS": meta.get("TTL GROSS WEIGHT"),
                    "TTL_GROSS_WEIGHT": meta.get("TTL GROSS WEIGHT"),
                })
        elif "sheet1_summary" in item and isinstance(item["sheet1_summary"], pd.DataFrame):
            s1_df = item["sheet1_summary"]
            if not s1_df.empty:
                rows.extend(s1_df.to_dict(orient="records"))
        else:
            # Case B: flat record
            rows.append(item)
    return pd.DataFrame(rows) if rows else pd.DataFrame()


def _unpack_trucksheet(trucksheet: Optional[list[dict]]) -> pd.DataFrame:
    """
    Safely unpack Trucksheet results into a unified DataFrame.
    Supports both raw parser output ({'header_info': ..., 'cargo_detail': ...})
    and flattened row dictionaries.
    """
    if not trucksheet:
        return pd.DataFrame()
    rows: list[dict] = []
    for item in trucksheet:
        if not isinstance(item, dict):
            continue
        if "cargo_detail" in item or "header_info" in item:
            hdr = item.get("header_info", {})
            cargo = item.get("cargo_detail")
            plate = hdr.get("Truck Plate Number") or hdr.get("Truck_Plate_Number") or hdr.get("Plate") or ""
            bk = hdr.get("Booking No") or hdr.get("Booking") or ""
            if isinstance(cargo, pd.DataFrame) and not cargo.empty:
                for _, c_row in cargo.iterrows():
                    r_dict = c_row.to_dict()
                    r_dict["Truck_Plate_Number"] = plate
                    if "Booking No" not in r_dict or not r_dict["Booking No"]:
                        r_dict["Booking No"] = bk
                    # Check if REMARK contains ASN
                    rem = _safe_str(r_dict.get("REMARK", ""))
                    if rem and re.match(r"^\d{6,8}[A-Za-z]?$", rem):
                        r_dict["ASN"] = rem
                    rows.append(r_dict)
            else:
                rows.append({
                    "Booking No": bk,
                    "Truck_Plate_Number": plate,
                    "Seal Numbers": hdr.get("Seal Numbers", ""),
                })
        else:
            rows.append(item)
    return pd.DataFrame(rows) if rows else pd.DataFrame()


def _unpack_vgm(vgm: Optional[list[dict]]) -> pd.DataFrame:
    """
    Safely unpack VGM results into a unified DataFrame.
    Supports both raw parser output ({'vgm_info': ...}) and flat dictionaries.
    """
    if not vgm:
        return pd.DataFrame()
    rows: list[dict] = []
    for item in vgm:
        if not isinstance(item, dict):
            continue
        if "vgm_info" in item and isinstance(item["vgm_info"], dict):
            rows.append(item["vgm_info"])
        else:
            rows.append(item)
    return pd.DataFrame(rows) if rows else pd.DataFrame()


# ============================================================================
# 1. RECONCILE DOCUMENTS
# ============================================================================

def reconcile_documents(
    hang_cho_xuat: pd.DataFrame,
    book_gop_gcl: Optional[pd.DataFrame] = None,
    si_packing: Optional[list[dict]] = None,
    trucksheet: Optional[list[dict]] = None,
    vgm: Optional[list[dict]] = None,
) -> ReconciliationResult:
    """
    Multi-document cross-reconciliation across 5 logistics data sources.

    Join key priority: ASN (primary) → PO# (secondary) → Booking No (tertiary).
    Uses outer merge logic so execution never crashes when a source is missing.

    Parameters
    ----------
    hang_cho_xuat : pd.DataFrame
        Master table from Group 1 (Hàng chờ xuất).
    book_gop_gcl : pd.DataFrame | None
        GCL detail table from Group 2a (Book gộp).
    si_packing : list[dict] | None
        Parsed SI / Packing List results from Group 3.
    trucksheet : list[dict] | None
        Parsed Trucksheet results from Group 4a.
    vgm : list[dict] | None
        Parsed VGM Form results from Group 4b.

    Returns
    -------
    ReconciliationResult
        Dataclass containing matched ASNs, mismatches, missing docs,
        diff warnings, re-export flags, and summary counts.
    """
    result = ReconciliationResult()

    try:
        # Guard: master table must exist
        if hang_cho_xuat is None or hang_cho_xuat.empty:
            return result

        hcx = hang_cho_xuat.copy()
        bgc = book_gop_gcl.copy() if book_gop_gcl is not None and not book_gop_gcl.empty else pd.DataFrame()
        si_df = _unpack_si(si_packing)
        ts_df = _unpack_trucksheet(trucksheet)
        vgm_df = _unpack_vgm(vgm)

        # Standardise join keys on each source DataFrame
        def _add_keys(df: pd.DataFrame) -> pd.DataFrame:
            if df.empty:
                df["_asn"] = pd.Series(dtype=str)
                df["_po"] = pd.Series(dtype=str)
                df["_bk"] = pd.Series(dtype=str)
                return df

            raw_asn = _build_key_col(df, ["ASN", "ASN#", "ASN #", "ASN No", "asn", "REMARK"])
            raw_po = _build_key_col(df, ["PO#", "PO", "Buyer PO#", "PO Number", "po", "po#", "Buyer PO"])
            raw_bk = _build_key_col(df, ["Booking No", "Booking", "booking_no", "BK", "BOOKING NO",
                                         "Bokoing No.", "Bkg No", "HỆ thống book"])

            df["_asn"] = raw_asn.apply(_norm_asn)
            df["_po"] = raw_po.apply(_norm_po)
            df["_bk"] = raw_bk.apply(_norm_booking)
            return df

        hcx = _add_keys(hcx)
        bgc = _add_keys(bgc)
        si_df = _add_keys(si_df)
        ts_df = _add_keys(ts_df)
        vgm_df = _add_keys(vgm_df)

        # Build bidirectional lookup maps across all sources
        po_to_asns: dict[str, set[str]] = {}
        booking_to_asns: dict[str, set[str]] = {}
        asn_to_pos: dict[str, set[str]] = {}
        asn_to_bookings: dict[str, set[str]] = {}

        def _register_links(df: pd.DataFrame) -> None:
            if df.empty:
                return
            for _, r in df.iterrows():
                a = _safe_str(r.get("_asn"))
                p = _safe_str(r.get("_po"))
                b = _safe_str(r.get("_bk"))
                if a and p:
                    po_to_asns.setdefault(p, set()).add(a)
                    asn_to_pos.setdefault(a, set()).add(p)
                if a and b:
                    booking_to_asns.setdefault(b, set()).add(a)
                    asn_to_bookings.setdefault(a, set()).add(b)
                if p and b:
                    # Bridge PO -> Booking
                    for known_a in po_to_asns.get(p, set()):
                        booking_to_asns.setdefault(b, set()).add(known_a)
                        asn_to_bookings.setdefault(known_a, set()).add(b)

        for src_df in (hcx, bgc, si_df, ts_df, vgm_df):
            _register_links(src_df)

        # Collect complete set of ASNs across all sources (Outer Merge logic)
        all_asns: set[str] = set()
        for src_df in (hcx, bgc, si_df, ts_df, vgm_df):
            if not src_df.empty:
                valid = src_df["_asn"].replace("", pd.NA).dropna().unique()
                all_asns.update(str(x) for x in valid if str(x).strip())

        # If secondary sources have PO or Booking that map to ASNs, link them
        for b, asns in booking_to_asns.items():
            all_asns.update(asns)

        mismatch_records: list[dict] = []
        missing_records: list[dict] = []
        matched_asns: list[str] = []
        in_scope_asns: set[str] = set()

        # Helper: filter rows for a specific ASN following key priority
        def _get_matching_rows(df: pd.DataFrame, target_asn: str) -> pd.DataFrame:
            if df.empty:
                return pd.DataFrame()
            # 1. ASN (primary)
            m = df[df["_asn"] == target_asn]
            if not m.empty:
                return m
            # 2. PO# (secondary)
            known_pos = asn_to_pos.get(target_asn, set())
            if known_pos:
                m = df[df["_po"].isin(known_pos)]
                if not m.empty:
                    return m
            # 3. Booking No (tertiary)
            known_bks = asn_to_bookings.get(target_asn, set())
            if known_bks:
                m = df[df["_bk"].isin(known_bks)]
                if not m.empty:
                    return m
            return pd.DataFrame()

        # -------------------------------------------------------------
        # PRE-AGGREGATION: Groupby _asn và tính SUM(CTN, PCS, CBM, GW_KG, NW_KG)
        # cho từng nguồn chứng từ trước khi đối chiếu chéo.
        # -------------------------------------------------------------
        def _aggregate_source(df: pd.DataFrame, src_name: str) -> pd.DataFrame:
            if df.empty or "_asn" not in df.columns:
                return pd.DataFrame()
            valid = df[df["_asn"].astype(str).str.strip() != ""].copy()
            if valid.empty:
                return pd.DataFrame()

            grouped_rows = []
            for asn_key, grp in valid.groupby("_asn"):
                rec: dict[str, Any] = {"_asn": asn_key}
                rec["_po"] = _first_str_col(grp, ["_po", "PO#", "PO", "Buyer PO#"])
                rec["_bk"] = _first_str_col(grp, ["_bk", "Booking No", "Booking", "booking_no"])
                rec["Plate"] = _first_str_col(grp, ["Bien_So_Xe", "Truck_Plate_Number", "Plate", "Bks"])
                rec["Tai_Xe"] = _first_str_col(grp, ["Tai_Xe", "tai_xe"])
                rec["Sheet"] = _first_str_col(grp, ["Sheet", "sheet"])

                if src_name == "hcx":
                    rec["CTN"] = _sum_col(grp, ["CTN", "ctn", "TOTAL CARTON (CTN)", "Carton"])
                    rec["PCS"] = _sum_col(grp, ["PCS", "pcs", "TOTAL QUANTITY (PCS)", "Quantity"])
                    rec["GW_KG"] = _sum_col(grp, ["GW_KG", "gw_kg", "GROSS WEIGHT", "Gross Weight"])
                    rec["NW_KG"] = _sum_col(grp, ["NW_KG", "nw_kg", "NET WEIGHT", "Net Weight"])
                    rec["CBM"] = _sum_col(grp, ["CBM", "cbm"])
                elif src_name == "bgc":
                    rec["CTN"] = _sum_col(grp, ["ctns", "CTN", "CTNS", "ctn", "Carton"])
                    rec["PCS"] = _sum_col(grp, ["ASN qty", "ASN_qty", "Order qty", "PCS"])
                    rec["GW_KG"] = _sum_col(grp, ["kgs", "KGS", "GW", "GW_KG"])
                    rec["CBM"] = _sum_col(grp, ["cbm", "CBM"])
                    rec["Diff"] = _sum_col(grp, ["Diff", "diff"])
                elif src_name == "si":
                    rec["CTN"] = _sum_col(grp, ["TOTAL CARTONS", "TOTAL_CARTONS", "CTNS NO", "Carton"])
                    rec["PCS"] = _sum_col(grp, ["TOTAL QUANTITY", "TOTAL_QUANTITY", "QTY"])
                    rec["GW_KG"] = _sum_col(grp, ["G.W (KGS)", "TTL_GROSS", "TTL GROSS WEIGHT", "GW_KG"])
                    rec["NW_KG"] = _sum_col(grp, ["N.W. (KGS)", "TTL_NET", "TTL NET WEIGHT", "NW_KG"])
                    rec["CBM"] = _sum_col(grp, ["CBM", "cbm", "TTL_CUBIC"])
                elif src_name == "ts":
                    rec["CTN"] = _sum_col(grp, ["NO. OF CARTON", "NO_OF_CARTON", "Carton"])
                    rec["CBM"] = _sum_col(grp, ["CBM", "cbm"])

                grouped_rows.append(rec)

            return pd.DataFrame(grouped_rows).set_index("_asn") if grouped_rows else pd.DataFrame()

        hcx_agg = _aggregate_source(hcx, "hcx")
        bgc_agg = _aggregate_source(bgc, "bgc")
        si_agg = _aggregate_source(si_df, "si")
        ts_agg = _aggregate_source(ts_df, "ts")

        # Helper lấy record đã tổng hợp hoặc None
        def _get_agg(df_agg: pd.DataFrame, target_asn: str) -> Optional[pd.Series]:
            if df_agg.empty or target_asn not in df_agg.index:
                return None
            val = df_agg.loc[target_asn]
            if isinstance(val, pd.DataFrame):
                return val.iloc[0]
            return val

        # Iterate through every ASN (Đối chiếu cấp độ ASN)
        for asn in sorted(all_asns):
            if not asn:
                continue

            r_hcx = _get_agg(hcx_agg, asn)
            r_bgc = _get_agg(bgc_agg, asn)
            r_si = _get_agg(si_agg, asn)
            r_ts = _get_agg(ts_agg, asn)

            has_hcx = r_hcx is not None
            has_bgc = r_bgc is not None
            has_si = r_si is not None
            has_ts = r_ts is not None

            # Derive primary PO and Booking No
            po = ""
            for r_item in (r_hcx, r_bgc, r_si, r_ts):
                if r_item is not None and r_item.get("_po"):
                    po = str(r_item["_po"]).strip()
                    break

            booking_no = ""
            for r_item in (r_ts, r_bgc, r_hcx, r_si):
                if r_item is not None and r_item.get("_bk"):
                    booking_no = str(r_item["_bk"]).strip()
                    break

            # Check if this ASN has VGM via booking
            has_vgm = False
            if booking_no and not vgm_df.empty:
                has_vgm = any(vgm_df["_bk"] == booking_no)

            # -------------------------------------------------------------
            # Missing Document Tracking
            # -------------------------------------------------------------
            # Chỉ các ASN thực sự đi vào vận hành (có ít nhất 1 nguồn chứng từ
            # vận chuyển) mới được coi là "in_scope" khi thống kê thiếu chứng từ.
            # Điều này tránh việc ASN lịch sử chỉ có trong Book gộp bị báo thiếu
            # hàng loạt và làm nhiễu dashboard.
            in_scope = bool(has_hcx or has_si or has_ts or has_vgm)
            if in_scope:
                in_scope_asns.add(asn)
            mismatch_marker = len(mismatch_records)

            missing_records.append({
                "asn": asn,
                "po": po,
                "has_cho_xuat": has_hcx,
                "has_book_gop": has_bgc,
                "has_si": has_si,
                "has_trucksheet": has_ts,
                "has_vgm": has_vgm,
                "in_scope": in_scope,
            })

            # -------------------------------------------------------------
            # 1. CTN check (Tổng số kiện / thùng - dung sai 0)
            # -------------------------------------------------------------
            hcx_ctn = r_hcx.get("CTN") if r_hcx is not None else None
            bgc_ctn = r_bgc.get("CTN") if r_bgc is not None else None
            si_ctn = r_si.get("CTN") if r_si is not None else None
            ts_ctn = r_ts.get("CTN") if r_ts is not None else None

            if hcx_ctn is not None:
                for s_name, s_val in [("BookGop", bgc_ctn), ("PList", si_ctn), ("Trucksheet", ts_ctn)]:
                    if s_val is not None and _numeric_mismatch(hcx_ctn, s_val, tol=0.0):
                        _add_mismatch(mismatch_records, asn, po, booking_no, "CTN",
                                      "HangChoXuat", hcx_ctn, s_name, s_val)
            else:
                if bgc_ctn is not None and si_ctn is not None and _numeric_mismatch(bgc_ctn, si_ctn, tol=0.0):
                    _add_mismatch(mismatch_records, asn, po, booking_no, "CTN",
                                      "BookGop", bgc_ctn, "PList", si_ctn)
                if bgc_ctn is not None and ts_ctn is not None and _numeric_mismatch(bgc_ctn, ts_ctn, tol=0.0):
                    _add_mismatch(mismatch_records, asn, po, booking_no, "CTN",
                                      "BookGop", bgc_ctn, "Trucksheet", ts_ctn)
                if si_ctn is not None and ts_ctn is not None and _numeric_mismatch(si_ctn, ts_ctn, tol=0.0):
                    _add_mismatch(mismatch_records, asn, po, booking_no, "CTN",
                                      "PList", si_ctn, "Trucksheet", ts_ctn)

            # -------------------------------------------------------------
            # 2. PCS check (Tổng số chiếc - dung sai 0)
            # -------------------------------------------------------------
            hcx_pcs = r_hcx.get("PCS") if r_hcx is not None else None
            bgc_pcs = r_bgc.get("PCS") if r_bgc is not None else None
            si_pcs = r_si.get("PCS") if r_si is not None else None

            if hcx_pcs is not None:
                for s_name, s_val in [("PList", si_pcs), ("BookGop", bgc_pcs)]:
                    if s_val is not None and _numeric_mismatch(hcx_pcs, s_val, tol=0.0):
                        _add_mismatch(mismatch_records, asn, po, booking_no, "PCS",
                                      "HangChoXuat", hcx_pcs, s_name, s_val)
            else:
                if bgc_pcs is not None and si_pcs is not None and _numeric_mismatch(bgc_pcs, si_pcs, tol=0.0):
                    _add_mismatch(mismatch_records, asn, po, booking_no, "PCS",
                                  "BookGop", bgc_pcs, "PList", si_pcs)

            # -------------------------------------------------------------
            # 3. CBM check (Số khối - dung sai 0.02)
            # -------------------------------------------------------------
            hcx_cbm = r_hcx.get("CBM") if r_hcx is not None else None
            bgc_cbm = r_bgc.get("CBM") if r_bgc is not None else None
            si_cbm = r_si.get("CBM") if r_si is not None else None
            ts_cbm = r_ts.get("CBM") if r_ts is not None else None

            if hcx_cbm is not None:
                for s_name, s_val in [("BookGop", bgc_cbm), ("PList", si_cbm), ("Trucksheet", ts_cbm)]:
                    if s_val is not None and _numeric_mismatch(hcx_cbm, s_val, tol=0.02):
                        _add_mismatch(mismatch_records, asn, po, booking_no, "CBM",
                                      "HangChoXuat", hcx_cbm, s_name, s_val)
            else:
                if bgc_cbm is not None and si_cbm is not None and _numeric_mismatch(bgc_cbm, si_cbm, tol=0.02):
                    _add_mismatch(mismatch_records, asn, po, booking_no, "CBM",
                                  "BookGop", bgc_cbm, "PList", si_cbm)
                if bgc_cbm is not None and ts_cbm is not None and _numeric_mismatch(bgc_cbm, ts_cbm, tol=0.02):
                    _add_mismatch(mismatch_records, asn, po, booking_no, "CBM",
                                  "BookGop", bgc_cbm, "Trucksheet", ts_cbm)
                if si_cbm is not None and ts_cbm is not None and _numeric_mismatch(si_cbm, ts_cbm, tol=0.02):
                    _add_mismatch(mismatch_records, asn, po, booking_no, "CBM",
                                  "PList", si_cbm, "Trucksheet", ts_cbm)

            # -------------------------------------------------------------
            # 4. GW check (Gross Weight - Trọng lượng cả bì - dung sai 0.5 kg)
            # -------------------------------------------------------------
            hcx_gw = r_hcx.get("GW_KG") if r_hcx is not None else None
            bgc_gw = r_bgc.get("GW_KG") if r_bgc is not None else None
            si_gw = r_si.get("GW_KG") if r_si is not None else None

            if hcx_gw is not None:
                for s_name, s_val in [("BookGop", bgc_gw), ("PList", si_gw)]:
                    if s_val is not None and _numeric_mismatch(hcx_gw, s_val, tol=0.5):
                        _add_mismatch(mismatch_records, asn, po, booking_no, "GW",
                                      "HangChoXuat", hcx_gw, s_name, s_val)
            elif bgc_gw is not None and si_gw is not None and _numeric_mismatch(bgc_gw, si_gw, tol=0.5):
                _add_mismatch(mismatch_records, asn, po, booking_no, "GW",
                              "BookGop", bgc_gw, "PList", si_gw)

            # -------------------------------------------------------------
            # 4b. NW check (Net Weight - Trọng lượng tịnh - dung sai 0.5 kg)
            # -------------------------------------------------------------
            hcx_nw = r_hcx.get("NW_KG") if r_hcx is not None else None
            si_nw = r_si.get("NW_KG") if r_si is not None else None
            if hcx_nw is not None and si_nw is not None and _numeric_mismatch(hcx_nw, si_nw, tol=0.5):
                _add_mismatch(mismatch_records, asn, po, booking_no, "NW",
                              "HangChoXuat", hcx_nw, "PList", si_nw)

            # -------------------------------------------------------------
            # 5. Plate check (Biển số xe giữa Hàng chờ xuất và Trucksheet)
            # -------------------------------------------------------------
            hcx_plate = r_hcx.get("Plate") if r_hcx is not None else ""
            ts_plate = r_ts.get("Plate") if r_ts is not None else ""
            if hcx_plate and ts_plate:
                if _norm_plate(hcx_plate) != _norm_plate(ts_plate):
                    _add_mismatch(mismatch_records, asn, po, booking_no, "Plate",
                                  "HangChoXuat", hcx_plate, "Trucksheet", ts_plate)

            # Check match status for this ASN (chỉ tính ASN thuộc phạm vi vận hành)
            if in_scope and len(mismatch_records) == mismatch_marker:
                matched_asns.append(asn)

        # -----------------------------------------------------------------
        # 6. ĐỐI CHIẾU VGM THEO CẤP ĐỘ BOOKING NO
        # Quy tắc: Cột 'Outer package' là loại bao bì (Flat pack), KHÔNG phải CBM.
        # Đối chiếu tổng GW_KG và PCS/CTN theo cấp độ Booking No, và kiểm tra VGM (KG) >= Total GW.
        # -----------------------------------------------------------------
        if not vgm_df.empty:
            for bk_no, vgm_group in vgm_df.groupby("_bk"):
                if not bk_no:
                    continue

                vgm_gw = _sum_col(vgm_group, ["Total_GW", "Total GW", "Total GW\n(KGS)", "GW", "gw"])
                vgm_kg = _sum_col(vgm_group, ["VGM_KG", "VGM (KG)", "VGM", "vgm_kg"])
                vgm_qty = _sum_col(vgm_group, ["Qty", "qty", "QTY", "Quantity"])

                # An toàn VGM: VGM (KG) bắt buộc phải >= Total GW
                if vgm_kg is not None and vgm_gw is not None:
                    if vgm_kg < vgm_gw:
                        _add_mismatch(mismatch_records, "", "", bk_no, "VGM_Safety",
                                      "VGM (KG)", vgm_kg, "Total GW", vgm_gw)

                # Tìm tất cả ASN thuộc Booking No này
                linked_asns = booking_to_asns.get(bk_no, set())
                if linked_asns:
                    # Tổng GW từ Hàng Chờ Xuất / Book Gộp / Packing List
                    tot_hcx_gw = sum(
                        (_safe_float(hcx_agg.loc[a, "GW_KG"]) or 0)
                        for a in linked_asns if a in hcx_agg.index and "GW_KG" in hcx_agg.columns
                    ) if not hcx_agg.empty else 0.0

                    tot_si_gw = sum(
                        (_safe_float(si_agg.loc[a, "GW_KG"]) or 0)
                        for a in linked_asns if a in si_agg.index and "GW_KG" in si_agg.columns
                    ) if not si_agg.empty else 0.0

                    ref_gw = tot_hcx_gw if tot_hcx_gw > 0 else tot_si_gw
                    if ref_gw > 0 and vgm_gw is not None and _numeric_mismatch(ref_gw, vgm_gw, tol=1.0):
                        src_lbl = "HangChoXuat" if tot_hcx_gw > 0 else "PList"
                        _add_mismatch(mismatch_records, f"Booking {bk_no}", "", bk_no, "VGM_GW",
                                      src_lbl, ref_gw, "VGM_Form", vgm_gw)

                    # Tổng số lượng PCS / CTN
                    tot_pcs = sum(
                        (_safe_float(hcx_agg.loc[a, "PCS"]) or 0)
                        for a in linked_asns if a in hcx_agg.index and "PCS" in hcx_agg.columns
                    ) if not hcx_agg.empty else 0.0

                    if tot_pcs > 0 and vgm_qty is not None and _numeric_mismatch(tot_pcs, vgm_qty, tol=1.0):
                        _add_mismatch(mismatch_records, f"Booking {bk_no}", "", bk_no, "VGM_Qty",
                                      "HangChoXuat_PCS", tot_pcs, "VGM_Qty", vgm_qty)

        # -----------------------------------------------------------------
        # 7. Diff != 0 check (BookGop)
        # -----------------------------------------------------------------
        diff_warn_records: list[dict] = []
        if not bgc.empty:
            diff_col = _get_col_by_candidates(bgc, ["Diff", "diff", "DIFF"])
            if diff_col is not None:
                for _, r in bgc.iterrows():
                    d_val = _safe_float(r.get(diff_col))
                    if d_val is not None and abs(d_val) > 0.001:
                        diff_warn_records.append(r.to_dict())

        # -----------------------------------------------------------------
        # 8. Re-export check (BookGop: is_re == True or -re suffix)
        # -----------------------------------------------------------------
        re_export_records: list[dict] = []
        if not bgc.empty:
            for _, r in bgc.iterrows():
                is_re = False
                val_re = r.get("is_re")
                if val_re is True or _safe_str(val_re).lower() in ("true", "1", "yes"):
                    is_re = True
                mps_str = _safe_str(r.get("MPS#", r.get("MPS", ""))).lower()
                asn_str = _safe_str(r.get("ASN #", r.get("ASN", ""))).lower()
                if mps_str.endswith("-re") or asn_str.endswith("-re"):
                    is_re = True
                if is_re:
                    re_export_records.append(r.to_dict())

        # Build final ReconciliationResult
        result.matched = matched_asns
        result.mismatches = pd.DataFrame(
            mismatch_records,
            columns=["asn", "po", "booking_no", "field", "source_a",
                     "value_a", "source_b", "value_b", "delta"],
        ) if mismatch_records else result.mismatches

        result.missing_docs = pd.DataFrame(
            missing_records,
            columns=["asn", "po", "has_cho_xuat", "has_book_gop",
                     "has_si", "has_trucksheet", "has_vgm", "in_scope"],
        ) if missing_records else result.missing_docs

        result.diff_warnings = pd.DataFrame(diff_warn_records) if diff_warn_records else pd.DataFrame()
        result.re_exports = pd.DataFrame(re_export_records) if re_export_records else pd.DataFrame()

        # Thống kê thiếu chứng từ chỉ tính trên các ASN in_scope, tránh báo
        # thiếu cho toàn bộ ASN lịch sử chỉ tồn tại trong Book gộp.
        scope_df = result.missing_docs[result.missing_docs["in_scope"]] \
            if "in_scope" in result.missing_docs.columns else result.missing_docs

        missing_count = 0
        missing_all_count = 0
        book_gop_only_count = 0
        for _, row in scope_df.iterrows():
            flags = [row["has_cho_xuat"], row["has_book_gop"], row["has_si"],
                     row["has_trucksheet"], row["has_vgm"]]
            if not all(flags):
                missing_count += 1
            if not any(flags):
                missing_all_count += 1
            if row["has_book_gop"] and not any(
                [row["has_cho_xuat"], row["has_si"], row["has_trucksheet"], row["has_vgm"]]
            ):
                book_gop_only_count += 1

        result.summary = {
            "total_asn": len(all_asns),
            "in_scope_asn": len(in_scope_asns),
            "ok": len(matched_asns),
            "mismatch": len({
                str(r["asn"]) for r in mismatch_records
                if str(r["asn"]) in all_asns
            }),
            "mismatch_records": len(mismatch_records),
            "missing": missing_count,
            "missing_all": missing_all_count,
            "book_gop_only": book_gop_only_count,
            "errors": len(result.errors),
        }

    except Exception as exc:  # pragma: no cover - defensive fallback
        # Không nuốt lỗi im lặng: ghi lại để UI/người dùng biết đối chiếu
        # không hoàn tất thay vì hiển thị bảng rỗng gây hiểu nhầm.
        result.errors.append(f"{type(exc).__name__}: {exc}")

    return result


# ============================================================================
# 2. CHECK COMPLIANCE
# ============================================================================

def check_compliance(
    book_gop_gcl: Optional[pd.DataFrame] = None,
    wip_data: Optional[dict[str, pd.DataFrame]] = None,
    market_dict: Optional[dict[str, pd.DataFrame]] = None,
    today: Optional[datetime.date] = None,
    lookahead_days: int = 14,
    lookback_days: int = 3,
    co_lookahead_days: int = 60,
    max_alerts: int = 500,
) -> list[ComplianceAlert]:
    """
    Compliance & SLA checker for Lacoste VA2 logistics operations.

    Checks:
    1. Green Light: đơn sắp xuất (Cargo loading date/ETD trong cửa sổ
       ``[-lookback_days, +lookahead_days]``) nhưng chưa có Green light → CRITICAL
    2. Booking SLA: Booking date muộn hơn ETD-14 ngày → WARNING
    3. CO/REX/EUR1: dash code cần CO nhưng COO application date trống → WARNING
    4. GADUK: đơn GADUK không được ghép chung đơn thường → INFO
    5. Pending: đơn active chưa có Booking date / chưa có ngày đóng hàng → INFO

    Các cải tiến so với phiên bản cũ:
      - Bỏ qua đơn đã xuất (``Exported = Y``) hoặc đã shipped.
      - Chỉ cảnh báo Green light cho đơn thật sự sắp xuất, không quét toàn bộ
        lịch sử (trước đây có thể tạo hàng nghìn CRITICAL giả).
      - Khử trùng lặp theo ASN + nhóm cảnh báo (một ASN có nhiều dòng color).
      - Giới hạn ``max_alerts`` để UI không bị treo.

    Parameters
    ----------
    today : datetime.date | None
        Ngày tham chiếu (mặc định hôm nay).
    lookahead_days : int
        Số ngày tới được xét cho Green light.
    lookback_days : int
        Số ngày quá khứ còn được xét (bù trừ múi giờ/chậm cập nhật).
    co_lookahead_days : int
        Cửa sổ xét CO/REX/EUR1 (mặc định 60 ngày).
    max_alerts : int
        Số cảnh báo tối đa trả về.

    Returns
    -------
    list[ComplianceAlert]
        Alerts sorted by priority (CRITICAL → WARNING → INFO).
    """
    alerts: list[ComplianceAlert] = []
    seen_keys: set[tuple[str, str, str]] = set()
    suppressed = 0

    if today is None:
        today = datetime.date.today()

    if book_gop_gcl is None or book_gop_gcl.empty:
        return alerts

    try:
        df = book_gop_gcl.copy()

        # Locate key columns
        asn_col = _get_col_by_candidates(df, ["ASN #", "ASN", "ASN#", "asn"])
        mps_col = _get_col_by_candidates(df, ["MPS#", "MPS", "mps#", "mps"])
        style_col = _get_col_by_candidates(df, ["STYLE", "STYLE#", "style", "style#"])
        etd_col = _get_col_by_candidates(df, ["ETD", "etd"])
        cargo_col = _get_col_by_candidates(df, ["Cargo loading date", "cargo loading date", "Cargo_Loading_Date"])
        green_col = _get_col_by_candidates(df, ["Green light", "green light", "Green_Light", "GREEN LIGHT", "GreenLight"])
        booking_date_col = _get_col_by_candidates(df, ["Booking date", "booking date", "Booking_Date", "BOOKING DATE"])
        booking_comp_col = _get_col_by_candidates(df, ["Booking Compliance", "booking compliance"])
        coo_col = _get_col_by_candidates(df, ["COO application date", "coo application date", "COO_Application_Date", "COO app date"])
        final_des_col = _get_col_by_candidates(df, ["Final Des", "final des", "Destination", "Market"])
        exported_col = _get_col_by_candidates(df, ["Exported", "exported", "Shipped", "shipped", "Ship Status"])

        # Coerce date columns
        for dc in (etd_col, cargo_col, booking_date_col, coo_col):
            if dc:
                df[dc] = coerce_date(df[dc])

        today_ts = pd.Timestamp(today)

        def _emit(alert: ComplianceAlert) -> None:
            """Thêm cảnh báo nếu chưa trùng khóa và chưa vượt giới hạn."""
            nonlocal suppressed
            key = (
                alert.level,
                alert.category,
                alert.asn or alert.mps or alert.style or "ALL",
            )
            if key in seen_keys:
                return
            if len(alerts) >= max_alerts:
                suppressed += 1
                return
            seen_keys.add(key)
            alerts.append(alert)

        def _is_exported(row: pd.Series) -> bool:
            if not exported_col:
                return False
            value = _safe_str(row.get(exported_col)).upper()
            return value in ("Y", "YES", "TRUE", "1", "EXPORTED", "SHIPPED", "DONE", "CLOSED")

        def _get_reference_date(row: pd.Series) -> Optional[pd.Timestamp]:
            """Lấy ngày vận hành hợp lý: Cargo loading date trước, ETD sau."""
            for dc in (cargo_col, etd_col):
                if not dc:
                    continue
                value = row.get(dc)
                if pd.isna(value):
                    continue
                ts = pd.Timestamp(value)
                # Bỏ các ngày rác (serial Excel lỗi thường rơi vào 1900/2005).
                if 2005 <= ts.year <= 2100:
                    return ts
            return None

        def _within(ts: pd.Timestamp, days_back: int, days_forward: int) -> bool:
            delta_days = (ts - today_ts).days
            return -abs(days_back) <= delta_days <= abs(days_forward)

        # Pre-process Market Detail lookup table if available
        market_co_table: list[dict] = []
        if market_dict:
            for _s_name, m_df in market_dict.items():
                if m_df is None or m_df.empty:
                    continue
                clean_m = m_df.copy()
                has_dash_col = any("dash" in str(c).lower() for c in clean_m.columns)
                if not has_dash_col:
                    for r_idx in range(min(5, len(clean_m))):
                        row_vals = [str(x).strip().lower() for x in clean_m.iloc[r_idx] if pd.notna(x)]
                        if any("dash" in x for x in row_vals):
                            clean_m.columns = [str(x).strip() for x in clean_m.iloc[r_idx]]
                            clean_m = clean_m.iloc[r_idx + 1:].reset_index(drop=True)
                            break

                dash_col_name = _get_col_by_candidates(clean_m, ["Dash", "dash_code", "Dash Code", "Style"])
                co_col_name = _get_col_by_candidates(clean_m, [
                    "CO/REX/EUR1 required", "CO/REX/EUR1", "CO required", "CO", "REX", "EUR1"
                ])
                market_col_name = _get_col_by_candidates(clean_m, ["Market", "Destination", "Market name"])

                if dash_col_name and co_col_name:
                    for _, mr in clean_m.iterrows():
                        d_val = _safe_str(mr.get(dash_col_name))
                        co_val = _safe_str(mr.get(co_col_name)).lower()
                        mkt_val = _safe_str(mr.get(market_col_name)).lower() if market_col_name else ""
                        if d_val:
                            is_req = any(kw in co_val for kw in ("yes", "required", "y", "true", "1"))
                            market_co_table.append({
                                "dash": d_val,
                                "market": mkt_val,
                                "required": is_req,
                            })

        pending_booking_count = 0
        pending_date_count = 0
        active_count = 0

        # Process each row in GCL detail
        for _, row in df.iterrows():
            if _is_exported(row):
                continue

            asn = _safe_str(row.get(asn_col)) if asn_col else ""
            mps = _safe_str(row.get(mps_col)) if mps_col else ""
            style = _safe_str(row.get(style_col)) if style_col else ""
            final_des = _safe_str(row.get(final_des_col)).lower() if final_des_col else ""
            ref_date = _get_reference_date(row)

            if asn or mps or style:
                active_count += 1

            # -------------------------------------------------------------
            # 1. Green Light check (chỉ đơn sắp xuất trong cửa sổ)
            # -------------------------------------------------------------
            if ref_date is not None and _within(ref_date, lookback_days, lookahead_days):
                green_val = _safe_str(row.get(green_col)) if green_col else ""
                if not green_val:
                    days_until = (ref_date - today_ts).days
                    _emit(ComplianceAlert(
                        level="CRITICAL",
                        category="green_light",
                        asn=asn,
                        mps=mps,
                        style=style,
                        message=(
                            f"Green Light chưa có nhưng ngày xuất chỉ còn {days_until} ngày "
                            f"({ref_date.strftime('%Y-%m-%d')})"
                        ),
                        details={"days_until": days_until, "check_date": str(ref_date.date())},
                    ))

            # -------------------------------------------------------------
            # 2. Booking SLA check: Booking date > ETD - 14 days
            # -------------------------------------------------------------
            if booking_comp_col:
                comp_val = _safe_str(row.get(booking_comp_col)).upper()
                if comp_val in ("N", "NO", "FAIL", "FALSE", "0"):
                    _emit(ComplianceAlert(
                        level="WARNING",
                        category="booking_sla",
                        asn=asn,
                        mps=mps,
                        style=style,
                        message="Booking Compliance = N (đặt booking chưa đúng SLA)",
                        details={"booking_compliance": comp_val},
                    ))

            if booking_date_col and ref_date is not None and _within(ref_date, 7, 90):
                bk_val = row.get(booking_date_col)
                if pd.notna(bk_val):
                    bk_ts = pd.Timestamp(bk_val)
                    deadline = ref_date - pd.Timedelta(days=14)
                    if bk_ts > deadline:
                        _emit(ComplianceAlert(
                            level="WARNING",
                            category="booking_sla",
                            asn=asn,
                            mps=mps,
                            style=style,
                            message=(
                                f"Booking Compliance failed: Booking date ({bk_ts.strftime('%Y-%m-%d')}) "
                                f"muộn hơn deadline ETD-14 ({deadline.strftime('%Y-%m-%d')})"
                            ),
                            details={
                                "booking_date": str(bk_ts.date()),
                                "ref_date": str(ref_date.date()),
                                "deadline": str(deadline.date()),
                            },
                        ))

            if booking_date_col and pd.isna(row.get(booking_date_col)) and (asn or style):
                pending_booking_count += 1

            if ref_date is None and (asn or style):
                pending_date_count += 1

            # -------------------------------------------------------------
            # 3. CO/REX/EUR1 check (chỉ đơn trong cửa sổ CO)
            # -------------------------------------------------------------
            if market_co_table and ref_date is not None and _within(ref_date, 7, co_lookahead_days):
                dash_code = extract_dash_code(style)
                if not dash_code:
                    dash_code = _safe_str(row.get("dash_code", ""))

                if dash_code:
                    clean_dc = dash_code.lstrip("-").upper()
                    matched_entries = [
                        item for item in market_co_table
                        if clean_dc == item["dash"].lstrip("-").upper()
                        or clean_dc in [p.lstrip("-").upper() for p in item["dash"].split("/")]
                    ]

                    needs_co = False
                    if matched_entries:
                        dest_matched = [
                            m for m in matched_entries
                            if final_des and (final_des in m["market"] or m["market"] in final_des)
                        ]
                        if dest_matched:
                            needs_co = any(m["required"] for m in dest_matched)
                        else:
                            needs_co = any(m["required"] for m in matched_entries)

                    if needs_co:
                        coo_val = _safe_str(row.get(coo_col)) if coo_col else ""
                        if not coo_val:
                            _emit(ComplianceAlert(
                                level="WARNING",
                                category="co_reu",
                                asn=asn,
                                mps=mps,
                                style=style,
                                message=(
                                    f"CO/REX/EUR1 required (dash code {dash_code}) "
                                    f"nhưng COO application date trống"
                                ),
                                details={"dash_code": dash_code, "final_des": final_des},
                            ))

            # -------------------------------------------------------------
            # 4. GADUK detection
            # -------------------------------------------------------------
            row_text = " ".join(_safe_str(v) for v in row.values)
            if re.search(r"GADUK", row_text, re.IGNORECASE):
                _emit(ComplianceAlert(
                    level="INFO",
                    category="gaduk",
                    asn=asn,
                    mps=mps,
                    style=style,
                    message="Đơn hàng GADUK — không được ghép chung với đơn thường",
                    details={"order_info": f"ASN: {asn}, MPS: {mps}, Style: {style}"},
                ))

        # -----------------------------------------------------------------
        # 5. Pending summaries (một cảnh báo tổng, không spam từng dòng)
        # -----------------------------------------------------------------
        if pending_booking_count > 0:
            _emit(ComplianceAlert(
                level="INFO",
                category="pending",
                asn="ALL",
                mps="",
                style="",
                message=f"Có {pending_booking_count} dòng đơn active chưa có Booking date (pending)",
                details={"pending_count": pending_booking_count},
            ))

        if pending_date_count > 0:
            _emit(ComplianceAlert(
                level="INFO",
                category="pending_date",
                asn="ALL",
                mps="",
                style="",
                message=f"Có {pending_date_count} dòng đơn active chưa có Cargo loading date / ETD",
                details={"pending_count": pending_date_count},
            ))

        if suppressed > 0:
            alerts.append(ComplianceAlert(
                level="INFO",
                category="truncated",
                asn="ALL",
                mps="",
                style="",
                message=(
                    f"Đã ẩn {suppressed} cảnh báo trùng/ít ưu tiên để bảng hiển thị gọn hơn. "
                    f"Tăng tham số max_alerts nếu cần xem đầy đủ."
                ),
                details={"suppressed": suppressed, "active_rows": active_count},
            ))

    except Exception:
        # Graceful degradation: return collected alerts
        pass

    # Sort alerts by severity
    severity_rank = {"CRITICAL": 0, "WARNING": 1, "INFO": 2}
    alerts.sort(key=lambda a: severity_rank.get(a.level, 9))

    return alerts


# ============================================================================
# 3. SUGGEST VEHICLE (Container Load Advisor)
# ============================================================================

# Vehicle and container specifications: (name, max_cbm, max_gw_kg)
_VEHICLE_OPTIONS: list[tuple[str, float, float]] = [
    ("Xe 1.5T", 8.0, 1500.0),
    ("Xe 3.5T", 15.0, 3500.0),
    ("Xe 5T", 20.0, 5000.0),
    ("Xe 8T", 32.0, 8000.0),
    ("Xe 15T", 40.0, 15000.0),
    ("20'DC", 28.0, 21700.0),
    ("40'DC", 57.0, 26400.0),
    ("40'HC", 67.0, 26400.0),
]


def suggest_vehicle(total_cbm: float, total_gw_kg: float) -> VehicleSuggestion:
    """
    Container Load Advisor.

    Selects the smallest vehicle or container that accommodates the given
    volume (CBM) and gross weight (GW in KG), calculating capacity utilisation
    percentages and flagging overload warnings.

    Vehicle Rules:
    - Xe 1.5T:  GW ≤ 1500 AND CBM ≤ 8
    - Xe 3.5T:  GW ≤ 3500 AND CBM ≤ 15
    - Xe 5T:    GW ≤ 5000 AND CBM ≤ 20
    - Xe 8T:    GW ≤ 8000 AND CBM ≤ 32
    - Xe 15T:   GW ≤ 15000 AND CBM ≤ 40
    - 20'DC:    CBM ≤ 28, GW ≤ 21700
    - 40'DC:    CBM ≤ 57, GW ≤ 26400
    - 40'HC:    CBM ≤ 67, GW ≤ 26400

    Parameters
    ----------
    total_cbm : float
        Total cargo volume in cubic metres.
    total_gw_kg : float
        Total cargo gross weight in kilograms.

    Returns
    -------
    VehicleSuggestion
        Recommended vehicle with utilisation percentages, overload flag,
        and advisory warnings.
    """
    try:
        cbm = float(total_cbm) if total_cbm is not None else 0.0
        gw = float(total_gw_kg) if total_gw_kg is not None else 0.0
        if cbm < 0:
            cbm = 0.0
        if gw < 0:
            gw = 0.0
    except (ValueError, TypeError):
        cbm, gw = 0.0, 0.0

    try:
        # Search for the smallest vehicle that accommodates both CBM and GW
        for name, max_cbm, max_gw in _VEHICLE_OPTIONS:
            if cbm <= max_cbm and gw <= max_gw:
                cbm_pct = round((cbm / max_cbm) * 100, 1) if max_cbm > 0 else 0.0
                gw_pct = round((gw / max_gw) * 100, 1) if max_gw > 0 else 0.0
                warnings: list[str] = []
                if cbm_pct > 95.0:
                    warnings.append(f"CBM usage cao ({cbm_pct}%) — cân nhắc xe lớn hơn")
                if gw_pct > 95.0:
                    warnings.append(f"GW usage cao ({gw_pct}%) — cân nhắc xe lớn hơn")
                return VehicleSuggestion(
                    vehicle_type=name,
                    max_cbm=max_cbm,
                    max_gw_kg=max_gw,
                    cbm_usage_pct=cbm_pct,
                    gw_usage_pct=gw_pct,
                    is_overloaded=False,
                    warnings=warnings,
                )

        # Exceeds largest container (40'HC)
        largest_name, largest_cbm, largest_gw = _VEHICLE_OPTIONS[-1]
        cbm_pct = round((cbm / largest_cbm) * 100, 1) if largest_cbm > 0 else 0.0
        gw_pct = round((gw / largest_gw) * 100, 1) if largest_gw > 0 else 0.0
        warnings = [
            f"⚠️ QUÁ TẢI: CBM={cbm:.2f} (max {largest_cbm}), "
            f"GW={gw:.1f}kg (max {largest_gw:.0f}kg)"
        ]
        if cbm > largest_cbm:
            warnings.append(f"CBM vượt {cbm - largest_cbm:.2f} m³ so với {largest_name}")
        if gw > largest_gw:
            warnings.append(f"GW vượt {gw - largest_gw:.1f} kg so với {largest_name}")
        # Gợi ý chia nhiều xe/container thay vì chỉ báo quá tải.
        try:
            import math
            needed_cbm = math.ceil(cbm / largest_cbm) if largest_cbm > 0 else 1
            needed_gw = math.ceil(gw / largest_gw) if largest_gw > 0 else 1
            needed = max(1, needed_cbm, needed_gw)
            if needed > 1:
                warnings.append(
                    f"Đề xuất chia thành {needed} chuyến {largest_name} "
                    f"(cần {cbm:.2f} m³ / {gw:.1f} kg)."
                )
        except Exception:
            pass

        return VehicleSuggestion(
            vehicle_type=largest_name,
            max_cbm=largest_cbm,
            max_gw_kg=largest_gw,
            cbm_usage_pct=cbm_pct,
            gw_usage_pct=gw_pct,
            is_overloaded=True,
            warnings=warnings,
        )

    except Exception:
        # Fallback default
        return VehicleSuggestion(
            vehicle_type="40'HC",
            max_cbm=67.0,
            max_gw_kg=26400.0,
            cbm_usage_pct=0.0,
            gw_usage_pct=0.0,
            is_overloaded=False,
            warnings=["Lỗi tính toán tải trọng, trả về giá trị mặc định."],
        )
