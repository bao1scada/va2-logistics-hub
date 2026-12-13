"""
app.py – Ứng dụng Web Nội bộ Lacoste VA2 Logistics Hub
======================================================
Hệ thống tự động hóa toàn bộ quy trình kiểm tra, đối chiếu và xuất báo cáo Logistics
dành cho nhà máy may Lacoste VA2 (Artiverse Apparel Co., Ltd).

7 Tabs giao diện:
  - Tab 1: Bảng Điều Khiển Hàng Xuất Hôm Nay & Đo Tải (Daily CRD & Truck Board)
  - Tab 2: Đối Chiếu Chéo Chứng Từ Đa Chiều (Multi-Doc Reconciliation)
  - Tab 3: Radar Kiểm Soát Tiến Độ & Tuân Thủ (Compliance & SLA Radar)
  - Tab 4: Trợ Lý Tra Cứu Market & Tự Động Viết Email (Smart Lookup & Email Drafter)
  - Tab 5: Tự Động Điền Form Trucksheet & VGM (Auto-Form Filler & Template Injection)
  - Tab 6: Xuất Siêu Báo Cáo Excel (1-Click Master Export)
  - Tab 7: Đồng Bộ & Bóc Tách Chat Feishu Thông Minh (Feishu Smart Updater)
"""

import datetime
import glob
import os
import re
import warnings

# Tắt các cảnh báo không gây lỗi (UserWarning) của openpyxl
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
from typing import Any, Optional

import pandas as pd
import streamlit as st

from exporters import (
    export_master_report,
    generate_trucksheet_excel,
    generate_vgm_excel,
    inject_trucksheet_template,
    inject_vgm_template,
)
from feishu_sync import (
    DEFAULT_ASN_UPDATE_FIELDS,
    apply_updates_to_shipping_note,
    auto_cross_fill,
    available_asn_update_fields,
    build_asn_update_status,
    build_rows_without_asn,
    extract_anchors,
    filter_pending_questions,
    parse_feishu_chat,
)
from file_router import LocalFileWrapper, route_files
from parsers import (
    BookGopParser,
    HangChoXuatParser,
    MarketDictParser,
    SIPackingListParser,
    TrucksheetParser,
    VGMParser,
    WIPParser,
)
from utils import extract_dash_code, make_unique_columns
from validators import check_compliance, reconcile_documents, suggest_vehicle


def render_dataframe(df: Any, **kwargs) -> Any:
    """
    Hiển thị DataFrame an toàn tuyệt đối trên Streamlit:
    1. Tự động khử trùng lặp tên cột (chống lỗi Duplicate column names found).
    2. Chuẩn hóa các cột object hỗn hợp thành chuỗi đồng nhất (chống lỗi PyArrow ArrowTypeError).
    """
    if isinstance(df, pd.DataFrame) and not df.empty:
        df = df.copy()
        if df.columns.has_duplicates:
            df.columns = make_unique_columns(df.columns)
        for col in df.columns:
            if df[col].dtype == "object":
                df[col] = df[col].apply(lambda x: "" if pd.isna(x) else str(x))
    elif hasattr(df, "data") and isinstance(df.data, pd.DataFrame):
        data_df = df.data.copy()
        if data_df.columns.has_duplicates:
            data_df.columns = make_unique_columns(data_df.columns)
        for col in data_df.columns:
            if data_df[col].dtype == "object":
                data_df[col] = data_df[col].apply(lambda x: "" if pd.isna(x) else str(x))
        df.data = data_df
    return st.dataframe(df, **kwargs)


# ============================================================================
# CẤU HÌNH TRANG STREAMLIT
# ============================================================================
st.set_page_config(
    page_title="Lacoste VA2 – Logistics Automation Platform",
    page_icon="🐊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Custom CSS cho phong cách Lacoste sang trọng (Navy & Green)
st.markdown(
    """
    <style>
    .main-header {
        font-size: 26px;
        font-weight: 700;
        color: #1F4E79;
        margin-bottom: 4px;
    }
    .sub-header {
        font-size: 14px;
        color: #555555;
        margin-bottom: 18px;
    }
    .badge-ok {
        background-color: #E2F0D9;
        color: #385723;
        padding: 3px 8px;
        border-radius: 4px;
        font-weight: 600;
    }
    .badge-warn {
        background-color: #FFF2CC;
        color: #B25900;
        padding: 3px 8px;
        border-radius: 4px;
        font-weight: 600;
    }
    .badge-error {
        background-color: #FCE4D6;
        color: #C65911;
        padding: 3px 8px;
        border-radius: 4px;
        font-weight: 600;
    }
    .metric-card {
        background: #F8F9FA;
        border-radius: 8px;
        border-left: 5px solid #1F4E79;
        padding: 12px 16px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.08);
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================================
# KHỞI TẠO SESSION STATE
# ============================================================================
if "processed_data" not in st.session_state:
    st.session_state.processed_data = None
if "all_warnings" not in st.session_state:
    st.session_state.all_warnings = []
if "scanned_files" not in st.session_state:
    st.session_state.scanned_files = []
if "shipping_note_bytes" not in st.session_state:
    st.session_state.shipping_note_bytes = None
if "cross_changes" not in st.session_state:
    st.session_state.cross_changes = []
if "extracted_updates" not in st.session_state:
    st.session_state.extracted_updates = []
if "repaired_excel_bytes" not in st.session_state:
    st.session_state.repaired_excel_bytes = None
if "cross_fill_bytes" not in st.session_state:
    st.session_state.cross_fill_bytes = None


def _load_original_shipping_note() -> Optional[bytes]:
    """Lấy bytes gốc của Shipping note: ưu tiên file đã upload, sau đó file trên đĩa."""
    if st.session_state.shipping_note_bytes:
        return st.session_state.shipping_note_bytes
    default_name = "Shipping note - Lacoste-VA2.xlsx"
    if os.path.exists(default_name):
        try:
            with open(default_name, "rb") as f_orig:
                st.session_state.shipping_note_bytes = f_orig.read()
            return st.session_state.shipping_note_bytes
        except OSError:
            return None
    return None


# ============================================================================
# SIDEBAR: UPLOAD FILE & SMART FILE ROUTER
# ============================================================================
with st.sidebar:
    # Logo offline-safe: ưu tiên file logo nội bộ, nếu không có thì hiển thị
    # biểu tượng + wordmark bằng HTML (không phụ thuộc Internet).
    _logo_candidates = ["logo.png", "logo.jpg", "assets/logo.png", "assets\\logo.png"]
    _logo_path = next((p for p in _logo_candidates if os.path.exists(p)), None)
    if _logo_path:
        st.image(_logo_path, width=150)
    else:
        st.markdown(
            "<div style='font-size:44px;line-height:1;'>🐊</div>"
            "<div style='font-size:20px;font-weight:800;color:#1F4E79;letter-spacing:1px;'>LACOSTE</div>"
            "<div style='font-size:11px;color:#777;letter-spacing:2px;'>VA2 LOGISTICS HUB</div>",
            unsafe_allow_html=True,
        )
    st.markdown("### 🐊 VA2 Logistics Hub")
    st.caption("Bộ phận Xuất nhập khẩu – Nhà máy Lacoste VA2")
    st.markdown("---")

    st.subheader("📁 Tải Lên Tập Tin Excel")
    uploaded_files = st.file_uploader(
        "Kéo thả toàn bộ file nghiệp vụ (.xlsx, .xls):",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
        help="Hỗ trợ Hàng Chờ Xuất, Book Gộp, WIP, SI/Packing List, Trucksheet, VGM, Market Detail",
    )

    st.markdown("#### 🔍 Hoặc Quét Từ Thư Mục Nội Bộ")
    scan_folder = st.text_input("Đường dẫn thư mục chứa file Excel:", value=".", help="Nhập thư mục trên máy (ví dụ '.' hoặc đường dẫn tuyệt đối)")
    if st.button("🔄 Quét Thư Mục Tự Động", width="stretch"):
        all_fpaths = glob.glob(os.path.join(scan_folder, "*.xlsx")) + glob.glob(os.path.join(scan_folder, "*.xls"))
        valid_fpaths = [p for p in all_fpaths if not os.path.basename(p).startswith("~$")]
        if valid_fpaths:
            st.session_state.scanned_files = [LocalFileWrapper(p) for p in valid_fpaths]
            st.success(f"Đã tìm thấy {len(valid_fpaths)} file trong thư mục '{scan_folder}'!")
        else:
            st.warning(f"Không tìm thấy file .xlsx/.xls nào trong '{scan_folder}'")

    # Quyết định nguồn file
    active_files = uploaded_files if uploaded_files else st.session_state.scanned_files

    if active_files:
        route_res = route_files(active_files)

        st.markdown("#### 📊 Phân Loại Tập Tin")
        st.write(f"✅ Hợp lệ: **{route_res.total_valid}** file")

        with st.expander("Xem chi tiết phân loại", expanded=False):
            st.markdown(f"- **Hàng chờ xuất:** {len(route_res.group1)}")
            st.markdown(f"- **Book gộp / Shipping note:** {len(route_res.group2a)}")
            st.markdown(f"- **WIP VA2:** {len(route_res.group2b)}")
            st.markdown(f"- **SI & Packing List:** {len(route_res.group3)}")
            st.markdown(f"- **Trucksheet:** {len(route_res.group4a)}")
            st.markdown(f"- **VGM Form:** {len(route_res.group4b)}")
            st.markdown(f"- **Market Dict:** {len(route_res.group5)}")
            if route_res.duplicates:
                st.warning(f"♻️ Đã phát hiện & lọc {len(route_res.duplicates)} file trùng lặp")
            if route_res.ignored:
                st.info(f"⚠️ {len(route_res.ignored)} file bỏ qua (ngoại lai / file tạm)")

        if st.button("🚀 Bắt Đầu Xử Lý Toàn Diện", type="primary", width="stretch"):
            with st.spinner("Đang bóc tách & đối chiếu chéo dữ liệu toàn bộ nhóm file..."):
                all_warns = []

                # Reset toàn bộ dữ liệu dẫn xuất của lần xử lý trước để tránh
                # hiển thị/áp dụng nhầm kết quả cũ khi người dùng đổi bộ file.
                st.session_state.cross_changes = []
                st.session_state.extracted_updates = []
                st.session_state.repaired_excel_bytes = None
                st.session_state.cross_fill_bytes = None
                st.session_state.shipping_note_bytes = None
                st.session_state.processed_data = None

                # Lưu raw bytes của file Book gộp / Shipping note để phục vụ Module 7
                if route_res.group2a:
                    try:
                        first_bg = route_res.group2a[0]
                        if hasattr(first_bg, "getvalue"):
                            st.session_state.shipping_note_bytes = first_bg.getvalue()
                        elif hasattr(first_bg, "read"):
                            first_bg.seek(0)
                            st.session_state.shipping_note_bytes = first_bg.read()
                            first_bg.seek(0)
                    except Exception:
                        pass

                # 1. Hàng Chờ Xuất
                df_hcx, w1 = HangChoXuatParser().parse(route_res.group1)
                all_warns.extend(w1)

                # 2a. Book Gộp / Shipping Note
                dict_bg, w2 = BookGopParser().parse(route_res.group2a)
                all_warns.extend(w2)

                # 2b. WIP
                dict_wip, w_wip = WIPParser().parse(route_res.group2b)
                all_warns.extend(w_wip)

                # 3. SI & Packing List
                res_si, w3 = SIPackingListParser().parse(route_res.group3)
                all_warns.extend(w3)

                # 4a. Trucksheet
                res_ts, w4 = TrucksheetParser().parse(route_res.group4a)
                all_warns.extend(w4)

                # 4b. VGM Form
                res_vgm, w5 = VGMParser().parse(route_res.group4b)
                all_warns.extend(w5)

                # 5. Market Detail
                dict_mkt, w_mkt = MarketDictParser().parse(route_res.group5)
                all_warns.extend(w_mkt)

                # Đối chiếu chéo (Reconciliation)
                bgc_detail = dict_bg.get("GCL detail")
                if bgc_detail is None and "Report" not in dict_bg:
                    for k in dict_bg:
                        if "gcl" in k.lower():
                            bgc_detail = dict_bg[k]
                            break

                recon_res = reconcile_documents(
                    hang_cho_xuat=df_hcx,
                    book_gop_gcl=bgc_detail,
                    si_packing=res_si,
                    trucksheet=res_ts,
                    vgm=res_vgm,
                )

                # Compliance alerts
                comp_alerts = check_compliance(
                    book_gop_gcl=bgc_detail,
                    wip_data=dict_wip,
                    market_dict=dict_mkt,
                )

                # Đưa lỗi đối chiếu vào danh sách cảnh báo hệ thống thay vì
                # nuốt lỗi im lặng.
                for recon_err in getattr(recon_res, "errors", []):
                    all_warns.append(f"Lỗi đối chiếu chứng từ: {recon_err}")

                st.session_state.processed_data = {
                    "df_hcx": df_hcx,
                    "dict_bg": dict_bg,
                    "dict_wip": dict_wip,
                    "res_si": res_si,
                    "res_ts": res_ts,
                    "res_vgm": res_vgm,
                    "dict_mkt": dict_mkt,
                    "recon_res": recon_res,
                    "comp_alerts": comp_alerts,
                    "route_res": route_res,
                }
                st.session_state.all_warnings = all_warns
                st.success("✅ Đã xử lý & đối chiếu thành công toàn bộ dữ liệu!")

    st.markdown("---")
    st.markdown("💡 **Gợi ý:** Bạn có thể kéo thả toàn bộ thư mục chứa file hoặc dùng chức năng Quét Thư Mục Tự Động.")


# ============================================================================
# NỘI DUNG CHÍNH (MAIN AREA)
# ============================================================================
st.markdown('<div class="main-header">🐊 LACOSTE VA2 – LOGISTICS AUTOMATION PLATFORM</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="sub-header">Hệ thống Điều Hành, Đối Chiếu Chứng Từ & Kiểm Soát Tuân Thủ Vận Tải Quốc Tế</div>',
    unsafe_allow_html=True,
)

data = st.session_state.processed_data

# Cảnh báo hệ thống nếu có
if st.session_state.all_warnings:
    with st.expander(f"⚠️ Thông Báo & Cảnh Báo Hệ Thống ({len(st.session_state.all_warnings)})", expanded=False):
        for w in st.session_state.all_warnings:
            st.caption(w)

if not data:
    st.info("👋 Chào mừng bạn đến với VA2 Logistics Hub!\n\nVui lòng tải lên các file Excel tại thanh menu bên trái (hoặc bấm Quét Thư Mục Tự Động) rồi bấm Bắt Đầu Xử Lý Toàn Diện.")
    st.stop()


# Lấy các thành phần dữ liệu từ session_state
df_hcx: pd.DataFrame = data["df_hcx"]
dict_bg: dict = data["dict_bg"]
dict_wip: dict = data["dict_wip"]
res_si: list = data["res_si"]
res_ts: list = data["res_ts"]
res_vgm: list = data["res_vgm"]
dict_mkt: dict = data["dict_mkt"]
recon_res = data["recon_res"]
comp_alerts = data["comp_alerts"]

# Khởi tạo 7 Tabs
tabs = st.tabs([
    "🚚 1. Hàng Xuất Hôm Nay & Đo Tải",
    "⚖️ 2. Đối Chiếu Chứng Từ Đa Chiều",
    "📡 3. Radar Tuân Thủ & Tiến Độ SLA",
    "🔎 4. Tra Cứu Market & Soạn Email",
    "📝 5. Điền Form Trucksheet & VGM",
    "📊 6. Xuất Siêu Báo Cáo Master",
    "💬 7. Feishu Smart Updater",
])


# ============================================================================
# TAB 1: BẢNG ĐIỀU KHIỂN HÀNG XUẤT TRONG NGÀY (DAILY CRD & TRUCK BOARD)
# ============================================================================
with tabs[0]:
    st.subheader("📋 Bảng Điều Khiển Hàng Xuất Trong Ngày (Master Board)")

    if df_hcx.empty:
        st.warning("Chưa có dữ liệu Hàng Chờ Xuất (Nhóm 1). Vui lòng upload file 'HÀNG LC CHỜ XUẤT...xlsx'.")
    else:
        col_f1, col_f2, col_f3, col_f4, col_f5 = st.columns(5)
        with col_f1:
            sheets_avail = ["Tất cả tuyến"] + sorted(list(df_hcx["Sheet"].dropna().unique()))
            sel_sheet = st.selectbox("Tuyến xuất (Sheet):", sheets_avail)
        with col_f2:
            plates_avail = ["Tất cả xe"] + sorted([p for p in df_hcx["Bien_So_Xe"].dropna().unique() if p])
            sel_plate = st.selectbox("Biển số xe:", plates_avail)
        with col_f3:
            search_po = st.text_input("Tìm số PO#:", placeholder="Nhập PO...")
        with col_f4:
            search_asn = st.text_input("Tìm mã ASN:", placeholder="Nhập ASN...")
        with col_f5:
            search_style = st.text_input("Tìm mã STYLE#:", placeholder="Nhập Style...")

        filtered_df = df_hcx.copy()
        if sel_sheet != "Tất cả tuyến":
            filtered_df = filtered_df[filtered_df["Sheet"] == sel_sheet]
        if sel_plate != "Tất cả xe":
            filtered_df = filtered_df[filtered_df["Bien_So_Xe"] == sel_plate]
        if search_po:
            filtered_df = filtered_df[filtered_df["PO#"].astype(str).str.contains(search_po.strip(), case=False)]
        if search_asn:
            filtered_df = filtered_df[filtered_df["ASN"].astype(str).str.contains(search_asn.strip(), case=False)]
        if search_style:
            filtered_df = filtered_df[filtered_df["STYLE#"].astype(str).str.contains(search_style.strip(), case=False)]

        st.markdown("#### 🎛️ Đo Lường Tải Trọng & Gợi Ý Phương Tiện (Load Meter)")
        tot_ctn = filtered_df["CTN"].sum()
        tot_pcs = filtered_df["PCS"].sum()
        tot_gw = filtered_df["GW_KG"].sum()
        tot_nw = filtered_df["NW_KG"].sum()
        tot_cbm = filtered_df["CBM"].sum()

        m_col1, m_col2, m_col3, m_col4, m_col5, m_col6 = st.columns(6)
        m_col1.metric("Tổng Kiện (CTN)", f"{tot_ctn:,.0f}")
        m_col2.metric("Tổng Chiếc (PCS)", f"{tot_pcs:,.0f}")
        m_col3.metric("Trọng Lượng GW", f"{tot_gw:,.1f} kg")
        m_col4.metric("Trọng Lượng NW", f"{tot_nw:,.1f} kg")
        m_col5.metric("Số Khối (CBM)", f"{tot_cbm:,.3f} m³")

        veh_sug = suggest_vehicle(tot_cbm, tot_gw)
        with m_col6:
            if veh_sug.is_overloaded:
                st.error(f"🚨 VƯỢT TẢI: {veh_sug.vehicle_type}")
            else:
                st.success(f"🚛 Gợi ý: **{veh_sug.vehicle_type}**")

        st.caption(
            f"Tải thể tích CBM: {veh_sug.cbm_usage_pct:.1f}% ({tot_cbm:.2f}/{veh_sug.max_cbm:.0f} m³) | "
            f"Tải khối lượng GW: {veh_sug.gw_usage_pct:.1f}% ({tot_gw:.1f}/{veh_sug.max_gw_kg:,.0f} kg)"
        )
        if veh_sug.warnings:
            for w in veh_sug.warnings:
                st.warning(f"⚠️ {w}")

        st.markdown("---")

        st.markdown(f"##### 📑 Danh Sách Lô Hàng Chờ Xuất ({len(filtered_df):,} dòng)")
        cols_display = [
            "Sheet", "LINE", "ASN", "SO", "PO#", "STYLE#", "Color", "CTN", "PCS",
            "GW_KG", "NW_KG", "CBM", "CRD", "Bien_So_Xe", "Tai_Xe", "Cua_Xuat", "NOTED"
        ]
        valid_cols = [c for c in cols_display if c in filtered_df.columns]
        render_dataframe(
            filtered_df[valid_cols],
            width="stretch",
            height=320,
        )

        st.markdown("#### 🚛 Danh Sách Xe & Tài Xế Xuất Kho Hôm Nay")
        truck_rows = filtered_df[
            filtered_df["Bien_So_Xe"].astype(str).str.strip().ne("")
            | filtered_df["Tai_Xe"].astype(str).str.strip().ne("")
        ]
        if not truck_rows.empty:
            driver_board = (
                truck_rows.groupby(["Bien_So_Xe", "Tai_Xe", "SDT_Tai_Xe", "CCCD", "Cua_Xuat", "Tai_Trong"])
                .agg({
                    "CTN": "sum",
                    "PCS": "sum",
                    "GW_KG": "sum",
                    "CBM": "sum",
                    "Ghi_Chu_Ghep_Xe": "first",
                })
                .reset_index()
            )
            render_dataframe(driver_board, width="stretch")

            # KHUNG TIN NHẮN ĐIỀU PHỐI XE GỬI ZALO / FEISHU
            st.markdown("#### 💬 Khung Tin Nhắn Điều Phối Xe Gửi Zalo / Feishu Cho Bảo Vệ & Tài Xế")
            st.caption("Nhấp nút Copy ở góc trên bên phải khung văn bản để gửi nhanh vào nhóm chat:")

            dispatch_lines = [
                "📢 [LỆNH ĐIỀU XE & DANH SÁCH TÀI XẾ XUẤT HÀNG - NHÀ MÁY LACOSTE VA2]",
                f"Thời gian lập lệnh: {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')}",
                f"Tổng số xe xuất kho: {len(driver_board)} xe",
                "--------------------------------------------------",
            ]

            for idx, r_drv in driver_board.iterrows():
                plate = r_drv.get("Bien_So_Xe") or "Chưa rõ biển số"
                driver = r_drv.get("Tai_Xe") or "Chưa rõ tài xế"
                phone = r_drv.get("SDT_Tai_Xe") or "N/A"
                cccd = r_drv.get("CCCD") or "N/A"
                door = r_drv.get("Cua_Xuat") or "Cửa xuất mặc định"
                cap = r_drv.get("Tai_Trong") or "N/A"
                c_sum = r_drv.get("CTN", 0)
                p_sum = r_drv.get("PCS", 0)
                gw_sum = r_drv.get("GW_KG", 0.0)
                cbm_sum = r_drv.get("CBM", 0.0)
                ghep = r_drv.get("Ghi_Chu_Ghep_Xe") or ""

                # Tìm danh sách ASN tương ứng của xe này
                sub_asns = truck_rows[truck_rows["Bien_So_Xe"] == plate]["ASN"].dropna().unique()
                asn_str = ", ".join([str(a) for a in sub_asns[:6]])

                msg_item = (
                    f"🚛 XE {idx + 1}: {plate} (Tải trọng: {cap})\n"
                    f"   👤 Tài xế: {driver} | SĐT: {phone} | CCCD: {cccd}\n"
                    f"   🚪 Cửa xuất: Cửa {door}\n"
                    f"   📦 Số lượng: {c_sum:,.0f} kiện | {p_sum:,.0f} pcs | {gw_sum:,.1f} kg | {cbm_sum:.3f} m³\n"
                    f"   📑 Mã ASN: {asn_str}\n"
                    f"   📝 Ghi chú ghép: {ghep if ghep else 'Đi thẳng / Không ghép'}\n"
                )
                dispatch_lines.append(msg_item)

            dispatch_lines.append("Kính đề nghị Đội Bảo vệ & Thủ kho hỗ trợ kiểm tra xe và hướng dẫn tài xế vào đúng cửa xuất.")
            st.code("\n".join(dispatch_lines), language="text")
        else:
            st.info("Hiện chưa có thông tin biển số xe / tài xế trong dữ liệu đã chọn.")


# ============================================================================
# TAB 2: ĐỐI CHIẾU CHÉNG TỪ ĐA CHIỀU (MULTI-DOC RECONCILIATION)
# ============================================================================
with tabs[1]:
    st.subheader("⚖️ Đối Chiếu Chứng Từ Đa Chiều (5 Nguồn Dữ Liệu)")
    st.caption("Tự động so sánh số lượng Kiện (CTN), Chiếc (PCS), Khối lượng (GW), Thể tích (CBM) và Biển số xe giữa Hàng Chờ Xuất, Book Gộp, Packing List, Trucksheet và VGM.")

    r_summ = recon_res.summary

    if getattr(recon_res, "errors", None):
        st.error(
            "Đối chiếu chưa hoàn tất. Chi tiết lỗi:\n\n"
            + "\n".join(f"- {e}" for e in recon_res.errors)
        )

    c_s1, c_s2, c_s3, c_s4, c_s5 = st.columns(5)
    c_s1.metric("Tổng Mã ASN Quét Được", f"{r_summ.get('total_asn', 0):,}")
    c_s2.metric("ASN Trong Phạm Vi Vận Hành", f"{r_summ.get('in_scope_asn', r_summ.get('total_asn', 0)):,}")
    c_s3.metric("Khớp Hoàn Toàn (OK)", f"{r_summ.get('ok', 0):,}")
    c_s4.metric("Lệch Số Liệu (Mismatch)", f"{r_summ.get('mismatch', 0):,}", delta="-Cảnh báo" if r_summ.get('mismatch', 0) > 0 else "0")
    c_s5.metric("Thiếu Chứng Từ (in-scope)", f"{r_summ.get('missing', 0):,}")

    st.caption(
        f"ASN chỉ có Book gộp (ngoài phạm vi vận hành): **{r_summ.get('book_gop_only', 0):,}** · "
        f"ASN không có bất kỳ chứng từ nào: **{r_summ.get('missing_all', 0):,}**"
    )

    st.markdown("---")

    # Bảng chi tiết sai lệch
    st.markdown(f"#### 🚨 Chi Tiết Các Điểm Sai Lệch Phát Hiện Được ({len(recon_res.mismatches):,} điểm)")
    if recon_res.mismatches.empty:
        st.success("🎉 TUYỆT VỜI: Không phát hiện bất kỳ sai lệch nào giữa 5 nguồn chứng từ!")
    else:
        m_col1, m_col2 = st.columns([1, 2])
        with m_col1:
            field_opts = ["Tất cả trường"] + sorted(
                [str(x) for x in recon_res.mismatches["field"].dropna().unique()]
            ) if "field" in recon_res.mismatches.columns else ["Tất cả trường"]
            sel_field = st.selectbox("Lọc theo trường:", field_opts, key="recon_field_filter")
        with m_col2:
            recon_search = st.text_input(
                "Tìm ASN / PO / Booking:", placeholder="Nhập mã cần tìm...", key="recon_search"
            )

        mismatch_view = recon_res.mismatches.copy()
        if sel_field != "Tất cả trường" and "field" in mismatch_view.columns:
            mismatch_view = mismatch_view[mismatch_view["field"].astype(str) == sel_field]
        if recon_search.strip():
            needle = recon_search.strip()
            mask = pd.Series(False, index=mismatch_view.index)
            for c in ("asn", "po", "booking_no"):
                if c in mismatch_view.columns:
                    mask |= mismatch_view[c].astype(str).str.contains(needle, case=False, na=False)
            mismatch_view = mismatch_view[mask]

        st.caption(
            f"Hiển thị {len(mismatch_view):,}/{len(recon_res.mismatches):,} điểm. "
            "Các dòng chênh lệch vượt ngưỡng dung sai (CTN/PCS: 0 · CBM: 0.02 · GW/NW: 0.5 kg)."
        )
        render_dataframe(mismatch_view, width="stretch", height=280)

    # Bảng ma trận thiếu chứng từ
    st.markdown("#### 📂 Ma Trận Kiểm Soát Thiếu Chứng Từ (Missing Documents Radar)")
    if not recon_res.missing_docs.empty:
        missing_base = recon_res.missing_docs.copy()
        if "in_scope" in missing_base.columns:
            missing_base = missing_base[missing_base["in_scope"].astype(bool)]
        else:
            missing_base = missing_base.iloc[0:0]

        missing_filter = missing_base[
            (~missing_base["has_cho_xuat"])
            | (~missing_base["has_book_gop"])
            | (~missing_base["has_si"])
            | (~missing_base["has_trucksheet"])
            | (~missing_base["has_vgm"])
        ]
        only_incomplete = st.checkbox(
            "Chỉ hiển thị ASN còn thiếu ít nhất 1 chứng từ", value=True, key="missing_only"
        )
        view_missing = missing_filter if only_incomplete else missing_base
        st.write(
            f"Tìm thấy **{len(missing_filter)}** ASN trong phạm vi vận hành chưa đủ bộ 5 chứng từ "
            f"(trên tổng **{len(missing_base)}** ASN in-scope)."
        )
        render_dataframe(view_missing, width="stretch", height=240)
    else:
        st.info("Chưa có dữ liệu chứng từ để dựng ma trận thiếu chứng từ.")


# ============================================================================
# TAB 3: RADAR KIỂM SOÁT TIẾN ĐỘ & TUÂN THỦ (COMPLIANCE & SLA RADAR)
# ============================================================================
with tabs[2]:
    st.subheader("🎯 Radar Kiểm Soát Tiến Độ Sản Xuất & Tuân Thủ SLA Xuất Khẩu")

    c_crit = sum(1 for a in comp_alerts if a.level == "CRITICAL")
    c_warn = sum(1 for a in comp_alerts if a.level == "WARNING")
    c_info = sum(1 for a in comp_alerts if a.level == "INFO")

    col_r1, col_r2, col_r3 = st.columns(3)
    col_r1.metric("🚨 Cảnh Báo Nghiêm Trọng (CRITICAL)", f"{c_crit}")
    col_r2.metric("⚠️ Cảnh Báo Cần Lưu Ý (WARNING)", f"{c_warn}")
    col_r3.metric("ℹ️ Thông Tin Theo Dõi (INFO)", f"{c_info}")

    st.markdown("---")

    st.markdown("#### 📡 Danh Sách Cảnh Báo Vi Phạm SLA & Green Light")
    if not comp_alerts:
        st.success("✅ Toàn bộ lô hàng đều tuân thủ đúng tiến độ SLA, Green light và quy định CO!")
    else:
        alert_dicts = [
            {
                "Mức độ": a.level,
                "Nhóm": a.category,
                "ASN": a.asn,
                "MPS#": a.mps,
                "STYLE#": a.style,
                "Nội dung cảnh báo": a.message,
            }
            for a in comp_alerts
        ]
        alert_df = pd.DataFrame(alert_dicts)
        render_dataframe(alert_df, width="stretch", height=280)

    # Hiển thị tiến độ WIP nếu có
    wip_prod = dict_wip.get("Prod Status")
    if wip_prod is not None and not wip_prod.empty:
        st.markdown("#### 🏭 Bảng Theo Dõi Tiến Độ May Xưởng (LC SS27 WIP VA2)")
        render_dataframe(wip_prod.head(20), width="stretch", height=220)


# ============================================================================
# TAB 4: TRỢ LÝ TRA CỨU MARKET & TỰ ĐỘNG VIẾT EMAIL (SMART LOOKUP)
# ============================================================================
with tabs[3]:
    st.subheader("🔎 Trợ Lý Tra Cứu Market & Soạn Email Thông Báo Xuất Hàng")

    mkt_db = dict_mkt.get("lookup_db")
    if mkt_db is not None and not mkt_db.empty:
        st.markdown("#### 🗺️ Cơ Sở Dữ Liệu Thị Trường Xuất Khẩu & Forwarder")
        sel_dest = st.selectbox("Chọn thị trường / Cảng đến muốn tra cứu:", ["Tất cả"] + sorted(list(mkt_db["Destination"].dropna().unique())))
        disp_mkt = mkt_db if sel_dest == "Tất cả" else mkt_db[mkt_db["Destination"] == sel_dest]
        render_dataframe(disp_mkt, width="stretch", height=220)

    st.markdown("---")
    st.markdown("#### ✉️ Trình Soạn Email Tự Động (Shipping Advice Email Drafter)")

    if df_hcx.empty:
        st.info("Chưa có danh sách ASN để tạo email.")
    else:
        asns_list = sorted([str(a) for a in df_hcx["ASN"].dropna().unique() if a])
        chosen_asn = st.selectbox("Chọn mã ASN muốn soạn email:", ["-- Chọn ASN --"] + asns_list)

        if chosen_asn != "-- Chọn ASN --" and not df_hcx.empty:
            sub_asn = df_hcx[df_hcx["ASN"] == chosen_asn]
            r0 = sub_asn.iloc[0]

            po_val = r0.get("PO#", "")
            style_val = r0.get("STYLE#", "")
            color_val = r0.get("Color", "")
            sheet_val = r0.get("Sheet", "")
            tot_c = sub_asn["CTN"].sum()
            tot_p = sub_asn["PCS"].sum()
            tot_cbm_val = sub_asn["CBM"].sum()
            tot_gw_val = sub_asn["GW_KG"].sum()
            truck_val = r0.get("Bien_So_Xe", "Đang xếp xe")

            email_subject = f"[VA2 SHIPPING ADVICE] LACOSTE - ASN: {chosen_asn} - PO#: {po_val} - STYLE: {style_val} - CRD: {r0.get('CRD', '')}"
            email_body = f"""Dear Team / Forwarder,

Nhà máy may Lacoste VA2 (Artiverse Apparel Co., Ltd) xin thông báo kế hoạch xuất hàng cho lô hàng sau:

- Mã ASN: {chosen_asn}
- Số PO#: {po_val}
- Mã Style: {style_val} (Color: {color_val})
- Tuyến xuất / Thị trường: {sheet_val}
- Tổng số kiện: {tot_c:,.0f} CTNS
- Tổng số lượng: {tot_p:,.0f} PCS
- Số khối (CBM): {tot_cbm_val:.3f} m³
- Trọng lượng (GW): {tot_gw_val:.2f} KGS
- Xe vận chuyển / Biển số: {truck_val}

Kính đề nghị Quý đối tác xác nhận lịch tiếp nhận và hoàn tất các thủ tục liên quan.

Trân trọng cảm ơn,
Bộ phận Logistics & Xuất nhập khẩu – Lacoste VA2 Factory
"""
            st.text_input("Tiêu đề Email:", value=email_subject)
            st.text_area("Nội dung Email (Copy & Paste vào Outlook):", value=email_body, height=200)


# ============================================================================
# TAB 5: TỰ ĐỘNG ĐIỀN FORM VGM & TRUCKSHEET (AUTO-FORM FILLER)
# ============================================================================
with tabs[4]:
    st.subheader("📝 Tự Động Điền Form Chuẩn Hóa Trucksheet & VGM")
    st.caption("Lựa chọn sinh file mới theo chuẩn doanh nghiệp hoặc Tiêm dữ liệu vào đúng mẫu biểu gốc của nhà máy.")

    if df_hcx.empty:
        st.warning("Cần có dữ liệu Hàng Chờ Xuất để trích xuất dữ liệu đóng hàng.")
    else:
        form_mode = st.radio(
            "Phương thức xuất form:",
            ["✨ Mẫu Chuẩn Doanh Nghiệp (Standard Corporate Form)", "🎯 Tiêm Vào Template Gốc Nhà Máy (Original Template Injection)"],
            horizontal=True,
        )

        avail_bks = sorted(list(df_hcx["Sheet"].dropna().unique()))
        sel_bk_target = st.selectbox("Chọn tuyến hàng xuất Trucksheet:", avail_bks)
        hcx_route = df_hcx[df_hcx["Sheet"] == sel_bk_target]

        # Ưu tiên thông tin chuyến xe thật từ Trucksheet đã upload (nếu khớp
        # biển số với Hàng Chờ Xuất), thay vì hardcode seal/tare weight.
        def _norm_plate_ui(value: Any) -> str:
            return re.sub(r"[\s\-\.]", "", str(value or "")).upper()

        plate_on_hcx = ""
        if not hcx_route["Bien_So_Xe"].dropna().empty:
            plate_on_hcx = str(hcx_route["Bien_So_Xe"].dropna().iloc[0]).strip()

        parsed_ts_hdr: dict[str, Any] = {}
        for ts_item in res_ts or []:
            if not isinstance(ts_item, dict):
                continue
            hdr = ts_item.get("header_info", {}) or {}
            if plate_on_hcx and _norm_plate_ui(hdr.get("Truck Plate Number")) == _norm_plate_ui(plate_on_hcx):
                parsed_ts_hdr = hdr
                break
        if not parsed_ts_hdr:
            for ts_item in res_ts or []:
                if isinstance(ts_item, dict) and ts_item.get("header_info"):
                    parsed_ts_hdr = ts_item["header_info"]
                    break

        default_booking = str(parsed_ts_hdr.get("Booking No") or f"BK_{sel_bk_target}").strip()
        default_plate = plate_on_hcx or str(parsed_ts_hdr.get("Truck Plate Number") or "").strip()
        default_seals = [str(s).strip() for s in (parsed_ts_hdr.get("Seal numbers") or []) if str(s).strip()]
        default_vendor = str(parsed_ts_hdr.get("VENDOR NAME") or "ARTIVERSE APPAREL CO., LTD (VA2 FACTORY)").strip()
        default_consignee = str(parsed_ts_hdr.get("CONSIGNEE NAME") or "LACOSTE LOGISTICS CENTER").strip()

        st.markdown("##### 🧾 Thông Tin Chuyến Xe (có thể chỉnh sửa trước khi xuất form)")
        f_col1, f_col2 = st.columns(2)
        with f_col1:
            booking_no_val = st.text_input("Số Booking No:", value=default_booking, key=f"form_booking_{sel_bk_target}")
            seal_text = st.text_input(
                "Số Seal (cách nhau bởi dấu phẩy hoặc chấm phẩy):",
                value=", ".join(default_seals),
                key=f"form_seals_{sel_bk_target}",
                help="Để trống nếu chưa có seal. Hệ thống sẽ tự tách theo dấu phẩy/chấm phẩy.",
            )
        with f_col2:
            truck_plate_val = st.text_input("Biển số xe:", value=default_plate, key=f"form_plate_{sel_bk_target}")
            tare_weight = st.number_input(
                "Tare weight xe/container (kg):",
                min_value=0.0,
                value=2180.0,
                step=10.0,
                key=f"form_tare_{sel_bk_target}",
                help="Khối lượng bì của xe/container dùng để tính VGM = Tổng GW + Tare weight.",
            )

        with st.expander("Thông tin pháp lý in trên form", expanded=False):
            vendor_name_val = st.text_input("Vendor name:", value=default_vendor, key=f"form_vendor_{sel_bk_target}")
            consignee_name_val = st.text_input("Consignee name:", value=default_consignee, key=f"form_consignee_{sel_bk_target}")

        seal_numbers_val = [
            s.strip() for s in re.split(r"[,;\n]+", seal_text or "") if s.strip()
        ]

        col_af1, col_af2 = st.columns(2)

        with col_af1:
            st.markdown("##### 🚛 Xuất File Trucksheet")
            ts_cargo = hcx_route[["ASN", "PO#", "CTN", "CBM", "SO"]].rename(
                columns={"CTN": "NO. OF CARTON", "SO": "SO#"}
            ).copy()
            ts_cargo["Booking No"] = booking_no_val

            render_dataframe(ts_cargo.head(10), width="stretch")

            if "Tiêm Vào Template Gốc" in form_mode and os.path.exists("Trucksheet_70490020809308.xlsx"):
                with open("Trucksheet_70490020809308.xlsx", "rb") as f_tpl:
                    tpl_bytes = f_tpl.read()
                ts_bytes = inject_trucksheet_template(
                    template_source=tpl_bytes,
                    booking_no=booking_no_val,
                    vendor_name=vendor_name_val,
                    consignee_name=consignee_name_val,
                    truck_plate=truck_plate_val,
                    seal_numbers=seal_numbers_val,
                    cargo_details=ts_cargo,
                )
            else:
                ts_bytes = generate_trucksheet_excel(
                    booking_no=booking_no_val,
                    vendor_name=vendor_name_val,
                    consignee_name=consignee_name_val,
                    truck_plate=truck_plate_val,
                    seal_numbers=seal_numbers_val,
                    cargo_details=ts_cargo,
                )

            st.download_button(
                label=f"⬇️ Tải Trucksheet ({sel_bk_target})",
                data=ts_bytes,
                file_name=f"Trucksheet_{sel_bk_target}_{datetime.date.today().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        with col_af2:
            st.markdown("##### ⚖️ Xuất Khai Báo Khối Lượng VGM (SOLAS LCL)")
            tot_nw_val = float(hcx_route["NW_KG"].sum())
            tot_gw_val = float(hcx_route["GW_KG"].sum())
            vgm_cargo = pd.DataFrame([{
                "Outer package": "Flat pack",
                "Qty": int(hcx_route["PCS"].sum()),
                "Total NW": round(tot_nw_val, 2),
                "Total GW": round(tot_gw_val, 2),
            }])
            render_dataframe(vgm_cargo, width="stretch")

            calc_vgm = round(tot_gw_val + float(tare_weight), 2)
            st.caption(
                f"VGM = Tổng GW {tot_gw_val:,.2f} kg + Tare weight {float(tare_weight):,.2f} kg "
                f"= **{calc_vgm:,.2f} kg**"
            )
            if calc_vgm < tot_gw_val:
                st.error("VGM nhỏ hơn tổng GW — kiểm tra lại tare weight!")

            if "Tiêm Vào Template Gốc" in form_mode and os.path.exists("VGM_Form_LCL_VN_70490020809308.xlsx"):
                with open("VGM_Form_LCL_VN_70490020809308.xlsx", "rb") as f_vgm:
                    vgm_tpl_bytes = f_vgm.read()
                vgm_bytes = inject_vgm_template(
                    template_source=vgm_tpl_bytes,
                    shipper="ARTIVERSE APPAREL CO., LTD",
                    booking_no=booking_no_val,
                    cargo_details=vgm_cargo,
                    vgm_kg=calc_vgm,
                )
            else:
                vgm_bytes = generate_vgm_excel(
                    shipper="ARTIVERSE APPAREL CO., LTD",
                    booking_no=booking_no_val,
                    cargo_details=vgm_cargo,
                    vgm_kg=calc_vgm,
                )

            st.download_button(
                label=f"⬇️ Tải VGM Form SOLAS ({sel_bk_target})",
                data=vgm_bytes,
                file_name=f"VGM_Form_{sel_bk_target}_{datetime.date.today().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )


# ============================================================================
# TAB 6: XUẤT SIÊU BÁO CÁO EXCEL (1-CLICK MASTER EXPORT)
# ============================================================================
with tabs[5]:
    st.subheader("📊 Xuất Siêu Báo Cáo Excel Tổng Hợp (1-Click Master Export)")
    st.caption("Tạo file Master_Logistics_Report với đầy đủ màu sắc, định dạng ô, auto-fit độ rộng cột và phân tách từng sheet chuyên biệt.")

    st.markdown("##### Chọn các bảng muốn đóng gói vào báo cáo:")
    ck1 = st.checkbox("1. Sheet '1_Master_Cho_Xuat' (Toàn bộ hàng chờ xuất & thông tin xe)", value=True)
    ck2 = st.checkbox("2. Sheet '2_Danh_Sach_Xe_Tai_Xe' (Danh sách điều phối xe & tài xế hôm nay)", value=True)
    ck3 = st.checkbox("3. Sheet '3_Canh_Bao_Sai_Lech' (Toàn bộ điểm sai lệch phát hiện qua đối chiếu)", value=True)
    ck4 = st.checkbox("4. Sheet '4_Theo_Doi_Booking_CO' (Kiểm soát tuân thủ SLA Booking & COO)", value=True)
    ck5 = st.checkbox("5. Sheet '5_Tong_Hop_WIP_OTD' (Tiến độ sản xuất xưởng may & nguyên nhân trễ)", value=True)
    ck6 = st.checkbox("6. Sheet '6_Thieu_Chung_Tu' (Ma trận ASN còn thiếu chứng từ trong phạm vi vận hành)", value=True)

    today_str = datetime.date.today().strftime("%Y%m%d")

    export_df_hcx = df_hcx if ck1 else None
    export_df_driver = (
        df_hcx[["Bien_So_Xe", "Tai_Xe", "SDT_Tai_Xe", "CCCD", "Cua_Xuat", "Tai_Trong", "Ghi_Chu_Ghep_Xe", "CTN", "PCS"]]
        .dropna(subset=["Bien_So_Xe"])
        .drop_duplicates()
        if ck2 and not df_hcx.empty else None
    )
    export_df_mismatch = recon_res.mismatches if ck3 and not recon_res.mismatches.empty else None

    bgc_df = dict_bg.get("GCL detail")
    export_df_bk = None
    if ck4 and bgc_df is not None and not bgc_df.empty:
        cols_bk = [c for c in ["Buyer PO#", "ASN #", "STYLE", "dash_code", "Booking date", "ETD", "Booking Compliance", "COO application date "] if c in bgc_df.columns]
        export_df_bk = bgc_df[cols_bk].head(200)

    wip_prod = dict_wip.get("Prod Status")
    export_df_wip = wip_prod.head(100) if ck5 and wip_prod is not None else None

    export_df_missing = None
    if ck6 and not recon_res.missing_docs.empty:
        export_df_missing = recon_res.missing_docs.copy()
        if "in_scope" in export_df_missing.columns:
            export_df_missing = export_df_missing[export_df_missing["in_scope"].astype(bool)]
        # Chỉ xuất các ASN còn thiếu ít nhất 1 chứng từ
        if not export_df_missing.empty:
            export_df_missing = export_df_missing[
                (~export_df_missing["has_cho_xuat"])
                | (~export_df_missing["has_book_gop"])
                | (~export_df_missing["has_si"])
                | (~export_df_missing["has_trucksheet"])
                | (~export_df_missing["has_vgm"])
            ]
        if export_df_missing.empty:
            export_df_missing = None

    st.markdown("---")
    if st.button("🚀 Tạo Báo Cáo Excel Master Ngay", type="primary"):
        with st.spinner("Đang định dạng bảng biểu, tạo viền và đóng khung theo tiêu chuẩn..."):
            excel_bytes = export_master_report(
                master_cho_xuat=export_df_hcx,
                danh_sach_xe=export_df_driver,
                canh_bao_sai_lech=export_df_mismatch,
                theo_doi_booking_co=export_df_bk,
                tong_hop_wip=export_df_wip,
                thieu_chung_tu=export_df_missing,
            )
            st.success("🎉 Báo cáo Excel Master đã sẵn sàng để tải xuống!")
            st.download_button(
                label="📥 Tải Ngay File Master_Logistics_Report_VA2.xlsx",
                data=excel_bytes,
                file_name=f"Master_Logistics_Report_{today_str}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )


# ============================================================================
# TAB 7: ĐỒNG BỘ & BÓC TÁCH CHAT FEISHU THÔNG MINH (MODULE 7)
# ============================================================================
with tabs[6]:
    st.subheader("💬 Feishu Smart Updater & AI Cross-Sync (Module 7)")
    st.caption("Tự động hóa đồng bộ hai chiều giữa nhóm chat Feishu/Zalo với file 'Shipping note - Lacoste-VA2.xlsx' (sheet ' GCL detail').")

    gcl_master = dict_bg.get("GCL detail")
    if gcl_master is None:
        for k in dict_bg:
            if "gcl" in k.lower():
                gcl_master = dict_bg[k]
                break

    if gcl_master is None or gcl_master.empty:
        st.warning("⚠️ Chưa tìm thấy dữ liệu sheet ' GCL detail' trong nhóm file Book gộp / Shipping note. Vui lòng kiểm tra lại file upload.")
    else:
        anchors_dict = extract_anchors(gcl_master)
        rows_without_asn_df, rows_without_asn_summary = build_rows_without_asn(
            gcl_master
        )

        st_sub1, st_sub2, st_sub3, st_sub4, st_sub5 = st.tabs([
            "⚡ 7.1. Tự Động Điền Chéo (Auto Cross-Fill)",
            "📋 7.2. Nhắc Việc & Soạn Câu Hỏi Theo PIC",
            "🧠 7.3. Bóc Tách Chat Thông Minh & Ghi Đè Excel",
            "🕵️ 7.4. ASN Chưa Cập Nhật",
            "📭 7.5. Dòng Chưa Có Mã ASN",
        ])

        # --- SUB-TAB 7.1: TỰ ĐỘNG ĐIỀN CHÉO ---
        with st_sub1:
            st.markdown("##### ⚡ Tự Động Điền Chéo Dữ Liệu Từ HCX, Trucksheet, SI vào Shipping Note")
            cross_desc = (
                "Hệ thống sẽ đối chiếu mã ASN giữa các file để tự động đề xuất điền:\n"
                "- **SONumber**: Lấy từ cột `SO` của Hàng Chờ Xuất.\n"
                "- **Cargo loading date**: Lấy từ ngày `CRD` của Hàng Chờ Xuất.\n"
                "- **NOTE - HBL**: Lấy từ số `Booking No` của Trucksheet hoặc SI."
            )
            st.write(cross_desc)

            if st.button("🔍 Quét & Tìm Dữ Liệu Có Thể Điền Chéo", type="primary", key="btn_scan_cross_fill"):
                _, cross_changes = auto_cross_fill(
                    gcl_df=gcl_master,
                    hcx_df=df_hcx,
                    trucksheet_data=res_ts,
                    si_data=res_si,
                )
                st.session_state.cross_changes = cross_changes
                st.session_state.cross_fill_bytes = None
                if cross_changes:
                    st.success(f"🎉 Phát hiện {len(cross_changes)} ô dữ liệu có thể điền chéo tự động!")
                else:
                    st.info("Hiện tại toàn bộ các ô tương ứng đã có dữ liệu hoặc không có mã ASN khớp mới.")

            if st.session_state.cross_changes:
                st.markdown("##### 📋 Bảng Duyệt Điền Chéo Trước Khi Ghi Vào Excel")
                st.caption(
                    "Một ASN có thể gồm nhiều dòng color/size — khi ghi, hệ thống sẽ cập nhật "
                    "**tất cả các dòng** thuộc ASN đó. Bỏ tích [approved] nếu không muốn áp dụng."
                )

                # Gộp các đề xuất trùng (cùng ASN + cùng cột) để bảng gọn hơn;
                # việc ghi Excel vẫn phủ toàn bộ các dòng của ASN.
                collapsed: dict[tuple[str, str], dict] = {}
                for item in st.session_state.cross_changes:
                    key = (str(item.get("anchor", "")), str(item.get("field", "")))
                    if key not in collapsed:
                        collapsed[key] = {
                            "approved": True,
                            "anchor": item.get("anchor", ""),
                            "anchor_type": item.get("anchor_type", "ASN"),
                            "field": item.get("field", ""),
                            "old_val": item.get("old_val", ""),
                            "new_val": item.get("new_val", ""),
                            "source": item.get("source", ""),
                            "confidence": item.get("confidence", 0.0),
                            "rows": 1,
                        }
                    else:
                        collapsed[key]["rows"] += 1

                cross_df = pd.DataFrame(list(collapsed.values()))
                cross_cols = [
                    "approved", "anchor", "anchor_type", "field", "old_val",
                    "new_val", "source", "rows", "confidence",
                ]
                cross_cols = [c for c in cross_cols if c in cross_df.columns]

                edited_cross_df = st.data_editor(
                    cross_df[cross_cols],
                    column_config={
                        "approved": st.column_config.CheckboxColumn("Duyệt", default=True),
                        "anchor": st.column_config.TextColumn("Mã Đơn / Khóa"),
                        "anchor_type": st.column_config.TextColumn("Loại"),
                        "field": st.column_config.TextColumn("Cột Sẽ Cập Nhật"),
                        "old_val": st.column_config.TextColumn("Giá Trị Cũ"),
                        "new_val": st.column_config.TextColumn("Giá Trị Mới"),
                        "source": st.column_config.TextColumn("Nguồn"),
                        "rows": st.column_config.NumberColumn("Số dòng ASN", format="%d"),
                        "confidence": st.column_config.NumberColumn("Độ Tin Cậy", format="%.2f"),
                    },
                    hide_index=True,
                    width="stretch",
                    key="cross_fill_editor",
                )

                st.markdown("---")
                if st.button(
                    "💾 Ghi Các Đề Xuất Đã Duyệt Vào Shipping Note",
                    type="primary",
                    key="btn_apply_cross_fill",
                ):
                    orig_bytes = _load_original_shipping_note()
                    if orig_bytes is None:
                        st.error("Không tìm thấy dữ liệu file gốc 'Shipping note - Lacoste-VA2.xlsx' để ghi đè.")
                    else:
                        with st.spinner("Đang ghi các ô đã duyệt và bảo toàn định dạng Excel..."):
                            approved_records = edited_cross_df.to_dict(orient="records")
                            new_bytes, apply_report = apply_updates_to_shipping_note(
                                original_bytes=orig_bytes,
                                approved_updates=approved_records,
                                target_sheet=" GCL detail",
                                return_report=True,
                            )
                        st.session_state.cross_fill_bytes = new_bytes
                        st.success(
                            f"🎉 Đã ghi **{apply_report.get('applied', 0)}** ô vào Excel "
                            f"({apply_report.get('skipped', 0)} mục bị bỏ qua)."
                        )
                        skipped_details = [
                            d for d in apply_report.get("details", [])
                            if d.get("reason")
                        ]
                        if skipped_details:
                            with st.expander("Xem các mục bị bỏ qua", expanded=False):
                                render_dataframe(pd.DataFrame(skipped_details), width="stretch")

                if st.session_state.cross_fill_bytes:
                    st.download_button(
                        label="📥 Tải File Shipping Note (Đã Điền Chéo)",
                        data=st.session_state.cross_fill_bytes,
                        file_name=(
                            "Shipping_note_Lacoste_VA2_CrossFill_"
                            f"{datetime.date.today().strftime('%Y%m%d_%H%M')}.xlsx"
                        ),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="download_cross_fill",
                    )

        # --- SUB-TAB 7.2: NHẮC VIỆC & SOẠN CÂU HỎI THEO PIC ---
        with st_sub2:
            st.markdown("##### 📋 Phân Nhóm Việc Tồn & Soạn Sẵn Tin Nhắn Feishu Cho Từng PIC")
            st.caption("Tự động rà soát các đơn hàng chưa có SO Number, thiếu kết quả kiểm, thiếu Green light để giục nhân sự phụ trách:")

            pending_data = filter_pending_questions(gcl_master)
            if not pending_data:
                st.success("✅ Tuyệt vời: Toàn bộ đơn hàng đều đã đầy đủ thông tin SO, Kiểm hàng và Green light!")
            else:
                sel_pic = st.selectbox("Chọn nhân sự phụ trách (PIC):", list(pending_data.keys()))
                pic_info = pending_data[sel_pic]

                col_p1, col_p2 = st.columns([1, 2])
                with col_p1:
                    st.metric(f"Số đơn còn thiếu của @{sel_pic}", f"{pic_info['count']} đơn")
                    st.write("📋 **Bảng chi tiết các đơn cần xử lý:**")
                    render_dataframe(pic_info["df"].head(10), width="stretch", height=240)

                with col_p2:
                    st.write("✉️ **Mẫu tin nhắn nhắc việc soạn sẵn (Copy dán vào nhóm Feishu):**")
                    st.code(pic_info["draft"], language="text")

        # --- SUB-TAB 7.3: BÓC TÁCH CHAT THÔNG MINH & GHI ĐÈ EXCEL ---
        with st_sub3:
            st.markdown("##### 🧠 Bóc Tách Chat Phi Cấu Trúc (Hybrid AI + Từ Điển Slang Xưởng May)")
            st.caption("Dán các đoạn tin nhắn trao đổi trong nhóm chat Feishu/Zalo vào khung bên dưới. Hệ thống tự động nhận diện tiếng lóng xưởng may (pass, tentac, vải chưa về, shortclose...) và mang theo ngữ cảnh đơn hàng:")

            chat_input = st.text_area(
                "Dán nội dung tin nhắn chat Feishu:",
                height=140,
                placeholder="Ví dụ:\nChất: Đơn 7304070A đã pass rồi nhé, SO là BX552022\nChất: còn mã 7304071 kiểm lại vì vải chưa về\nLine 5: shortclose nhé",
            )

            col_c1, col_c2 = st.columns([2, 1])
            with col_c1:
                gemini_key = st.text_input(
                    "Gemini API Key (Tùy chọn - để trống hệ thống sẽ dùng bộ luật Heuristic & Slang xưởng may offline 100%):",
                    type="password",
                )
            with col_c2:
                st.write("")
                st.write("")
                btn_parse_chat = st.button("🚀 Bóc Tách Tin Nhắn Ngay", type="primary", width="stretch")

            if btn_parse_chat and chat_input.strip():
                extracted_updates = parse_feishu_chat(
                    chat_text=chat_input,
                    anchors_dict=anchors_dict,
                    api_key=gemini_key if gemini_key.strip() else None,
                )
                st.session_state.extracted_updates = extracted_updates
                st.session_state.repaired_excel_bytes = None

            if "extracted_updates" in st.session_state and st.session_state.extracted_updates:
                st.markdown("##### 📋 Bảng Duyệt Cập Nhật Trước Khi Ghi Đè Vào Excel:")
                st.caption("Tích chọn [approved] để xác nhận ghi đè các dòng mong muốn vào file:")

                up_df = pd.DataFrame(st.session_state.extracted_updates)
                cols_to_show = ["approved", "anchor", "anchor_type", "field", "old_val", "new_val", "confidence", "raw_text"]
                valid_up_cols = [c for c in cols_to_show if c in up_df.columns]

                edited_up_df = st.data_editor(
                    up_df[valid_up_cols],
                    column_config={
                        "approved": st.column_config.CheckboxColumn("Duyệt", default=True),
                        "anchor": st.column_config.TextColumn("Mã Đơn / Khóa"),
                        "anchor_type": st.column_config.TextColumn("Loại"),
                        "field": st.column_config.TextColumn("Cột Sẽ Cập Nhật"),
                        "old_val": st.column_config.TextColumn("Giá Trị Cũ"),
                        "new_val": st.column_config.TextColumn("Giá Trị Mới"),
                        "confidence": st.column_config.NumberColumn("Độ Tin Cậy", format="%.2f"),
                        "raw_text": st.column_config.TextColumn("Tin Nhắn Gốc"),
                    },
                    hide_index=True,
                    width="stretch",
                )

                st.markdown("---")
                if st.button(
                    "💾 Ghi Đè Các Cập Nhật Đã Duyệt Vào Shipping Note",
                    type="primary",
                    key="btn_apply_chat_updates",
                ):
                    orig_bytes = _load_original_shipping_note()
                    if orig_bytes is None:
                        st.error("Không tìm thấy dữ liệu file gốc 'Shipping note - Lacoste-VA2.xlsx' để ghi đè.")
                    else:
                        with st.spinner("Đang vi phẫu file Excel, ghi đè giá trị mới và bảo toàn 100% định dạng..."):
                            approved_records = edited_up_df.to_dict(orient="records")
                            new_bytes, apply_report = apply_updates_to_shipping_note(
                                original_bytes=orig_bytes,
                                approved_updates=approved_records,
                                target_sheet=" GCL detail",
                                return_report=True,
                            )
                            st.session_state.repaired_excel_bytes = new_bytes
                            st.success(
                                f"🎉 Đã ghi **{apply_report.get('applied', 0)}** ô vào Excel "
                                f"({apply_report.get('skipped', 0)} mục bị bỏ qua)."
                            )
                            skipped_details = [
                                d for d in apply_report.get("details", [])
                                if d.get("reason")
                            ]
                            if skipped_details:
                                with st.expander("Xem các mục bị bỏ qua", expanded=False):
                                    render_dataframe(pd.DataFrame(skipped_details), width="stretch")

                if "repaired_excel_bytes" in st.session_state and st.session_state.repaired_excel_bytes:
                    st.download_button(
                        label="📥 Tải Về File 'Shipping note - Lacoste-VA2 (Đã Cập Nhật).xlsx'",
                        data=st.session_state.repaired_excel_bytes,
                        file_name=f"Shipping_note_Lacoste_VA2_Updated_{datetime.date.today().strftime('%Y%m%d_%H%M')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="download_chat_updates",
                    )

        # --- SUB-TAB 7.4: ASN CHƯA CẬP NHẬT ---
        with st_sub4:
            st.markdown("##### 🕵️ Rà Soát ASN Chưa Cập Nhật Thông Tin Trong Shipping Note")
            st.caption(
                "Bảng tổng hợp theo từng ASN (gộp mọi dòng color/size). Một trường được "
                "coi là đã cập nhật khi ASN có ít nhất một dòng mang giá trị; cột "
                "'Dòng còn trống' cho biết những dòng chưa được điền đồng đều."
            )

            if rows_without_asn_summary.get("total_rows", 0):
                st.info(
                    f"📭 Có **{rows_without_asn_summary['total_rows']:,}** dòng chưa có mã "
                    "ASN nên không xuất hiện trong bảng ASN bên dưới — xem Tab **7.5**."
                )

            available_fields = available_asn_update_fields(gcl_master)
            if not available_fields:
                st.warning(
                    "Không tìm thấy cột thông tin cần cập nhật trong sheet ' GCL detail'. "
                    "Vui lòng kiểm tra lại file Shipping note."
                )
            else:
                default_fields = [
                    f for f in DEFAULT_ASN_UPDATE_FIELDS if f in available_fields
                ]
                selected_fields = st.multiselect(
                    "Trường cần kiểm tra:",
                    options=available_fields,
                    default=default_fields,
                )

                if not selected_fields:
                    st.warning("Vui lòng chọn ít nhất một trường để kiểm tra.")
                else:
                    f_col1, f_col2 = st.columns(2)
                    with f_col1:
                        only_active = st.checkbox(
                            "Chỉ ASN chưa xuất (Exported ≠ Y)",
                            value=True,
                        )
                    with f_col2:
                        only_incomplete = st.checkbox(
                            "Chỉ hiện ASN chưa cập nhật đủ",
                            value=True,
                        )

                    status_df, _ = build_asn_update_status(
                        gcl_master, fields=selected_fields
                    )
                    scope = (
                        status_df[~status_df["exported"].astype(bool)]
                        if only_active
                        else status_df
                    )

                    total_scope = len(scope)
                    updated_scope = int((scope["missing_count"] == 0).sum())
                    incomplete_scope = int((scope["missing_count"] > 0).sum())
                    completion_rate = (
                        updated_scope / total_scope * 100 if total_scope else 0.0
                    )

                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("Tổng ASN đang xét", f"{total_scope:,}")
                    m2.metric("Đã cập nhật đủ", f"{updated_scope:,}")
                    m3.metric("Chưa cập nhật", f"{incomplete_scope:,}")
                    m4.metric("Tỷ lệ hoàn thành", f"{completion_rate:.1f}%")
                    if only_active:
                        st.caption(
                            f"Đã loại **{int(status_df['exported'].astype(bool).sum()):,}** "
                            "ASN đã xuất khỏi phạm vi kiểm tra."
                        )

                    globally_blank = [
                        label
                        for label in selected_fields
                        if total_scope
                        and int(scope[label].astype(str).str.strip().eq("").sum())
                        == total_scope
                    ]
                    if globally_blank:
                        st.warning(
                            "Các trường sau đang trống ở toàn bộ ASN trong phạm vi "
                            "kiểm tra: " + ", ".join(globally_blank) + ". "
                            "Hãy kiểm tra lại nguồn dữ liệu trước khi kết luận."
                        )

                    st.markdown("###### 📊 Tổng Hợp Theo Trường")
                    field_rows = []
                    for label in selected_fields:
                        missing_n = int(
                            scope[label].astype(str).str.strip().eq("").sum()
                        )
                        field_rows.append({
                            "Trường": label,
                            "ASN còn thiếu": missing_n,
                            "Tỷ lệ thiếu": (
                                f"{missing_n / total_scope * 100:.1f}%"
                                if total_scope else "0.0%"
                            ),
                        })
                    render_dataframe(
                        pd.DataFrame(field_rows),
                        width="stretch",
                        hide_index=True,
                    )

                    view = scope.copy()
                    if only_incomplete:
                        view = view[view["missing_count"] > 0]

                    st.markdown("###### 🔎 Bộ Lọc Danh Sách")
                    lc1, lc2, lc3 = st.columns([1, 1, 2])
                    with lc1:
                        pic_values = sorted({
                            str(v).strip()
                            for v in scope["pic"].tolist()
                            if str(v).strip()
                        })
                        sel_pic = st.selectbox(
                            "PIC:",
                            options=["Tất cả"] + pic_values,
                            key="asn_update_pic",
                        )
                    with lc2:
                        sel_missing = st.selectbox(
                            "Đang thiếu trường:",
                            options=["Tất cả trường"] + selected_fields,
                        )
                    with lc3:
                        search_text = st.text_input(
                            "Tìm ASN / PO / Style / Line:",
                            placeholder="Nhập mã cần tìm...",
                        )

                    if sel_pic != "Tất cả":
                        view = view[
                            view["pic"].astype(str).str.strip() == sel_pic
                        ]
                    if sel_missing != "Tất cả trường":
                        view = view[
                            view[sel_missing].astype(str).str.strip().eq("")
                        ]
                    if search_text.strip():
                        needle = search_text.strip().lower()
                        search_mask = pd.Series(False, index=view.index)
                        for search_col in ("asn", "po", "style", "line"):
                            search_mask |= (
                                view[search_col]
                                .astype(str)
                                .str.lower()
                                .str.contains(needle, regex=False, na=False)
                            )
                        view = view[search_mask]

                    st.caption(
                        f"Hiển thị **{len(view):,}** / **{len(scope):,}** ASN trong "
                        "phạm vi kiểm tra. Bảng phản ánh file Shipping note đang "
                        "upload; sau khi ghi đè ở 7.1/7.3, hãy tải file mới và "
                        "upload lại để cập nhật trạng thái."
                    )

                    if view.empty:
                        st.info("Không có ASN nào khớp bộ lọc hiện tại.")
                    else:
                        display_cols = [
                            "asn", "po", "style", "line", "pic", "rows",
                            *selected_fields,
                            "missing_fields", "blank_row_details",
                            "exported", "status",
                        ]
                        view_display = view[display_cols].rename(columns={
                            "asn": "ASN",
                            "po": "PO#",
                            "style": "Style",
                            "line": "Line",
                            "pic": "PIC",
                            "rows": "Số dòng",
                            "missing_fields": "Trường còn thiếu",
                            "blank_row_details": "Dòng còn trống",
                            "exported": "Đã xuất",
                            "status": "Trạng thái",
                        })
                        view_display["Đã xuất"] = view_display["Đã xuất"].map(
                            lambda x: "Y" if bool(x) else ""
                        )
                        render_dataframe(
                            view_display,
                            width="stretch",
                            height=460,
                            hide_index=True,
                        )

                        csv_bytes = view_display.to_csv(
                            index=False
                        ).encode("utf-8-sig")
                        st.download_button(
                            label="📥 Tải Danh Sách Đang Lọc (CSV)",
                            data=csv_bytes,
                            file_name=(
                                "ASN_Chua_Cap_Nhat_"
                                f"{datetime.date.today().strftime('%Y%m%d_%H%M')}.csv"
                            ),
                            mime="text/csv",
                        )

        # --- SUB-TAB 7.5: DÒNG CHƯA CÓ MÃ ASN ---
        with st_sub5:
            st.markdown("##### 📭 Các Dòng Chưa Có Mã ASN Trong Shipping Note")
            st.caption(
                "Các dòng hàng có Line/Style/PO/Color/số lượng nhưng ô ASN còn trống. "
                "Những dòng này bị loại khỏi kiểm tra cấp ASN, điền chéo và đối chiếu "
                "chứng từ. Dùng cột 'Dòng dữ liệu', 'No', PO hoặc Line để tìm lại "
                "trong file Excel."
            )

            if rows_without_asn_df.empty:
                st.success(
                    "✅ Không phát hiện dòng nào chưa có mã ASN trong Shipping note."
                )
            else:
                qty_sum = rows_without_asn_summary.get("qty_sum", 0.0)
                ctn_sum = rows_without_asn_summary.get("ctn_sum", 0.0)
                cbm_sum = rows_without_asn_summary.get("cbm_sum", 0.0)
                kg_sum = rows_without_asn_summary.get("kg_sum", 0.0)

                s1, s2, s3, s4 = st.columns(4)
                s1.metric(
                    "Số dòng chưa ASN",
                    f"{rows_without_asn_summary.get('total_rows', 0):,}",
                )
                s2.metric(
                    "Số PO liên quan",
                    f"{rows_without_asn_summary.get('po_count', 0):,}",
                )
                s3.metric("Tổng Order qty", f"{qty_sum:,.0f}")
                s4.metric("Tổng CTN", f"{ctn_sum:,.1f}")
                st.caption(
                    f"Tổng CBM: **{cbm_sum:,.2f}** · Tổng GW: **{kg_sum:,.1f} kg** · "
                    f"Số Line: **{rows_without_asn_summary.get('line_count', 0):,}** · "
                    f"Số Style: **{rows_without_asn_summary.get('style_count', 0):,}**"
                )

                st.markdown("###### 👥 Tổng Hợp Theo PIC")
                by_pic = rows_without_asn_summary.get("by_pic", {})
                if by_pic:
                    pic_rows = [
                        {
                            "PIC": pic,
                            "Số dòng": info.get("rows", 0),
                            "Order qty": info.get("qty", 0.0),
                            "CTN": info.get("ctns", 0.0),
                            "CBM": info.get("cbm", 0.0),
                            "GW (kg)": info.get("kgs", 0.0),
                        }
                        for pic, info in by_pic.items()
                    ]
                    render_dataframe(
                        pd.DataFrame(pic_rows),
                        width="stretch",
                        hide_index=True,
                    )

                st.markdown("###### 🔎 Bộ Lọc Danh Sách")
                lc1, lc2 = st.columns([1, 2])
                with lc1:
                    pic_values = []
                    if "PIC" in rows_without_asn_df.columns:
                        pic_values = sorted({
                            str(v).strip()
                            for v in rows_without_asn_df["PIC"].tolist()
                            if str(v).strip()
                        })
                    sel_pic = st.selectbox(
                        "PIC:",
                        options=["Tất cả"] + pic_values,
                        key="missing_asn_pic",
                    )
                with lc2:
                    search_text = st.text_input(
                        "Tìm PO / Line / Style / MPS / Color / SO:",
                        placeholder="Nhập mã cần tìm...",
                    )

                view = rows_without_asn_df.copy()
                if sel_pic != "Tất cả" and "PIC" in view.columns:
                    view = view[
                        view["PIC"].astype(str).str.strip() == sel_pic
                    ]
                if search_text.strip():
                    needle = search_text.strip().lower()
                    search_mask = pd.Series(False, index=view.index)
                    for search_col in (
                        "Buyer PO#", "Line", "STYLE", "MPS#", "Color", "SONumber",
                    ):
                        if search_col in view.columns:
                            search_mask |= (
                                view[search_col]
                                .astype(str)
                                .str.lower()
                                .str.contains(needle, regex=False, na=False)
                            )
                    view = view[search_mask]

                st.caption(
                    f"Hiển thị **{len(view):,}** / "
                    f"**{len(rows_without_asn_df):,}** dòng."
                )
                if view.empty:
                    st.info("Không có dòng nào khớp bộ lọc hiện tại.")
                else:
                    display = view.rename(columns={
                        "data_row": "Dòng dữ liệu",
                        "STYLE": "Style",
                        "Buyer PO#": "PO#",
                        "ctns": "CTN",
                        "kgs": "GW (kg)",
                        "SONumber": "SO Number",
                        "HỆ thống book": "Hệ thống book",
                    })
                    render_dataframe(
                        display,
                        width="stretch",
                        height=460,
                        hide_index=True,
                    )
                    csv_bytes = display.to_csv(
                        index=False
                    ).encode("utf-8-sig")
                    st.download_button(
                        label="📥 Tải Danh Sách Dòng Chưa ASN (CSV)",
                        data=csv_bytes,
                        file_name=(
                            "Dong_Chua_Co_ASN_"
                            f"{datetime.date.today().strftime('%Y%m%d_%H%M')}.csv"
                        ),
                        mime="text/csv",
                    )
