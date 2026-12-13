# 🐊 LACOSTE VA2 – TÀI LIỆU HƯỚNG DẪN SỬ DỤNG & VẬN HÀNH HỆ THỐNG
**Hệ thống Tự động hóa Đối chiếu Chứng từ, Quản trị Logistics & Đồng bộ Feishu**  
*Nhà máy may Lacoste VA2 – Artiverse Apparel Co., Ltd*

> **Phiên bản cập nhật: 02/11/2026.** Bản gốc trước khi nâng cấp được sao lưu tại
> `backup_20261102_200100/`. Xem thêm `CHANGELOG.md` để biết chi tiết các lỗi đã sửa.

---

## 📌 MỤC LỤC
1. [Giới Thiệu Tổng Quan](#1-giới-thiệu-tổng-quan)
2. [Cấu Trúc Tệp Tin & Kiến Trúc Module](#2-cấu-trúc-tệp-tin--kiến-trúc-module)
3. [Hướng Dẫn Khởi Chạy Ứng Dụng](#3-hướng-dẫn-khởi-chạy-ứng-dụng)
4. [Hướng Dẫn Chi Tiết Từng Tab Nghiệp Vụ](#4-hướng-dẫn-chi-tiết-từng-tab-nghiệp-vụ)
   - [Sidebar: Tải File & Quét Thư Mục Tự Động](#sidebar-tải-file--quét-thư-mục-tự-động)
   - [Tab 1: Hàng Xuất Hôm Nay & Đo Tải (Load Meter)](#tab-1-hàng-xuất-hôm-nay--đo-tải-load-meter)
   - [Tab 2: Đối Chiếu Chứng Từ Đa Chiều (5 Nguồn)](#tab-2-đối-chiếu-chứng-từ-đa-chiều-5-nguồn)
   - [Tab 3: Radar Tuân Thủ & Tiến Độ SLA](#tab-3-radar-tuân-thủ--tiến-độ-sla)
   - [Tab 4: Tra Cứu Market & Soạn Email Shipping Advice](#tab-4-tra-cứu-market--soạn-email-shipping-advice)
   - [Tab 5: Điền Form Trucksheet & VGM (Template Injection)](#tab-5-điền-form-trucksheet--vgm-template-injection)
   - [Tab 6: Xuất Siêu Báo Cáo Excel (1-Click Master Export)](#tab-6-xuất-siêu-báo-cáo-excel-1-click-master-export)
   - [Tab 7: Feishu Smart Updater & AI Cross-Sync](#tab-7-feishu-smart-updater--ai-cross-sync)
5. [Cơ Chế Kỹ Thuật Độc Quyền & Chống Crash](#5-cơ-chế-kỹ-thuật-độc-quyền--chống-crash)
6. [Hướng Dẫn Kiểm Thử & Chẩn Đoán Lỗi](#6-hướng-dẫn-kiểm-thử--chẩn-đoán-lỗi)

---

## 1. GIỚI THIỆU TỔNG QUAN

Hệ thống **VA2 Logistics Hub** được thiết kế riêng cho bộ phận Logistics / Xuất nhập khẩu quản lý các lô hàng may mặc thương hiệu **Lacoste** tại nhà máy **VA2** (thuộc Artiverse Apparel Co., Ltd). 

### Bài toán giải quyết:
- **Xử lý lượng lớn file Excel phức tạp**: File gộp hàng nghìn dòng, sheet bị lỗi stylesheet XML (`styles.xml`), tên sheet thừa khoảng trắng, cấu trúc bảng xếp dọc lặp đi lặp lại.
- **Tự động đối chiếu chéo 5 nguồn chứng từ**:
  1. `HÀNG LC CHỜ XUẤT...xlsx` (Kế hoạch xuất kho nội bộ)
  2. `Book gop-Lacoste-VA2...xlsx` hoặc `Shipping note - Lacoste-VA2.xlsx` (Dữ liệu tổng thể từ khách hàng)
  3. `LC SS27 WIP VA2...xlsx` (Tiến độ may chuyền xưởng sản xuất)
  4. `SI LC-...xls` & `Packing List` (Chỉ dẫn vận chuyển & chi tiết đóng thùng)
  5. `Trucksheet...xlsx` & `VGM_Form...xlsx` (Biên bản xếp xe & phiếu cân cảng quốc tế)
- **Đồng bộ hai chiều với Feishu/Zalo**:
  - Bóc tách tiếng lóng xưởng may (`pass`, `tentac`, `vải chưa về`, `shortclose`, `đủ hàng`...).
  - Kế thừa ngữ cảnh (Context Carry-Over).
  - Tự động điền chéo (Auto Cross-fill) và sinh mẫu nhắc việc theo từng PIC (`Chất`, `Nhâm`, `Hiền`).
  - Rà soát nhanh **ASN nào còn thiếu thông tin cập nhật** trong Shipping note (Tab 7.4).
  - Vi phẫu file Excel gốc để ghi đè cập nhật mà không làm hỏng màu sắc, font chữ và công thức.

---

## 2. CẤU TRÚC TỆP TIN & KIẾN TRÚC MODULE

Toàn bộ dự án được thiết kế theo mô hình Modular Clean Architecture:

| Tên Tệp | Vai Trò & Chức Năng Chính |
| :--- | :--- |
| **`app.py`** | Giao diện Web nội bộ đa tab bằng Streamlit (7 Tabs). Xử lý state, bộ lọc đa chiều, giao diện duyệt cập nhật. |
| **`file_router.py`** | Bộ định tuyến file thông minh (Smart File Router): Tự loại bỏ file tạm `~$`, lọc trùng qua mã hash MD5 và đuôi `(1)`, phân loại 5 nhóm nghiệp vụ. Cung cấp class `LocalFileWrapper`. |
| **`parsers.py`** | 7 Parser Classes: `HangChoXuatParser`, `BookGopParser`, `WIPParser`, `SIPackingListParser`, `TrucksheetParser`, `VGMParser`, `MarketDictParser`. Hỗ trợ cấu trúc 2 tầng header, tự động loại bỏ sheet trùng lặp `update`. |
| **`validators.py`** | Động cơ đối chiếu đa nguồn (`reconcile_documents`): Pre-aggregation bằng `groupby(_asn)`, dung sai chính xác (`CTN/PCS: 0`, `CBM: 0.02`, `GW/NW: 0.5`), kiểm soát VGM cấp độ Booking No, cảnh báo tuân thủ SLA Booking & COO. Báo cáo thiếu chứng từ chỉ tính trên ASN thuộc phạm vi vận hành (`in_scope`). |
| **`exporters.py`** | Bộ xuất báo cáo `openpyxl`: Tạo `Master_Logistics_Report_VA2.xlsx` gồm sheet tổng quan `0_Tong_Quan`, 5 sheet nghiệp vụ và `6_Thieu_Chung_Tu`; tự bật AutoFilter, freeze header và thiết lập in ngang. Hỗ trợ tiêm dữ liệu trực tiếp vào template gốc (`inject_trucksheet_template`, `inject_vgm_template`). |
| **`feishu_sync.py`** | Module 7: Trích xuất anchors (`ASN`, `PO#`, `MPS#`, `Line`), tự động điền chéo, sinh tin nhắn nhắc việc theo PIC, bóc tách chat Hybrid (Gemini AI + Slang Heuristics), vi phẫu ghi đè Excel. |
| **`utils.py`** | Tiện ích dùng chung: Triple-fallback đọc file Excel, sửa vi phẫu `styles.xml` (`textRotation > 180`), chuyển đổi ngày Excel Serial (`40000..55000`), regex bóc tách cột `NOTED` (tài xế, biển số, CCCD, ghép xe), `make_unique_columns()`. |
| **`requirements.txt`** | Danh sách thư viện phụ thuộc (`streamlit`, `pandas`, `openpyxl`, `python-calamine`, `xlrd`, `pyarrow`). |
| **`tests/`** | Bộ test hồi quy bằng `unittest` cho utils, file router, parser, Feishu sync, validators và exporters. Không đọc/ghi file nghiệp vụ thật. |

---

## 3. HƯỚNG DẪN KHỞI CHẠY ỨNG DỤNG

### Bước 1: Mở Terminal / PowerShell
Di chuyển vào thư mục dự án `d:\Antigravity pj\excel`:
```powershell
cd "d:\Antigravity pj\excel"
```

### Bước 2: Kích hoạt môi trường Python Conda
```powershell
C:\Users\baom8\miniconda3\envs\bao\python.exe -m streamlit run app.py
```
*(Hoặc gõ `streamlit run app.py` nếu môi trường Conda đã được kích hoạt sẵn).*

Ứng dụng sẽ tự động mở trên trình duyệt tại địa chỉ: `http://localhost:8501`.

---

## 4. HƯỚNG DẪN CHI TIẾT TỪNG TAB NGHIỆP VỤ

### Sidebar: Tải File & Quét Thư Mục Tự Động
- **Cách 1 (Khuyên dùng)**: Nhập đường dẫn thư mục vào ô text box (mặc định là `.` - thư mục hiện tại) và bấm nút **"🔄 Quét Thư Mục Tự Động"**. Hệ thống sẽ tự động tìm thấy các file nghiệp vụ mà không cần kéo thả thủ công.
- **Cách 2**: Kéo thả đồng thời các file `.xlsx` và `.xls` vào khung upload.
- **Chống trùng thông minh**: File trùng nội dung (MD5) dù đặt tên khác nhau, file có hậu tố `(1)`, file tạm `~$` và file không phải Excel đều được tự động lọc/bỏ qua.
- **Logo offline-safe**: Nếu thư mục có `logo.png`/`logo.jpg` (hoặc trong `assets/`), hệ thống dùng logo nội bộ; nếu không sẽ hiển thị wordmark Lacoste bằng HTML, không phụ thuộc Internet.
- Bấm nút **"🚀 Bắt Đầu Xử Lý Toàn Diện"**: Hệ thống sẽ bóc tách dữ liệu 5 nhóm file, chạy kiểm tra đối chiếu và tải dữ liệu lên 7 Tabs. Khi xử lý lại bộ file mới, các kết quả điền chéo/chat của lần trước được tự động xóa để tránh áp dụng nhầm.

---

### Tab 1: Hàng Xuất Hôm Nay & Đo Tải (Load Meter)
- **Bộ lọc tương tác**: Lọc theo Tuyến xuất (Sheet), Biển số xe, PO#, ASN, Style#.
- **Thanh đo tải trọng (Load Meter)**:
  - Tự động cộng tổng `CTN`, `PCS`, `GW_KG`, `NW_KG`, `CBM`.
  - Tự động gợi ý loại xe phù hợp theo thứ tự nhỏ → lớn: `Xe 1.5T`, `Xe 3.5T`, `Xe 5T`, `Xe 8T`, `Xe 15T`, `20'DC`, `40'DC`, `40'HC`.
  - Cảnh báo khi thể tích hoặc trọng lượng vượt ngưỡng an toàn (mức sử dụng **>95%**).
  - Nếu vượt quá 40'HC, hệ thống báo quá tải và **gợi ý số chuyến cần chia** thay vì chỉ báo lỗi.
- **Bảng danh sách xe & tài xế xuất kho**: Thống kê tài xế, SĐT, số CCCD, cửa xuất, trọng tải xe.
- **Khung tin nhắn điều phối xe (Zalo/Feishu)**:
  - Hiển thị mẫu tin nhắn đã định dạng sẵn trong ô code block.
  - Bấm biểu tượng Copy ở góc trên bên phải để dán ngay cho Đội Bảo vệ & Tổ bốc xếp.

---

### Tab 2: Đối Chiếu Chứng Từ Đa Chiều (5 Nguồn)
- **Thống kê tổng quan**: Tổng mã ASN quét được, **ASN trong phạm vi vận hành (`in_scope`)**, Khớp hoàn toàn (OK), Lệch số liệu (Mismatch), Thiếu chứng từ.
  - `in_scope` = ASN có ít nhất một nguồn vận chuyển (Hàng chờ xuất / SI-Packing List / Trucksheet / VGM). ASN lịch sử chỉ nằm trong Book gộp được thống kê riêng ở dòng chú thích, không làm nhiễu cảnh báo thiếu chứng từ.
  - Nếu quá trình đối chiếu gặp lỗi, Tab 2 hiển thị rõ nội dung lỗi thay vì trả bảng rỗng im lặng.
- **Bộ lọc bảng sai lệch**: Lọc theo trường (`CTN`, `PCS`, `CBM`, `GW`, `NW`, `Plate`, `VGM_*`) và tìm nhanh theo ASN / PO / Booking.
- **Bảng chi tiết sai lệch**:
  - So sánh chi tiết từng trường: `CTN` (dung sai 0), `PCS` (dung sai 0), `CBM` (dung sai 0.02), `GW` (dung sai 0.5), `NW` (dung sai 0.5), `Plate` (Biển số xe).
  - Cột `delta` hiển thị độ chênh lệch để dễ truy cứu.
- **Ma trận thiếu chứng từ**: Chỉ hiển thị ASN `in_scope` còn thiếu ít nhất 1 trong 5 chứng từ; có thể bỏ tích "Chỉ hiển thị ASN còn thiếu" để xem toàn bộ ASN vận hành.

---

### Tab 3: Radar Tuân Thủ & Tiến Độ SLA
- **Phân loại cảnh báo**: `CRITICAL` (Nghiêm trọng), `WARNING` (Cần lưu ý), `INFO` (Theo dõi).
- **Quy tắc kiểm soát**:
  - `Booking SLA`: Cảnh báo các lô hàng chưa book trước ngày xuất xưởng 14 ngày.
  - `Green Light`: Chỉ xét các đơn **sắp xuất** trong cửa sổ cấu hình (mặc định 3 ngày quá khứ → 14 ngày tới) và **bỏ qua đơn đã xuất** (`Exported = Y`), tránh tạo hàng nghìn cảnh báo giả.
  - `CO / REX / EUR1`: Nhắc nhở xin chứng nhận xuất xứ cho các thị trường ưu đãi thuế trong cửa sổ 60 ngày.
  - `GADUK`: Kiểm tra các lô hàng chuyển giao nội bộ qua kho GADUK.
  - Cảnh báo được khử trùng lặp theo ASN + nhóm và giới hạn số lượng hiển thị (mặc định 500) để UI không bị treo.
- **Bảng tiến độ may xưởng**: Theo dõi tiến độ hoàn thành WIP theo tuần của chuyền may Lacoste VA2.

---

### Tab 4: Tra Cứu Market & Soạn Email Shipping Advice
- **Tra cứu thị trường**: Chọn Destination/POD để xem Forwarder được chỉ định và quy tắc đóng gói.
- **Soạn Email tự động**:
  - Chọn mã ASN muốn thông báo.
  - Hệ thống tự động điền tiêu đề chuẩn: `[VA2 SHIPPING ADVICE] LACOSTE - ASN: ... - PO#: ...`
  - Soạn sẵn toàn bộ nội dung email tiếng Anh/Việt chuyên nghiệp kèm thông số kiện, chiếc, số khối, trọng lượng, biển số xe.
  - Chỉ cần bấm copy và paste vào Microsoft Outlook / Gmail.

---

### Tab 5: Điền Form Trucksheet & VGM (Template Injection)
Hỗ trợ 2 chế độ xuất form:
1. **✨ Mẫu Chuẩn Doanh Nghiệp (Standard Corporate Form)**: Tạo bảng biểu mới đẹp mắt, căn lề và định dạng số chuẩn xác.
2. **🎯 Tiêm Vào Template Gốc Nhà Máy (Original Template Injection)**:
   - Nạp trực tiếp file `Trucksheet_70490020809308.xlsx` hoặc `VGM_Form_LCL_VN_70490020809308.xlsx`.
   - Giữ nguyên 100% tiêu đề, logo, phần cam kết pháp lý SOLAS và chữ ký của nhà máy.
   - Điền chính xác: Tên nhà máy (`B4`), Biển số xe (`B9`), Số Seal (`G9`, `G10`), chi tiết hàng hóa từ dòng 14.
- **Thông tin chuyến xe có thể chỉnh sửa trước khi xuất**:
  - Số Booking, Biển số xe, danh sách Số Seal (cách nhau bởi dấu phẩy/chấm phẩy), Tare weight (kg) và thông tin Vendor/Consignee.
  - Hệ thống tự ưu tiên lấy Booking/Seal/Biển số từ Trucksheet đã upload nếu khớp biển số với Hàng Chờ Xuất; người dùng vẫn có thể sửa tay.
  - VGM được tính minh bạch: `VGM = Tổng GW + Tare weight`, có cảnh báo nếu VGM nhỏ hơn GW.
- Tải về bằng nút **"⬇️ Tải Trucksheet"** / **"⬇️ Tải VGM Form SOLAS"**.

---

### Tab 6: Xuất Siêu Báo Cáo Excel (1-Click Master Export)
- Sheet `0_Tong_Quan` **luôn được tạo tự động**, tóm tắt thời điểm xuất, số dòng/ASN, tổng CTN/PCS/GW/CBM, số điểm sai lệch và số dòng từng bảng.
- Tùy chọn tích chọn các sheet nghiệp vụ:
  1. `1_Master_Cho_Xuat`: Toàn bộ dữ liệu hàng chờ xuất kèm 7 cột tài xế bóc tách từ `NOTED`.
  2. `2_Danh_Sach_Xe_Tai_Xe`: Danh sách điều phối phương tiện trong ngày.
  3. `3_Canh_Bao_Sai_Lech`: Báo cáo đối chiếu sai lệch 5 nguồn chứng từ.
  4. `4_Theo_Doi_Booking_CO`: Bảng theo dõi tiến độ Booking & C/O.
  5. `5_Tong_Hop_WIP_OTD`: Báo cáo tỷ lệ đúng hạn sản xuất OTD.
  6. `6_Thieu_Chung_Tu`: Ma trận ASN `in_scope` còn thiếu chứng từ (ô `has_* = FALSE` được tô đỏ).
- Mỗi sheet có **AutoFilter**, khóa dòng tiêu đề (freeze panes), in ngang vừa khổ và độ rộng cột tự động.
- Bấm **"🚀 Tạo Báo Cáo Excel Master Ngay"** $\rightarrow$ Tải file `Master_Logistics_Report_VA2_YYYYMMDD.xlsx`.

---

### Tab 7: Feishu Smart Updater & AI Cross-Sync
Tab đặc biệt kết nối trực tiếp với luồng trao đổi hàng ngày:
- **Sub-tab 7.1 (Auto Cross-Fill)**: Bấm nút **"🔍 Quét & Tìm Dữ Liệu Có Thể Điền Chéo"** để tự động map `SO Number` từ Hàng Chờ Xuất, `Cargo loading date` từ CRD và `Booking No` từ Trucksheet/SI vào `Shipping note`.
  - Bảng duyệt hiển thị rõ nguồn dữ liệu, số dòng ASN bị ảnh hưởng và độ tin cậy; bỏ tích `[Duyệt]` nếu không muốn áp dụng.
  - Bấm **"💾 Ghi Các Đề Xuất Đã Duyệt Vào Shipping Note"** để ghi vào Excel và tải file `Shipping_note_Lacoste_VA2_CrossFill_...xlsx`.
  - Một ASN thường trải trên nhiều dòng color/size: hệ thống cập nhật **tất cả các dòng** thuộc ASN đó và báo lại số ô đã ghi.
- **Sub-tab 7.2 (Nhắc Việc Theo PIC)**:
  - Chọn nhân sự (`Chất`, `Nhâm`, `Hiền`).
  - Hệ thống thống kê số đơn còn thiếu và hiển thị bảng chi tiết.
  - Khung code hiển thị tin nhắn định dạng sẵn: `@Chất ơi, nhờ bạn kiểm tra và update giúp các đơn hàng sau...` $\rightarrow$ Copy dán thẳng vào nhóm chat Feishu.
- **Sub-tab 7.3 (Bóc Tách Chat Thông Minh)**:
  - Dán đoạn chat từ nhóm Feishu vào ô văn bản.
  - Nhập Gemini API Key (tùy chọn) hoặc để trống để chạy chế độ Heuristic Slang xưởng may offline 100%.
  - Bấm **"🚀 Bóc Tách Tin Nhắn Ngay"**: Hệ thống tự động phân tích:
    - `"pass"` $\rightarrow$ Cột `Inspection result` = `"Pass"`
    - `"tentac"` $\rightarrow$ Cột `Inspection result` = `"Tentac"`
    - `"vải chưa về"` $\rightarrow$ Cột `REASON` = `"Vải chưa về"`
    - `"shortclose"` $\rightarrow$ Cột `Note` = `"Short close"`
    - `"đủ hàng"` $\rightarrow$ Cột `Note` = `"Đủ hàng"`
    - `"BX552022"` $\rightarrow$ Cột `SONumber`
  - Bảng tương tác `st.data_editor` cho phép người dùng kiểm tra, chỉnh sửa hoặc bỏ chọn ô `[Duyệt]`.
  - Bấm **"💾 Ghi Đè Các Cập Nhật Đã Duyệt Vào Shipping Note"** $\rightarrow$ Hệ thống áp dụng vi phẫu XML, cập nhật **mọi dòng cùng ASN**, báo số ô đã ghi/bỏ qua và sinh nút tải file đã cập nhật `Shipping_note_Lacoste_VA2_Updated.xlsx`.
- **Sub-tab 7.4 (ASN Chưa Cập Nhật)**:
  - Tổng hợp theo **cấp ASN** (gộp mọi dòng color/size) để tránh một ASN bị đếm lặp.
  - Mặc định kiểm tra 4 trường vận hành: `SONumber`, `Cargo loading date`, `NOTE - HBL`, `Inspection result`.
  - Có thể chọn thêm `HỆ thống book`, `Green light`, `ETD`, `Booking date`. Lưu ý `Green light`/`ETD` thường trống toàn bộ trong dữ liệu thật; hệ thống sẽ cảnh báo nếu chọn phải cột trống 100%.
  - Một trường được coi là **đã cập nhật** khi ASN có ít nhất một dòng mang giá trị. Cột `Dòng còn trống` hiển thị ví dụ `Inspection result: 18/21 dòng` để biết dữ liệu chưa được điền đồng đều.
  - Bộ lọc: chỉ ASN chưa xuất (`Exported ≠ Y`), chỉ ASN còn thiếu, theo PIC, theo trường đang thiếu và tìm kiếm ASN/PO/Style/Line.
  - Bảng tổng hợp theo trường giúp thấy ngay trường nào đang bị bỏ trống nhiều nhất.
  - Bấm **"📥 Tải Danh Sách Đang Lọc (CSV)"** để xuất danh sách ASN cần xử lý (mở trực tiếp bằng Excel, giữ đúng tiếng Việt).
  - Bảng phản ánh file Shipping note **đang upload**. Sau khi ghi đè ở 7.1/7.3, hãy tải file mới và upload lại để trạng thái được cập nhật.
- **Sub-tab 7.5 (Dòng Chưa Có Mã ASN)**:
  - Liệt kê **từng dòng hàng** trong sheet ` GCL detail` đang để trống ô `ASN` (ô trắng, khoảng trắng, `nan`, `-`, `N/A`).
  - Đây là các dòng có Line/Style/MPS#/PO/Color/số lượng nhưng chưa được gán mã ASN, nên bị loại khỏi kiểm tra cấp ASN, điền chéo và đối chiếu chứng từ. Tab 7.4 sẽ hiển thị thông báo dẫn sang 7.5 nếu file có dòng trống ASN.
  - Thẻ số liệu: số dòng chưa ASN, số PO liên quan, tổng Order qty, tổng CTN; dòng phụ hiển thị CBM, GW, số Line và số Style.
  - Bảng tổng hợp theo PIC (số dòng, Order qty, CTN, CBM, GW) để phân công xử lý.
  - Bộ lọc theo PIC và tìm kiếm PO/Line/Style/MPS#/Color/SO.
  - Bảng chi tiết giữ đúng thứ tự dòng trong sheet. Cột `Dòng dữ liệu` là thứ tự dòng dữ liệu đã parse (1-based), **không phải số dòng Excel tuyệt đối**; dùng `No`, PO hoặc Line để đối chiếu với file gốc.
  - Bấm **"📥 Tải Danh Sách Dòng Chưa ASN (CSV)"** để xuất danh sách đang lọc (UTF-8-SIG, mở trực tiếp bằng Excel).
  - Ví dụ với file Shipping note hiện tại: **860 dòng** thuộc **307 PO**, tổng **594.806 pcs** / **12.383,5 CTN**.

---

## 5. CƠ CHẾ KỸ THUẬT ĐỘC QUYỀN & CHỐNG CRASH

1. **Sửa vi phẫu XML Stylesheet (Surgical Styles Repair)**:
   - Các file `Book gop` và `Shipping note` chứa thuộc tính lỗi `textRotation="247"` (hoặc bất kỳ giá trị ngoài miền `0..180`). Khi đọc bằng `openpyxl`, thư viện này sẽ crash.
   - Nếu thay thế bằng file rỗng thì sẽ bị lỗi `IndexError: list index out of range` do các cell vẫn tham chiếu `s="123"`.
   - **Giải pháp**: Cơ chế vi phẫu trong `_repair_xlsx_styles()` mở file như ZIP, dùng Regex sửa **mọi** `textRotation` ngoài miền hợp lệ (kể cả giá trị âm, có khoảng trắng/dấu nháy) về `0` ngay trong `xl/styles.xml` rồi mới đưa vào `openpyxl`. Kết quả: File đọc/ghi thành công 100%, bảo toàn toàn bộ màu sắc, phông chữ và công thức gốc.
2. **Chống nhân đôi dữ liệu Book gộp**:
   - Khi upload đồng thời `Shipping note` và `Book gop`, parser chỉ dùng `Shipping note` (bản mới nhất) và cảnh báo rõ các file Book gop bị bỏ qua.
   - Chỉ loại bỏ dòng footer rỗng hoàn toàn và dòng trùng khít 100%; không gộp nhầm các dòng split color/size.
3. **Chống lỗi PyArrow Duplicate Columns**:
   - Tự động gọi `make_unique_columns()` trước khi đưa DataFrame lên Streamlit, tự động gắn hậu tố `_1`, `_2` nếu gặp tên cột trùng lặp.
4. **Chống lỗi PyArrow ArrowTypeError trên cột Object hỗn hợp**:
   - Hàm `render_dataframe()` tự động chuẩn hóa mọi giá trị trong cột kiểu `object` thành chuỗi ký tự (`str`), ngăn chặn hoàn toàn lỗi crash khi một cột vừa chứa số nguyên (`int`), vừa chứa chuỗi (`str`).
5. **Lọc sạch 100% UserWarning của openpyxl**:
   - Sử dụng `warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")` loại bỏ các thông báo không cần thiết về header trang in, conditional formatting hay ngày tháng ngoài giới hạn.

---

## 6. HƯỚNG DẪN KIỂM THỬ & CHẨN ĐOÁN LỖI

### 6.1. Chạy bộ test hồi quy (không cần trình duyệt)
```powershell
cd "d:\Antigravity pj\excel"
$env:PYTHONIOENCODING="utf-8"
C:\Users\baom8\miniconda3\envs\bao\python.exe -m unittest discover -s tests -v
```
Bộ test chỉ dùng dữ liệu tổng hợp trong bộ nhớ, **không đọc/ghi file Excel nghiệp vụ thật**. Kỳ vọng: toàn bộ test `OK`.

### 6.2. Smoke test cú pháp toàn bộ module
```powershell
$env:PYTHONIOENCODING="utf-8"
C:\Users\baom8\miniconda3\envs\bao\python.exe -m py_compile app.py parsers.py validators.py feishu_sync.py exporters.py utils.py file_router.py
if ($LASTEXITCODE -eq 0) { "✅ Tất cả module compile thành công" }
```

### 6.3. Kiểm tra bóc tách & đối chiếu trên file thật
```powershell
$env:PYTHONIOENCODING="utf-8"
C:\Users\baom8\miniconda3\envs\bao\python.exe -c "
import glob
from file_router import LocalFileWrapper, route_files
from parsers import HangChoXuatParser, BookGopParser
from validators import reconcile_documents

files = [LocalFileWrapper(p) for p in glob.glob('*.xlsx') + glob.glob('*.xls')]
route = route_files(files)
hcx, _ = HangChoXuatParser().parse(route.group1)
bg, _ = BookGopParser().parse(route.group2a)
print(f'HXC: {len(hcx):,} dòng | GCL detail: {len(bg[\"GCL detail\"]):,} dòng')

res = reconcile_documents(hcx, bg['GCL detail'])
print('Tổng quan:', res.summary)
print('Lỗi đối chiếu:', res.errors)
"
```
Lưu ý: con số `mismatch`/`missing` phụ thuộc bộ chứng từ thực tế. Không có ngưỡng "hoàn hảo 100%" — hãy đọc `summary`, `errors` và bảng chi tiết để kết luận.

### 6.4. Chẩn đoán lỗi thường gặp
| Hiện tượng | Nguyên nhân thường gặp | Cách xử lý |
| :--- | :--- | :--- |
| `ValueError: Value must be one of {0..180}` | `styles.xml` có `textRotation` lỗi | Hệ thống tự sửa; nếu vẫn lỗi, kiểm tra file có password/protected |
| Tab 2 báo lỗi đối chiếu | Cột ASN/PO/Booking bị đổi tên hoặc sheet rỗng | Xem `res.errors`, kiểm tra header file |
| Không tìm thấy `GCL detail` | Upload nhầm file hoặc sheet bị đổi tên | Dùng đúng `Shipping note`/`Book gop`; kiểm tra tên sheet |
| Ghi Excel chậm | File gốc 4–5 MB, openpyxl phải load/save toàn bộ styles | Bình thường; chờ spinner hoàn tất, không bấm lặp |
| File sau ghi bị mất định dạng | Không dùng chức năng ghi của hệ thống mà sửa tay | Luôn tải file kết quả từ nút download |
