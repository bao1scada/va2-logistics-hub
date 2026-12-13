# CHANGELOG – Lacoste VA2 Logistics Hub

## 2026-11-02 – Bản nâng cấp ổn định & sửa lỗi nghiệp vụ

### Bản gốc được sao lưu
Toàn bộ mã nguồn và tài liệu trước khi thay đổi nằm tại:

```
backup_20261102_200100/
```

**Không xóa, ghi đè hoặc chỉnh sửa thư mục này.** Đây là mốc khôi phục nếu cần
so sánh hoặc quay lại phiên bản cũ.

---

## 1. Các lỗi nghiệp vụ đã sửa

### 1.1. Book gộp bị nhân đôi số liệu (`parsers.py`)
- **Trước:** Upload đồng thời `Shipping note` và `Book gop` khiến parser nối
  hai bản `GCL detail`, đẩy số dòng từ **3.894 → 7.773** và làm mọi tổng
  CTN/PCS/CBM/GW bị gấp đôi.
- **Sau:** `BookGopParser` ưu tiên `Shipping note` làm nguồn chính; chỉ dùng
  toàn bộ `Book gop` khi không có `Shipping note`. Có cảnh báo rõ file bị bỏ qua.
- Chỉ loại bỏ **dòng footer rỗng hoàn toàn** và **dòng trùng khít 100%**; không
  gộp nhầm các dòng split color/size.
- Chuẩn hóa `ASN #` → `ASN`.

### 1.2. Cảnh báo Green light giả (`validators.py`)
- **Trước:** Quét toàn bộ lịch sử, tạo **2.804 cảnh báo** (trong đó 2.753
  CRITICAL giả) dù phần lớn đơn đã xuất.
- **Sau:** Bỏ qua đơn `Exported = Y`/shipped; chỉ xét cửa sổ
  `[-3, +14]` ngày quanh ngày xuất; khử trùng lặp theo ASN + nhóm; giới hạn
  `max_alerts=500`.
- Dữ liệu thật hiện còn **118 cảnh báo** (39 CRITICAL), phản ánh đúng việc cần
  xử lý thay vì nhiễu toàn bộ file.

### 1.3. Thiếu chứng từ báo sai hàng loạt (`validators.py`)
- Thêm cột `in_scope` cho ma trận thiếu chứng từ.
- Chỉ ASN có ít nhất một nguồn vận hành (HCX / SI / Trucksheet / VGM) mới được
  tính vào `summary["missing"]`.
- Thêm các chỉ số `in_scope_asn`, `missing_all`, `book_gop_only`,
  `mismatch_records`.
- Lỗi đối chiếu không còn bị nuốt im lặng: ghi vào `result.errors` và hiển thị
  trên Tab 2.

### 1.4. Ghi Excel chỉ cập nhật dòng đầu của ASN (`feishu_sync.py`)
- `extract_anchors` bổ sung `asn_to_rows` (tất cả dòng của một ASN).
- `auto_cross_fill` cập nhật mọi dòng thuộc ASN cho `SONumber`,
  `Cargo loading date`, `NOTE - HBL`, `HỆ thống book`.
- `apply_updates_to_shipping_note` tự tìm header, hỗ trợ alias cột, ép kiểu
  ngày, cập nhật **tất cả các dòng cùng ASN/PO/MPS/Style**, và trả báo cáo
  `applied/skipped` khi `return_report=True`.
- Đã kiểm chứng ASN `7293815B`: 1 cập nhật ghi đúng **21 dòng** Excel.

### 1.5. Lọc việc tồn theo PIC bị nhiễu (`feishu_sync.py`)
- Bỏ qua đơn đã xuất/đã shipped.
- Hiển thị giá trị trống thay vì chuỗi `"nan"`.
- Hỗ trợ giới hạn số việc `max_items`.

### 1.6. Parser chat Feishu (`feishu_sync.py`)
- Hỗ trợ anchor `MPS#` và tra cứu nhiều dòng của cùng ASN.
- Bổ sung luật nhận diện ngày đóng hàng (`CRD`, `xuất ngày...`).
- Mang ngữ cảnh (context carry-over) giữa các dòng chat.

### 1.7. Sửa styles.xml chưa tổng quát (`utils.py`)
- Sửa **mọi** `textRotation` ngoài miền `0..180` (kể cả âm, có khoảng trắng
  hoặc dấu nháy), không chỉ các giá trị `>180`.
- Chỉ cảnh báo "đã sửa styles" khi thực sự có thay đổi.
- `coerce_numeric` xử lý dấu phẩy hàng nghìn, số âm trong ngoặc, khoảng trắng
  non-breaking và các giá trị blank (`-`, `N/A`, `nan`).
- Thêm `is_blank()` và `clean_asn()` dùng chung.

### 1.8. Router file (`file_router.py`)
- Chống trùng theo **nội dung MD5** dù tên file khác nhau.
- Lọc file không phải Excel (`.txt`, ảnh, ...).
- Mở rộng nhận diện: `packing list`, `SI LC`, `truck sheet`, `VGM`,
  `book + lacoste`.

### 1.9. Gợi ý phương tiện (`validators.py`)
- Ngưỡng cảnh báo tải cao đổi từ 90% → **95%** cho khớp tài liệu.
- Khi vượt 40'HC, gợi ý **số chuyến cần chia** thay vì chỉ báo quá tải.

### 1.10. Rà soát dòng chưa có mã ASN (`feishu_sync.py`)
- Thêm `build_rows_without_asn()` liệt kê các dòng ` GCL detail` trống ô ASN
  theo đúng thứ tự sheet, kèm `data_row`, No, Line, Style, MPS#, PO, Color,
  số lượng, SO, PIC, booking và ngày.
- Dùng chung `clean_asn()` nên coi cả ô trắng, khoảng trắng, `nan`, `-`, `N/A`
  là chưa có ASN.
- Trả summary số dòng, số PO/Line/Style/MPS, tổng qty/CTN/CBM/GW và phân bố PIC.
- Dữ liệu thật: **860 dòng** (307 PO, 852 Line, 90 Style, 119 MPS; 594.806 pcs,
  12.383,5 CTN, 1.290,51 CBM, 178.324,4 kg); theo PIC: Chất 608, Hiền 231,
  Nhâm 21.

---

## 2. Cải tiến giao diện (`app.py`)

- Bỏ class `LocalFileWrapper` trùng lặp; dùng bản trong `file_router.py`.
- Reset toàn bộ state dẫn xuất khi xử lý lại bộ file mới (tránh áp dụng nhầm
  kết quả cũ).
- Logo sidebar hoạt động offline: dùng logo nội bộ nếu có, nếu không hiển thị
  wordmark HTML (không gọi URL ngoài).
- Tab 2: thêm metric ASN `in_scope`, hiển thị lỗi đối chiếu, bộ lọc theo
  trường và tìm ASN/PO/Booking; ma trận thiếu chứng từ chỉ còn ASN vận hành.
- Tab 5: thay seal/tare weight hardcode bằng ô nhập; tự lấy Booking/Seal/Biển
  số từ Trucksheet nếu khớp; hiển thị công thức `VGM = GW + Tare`.
- Tab 6: thêm checkbox xuất `6_Thieu_Chung_Tu`; sheet `0_Tong_Quan` tự sinh.
- Tab 7.1: sau khi quét có bảng duyệt, nút ghi Excel và nút tải file đã điền
  chéo (trước đây chỉ quét mà không hiển thị/áp dụng).
- Tab 7.3: hiển thị số ô đã ghi/bỏ qua và lý do bỏ qua.
- Tab 7.4: thêm màn hình **ASN Chưa Cập Nhật** – tổng hợp theo cấp ASN, mặc định
  kiểm tra `SONumber`, `Cargo loading date`, `NOTE - HBL`, `Inspection result`;
  có thể chọn thêm `HỆ thống book`, `Green light`, `ETD`, `Booking date`.
  - Bộ lọc chỉ ASN chưa xuất, chỉ ASN còn thiếu, theo PIC, theo trường thiếu và
    tìm kiếm ASN/PO/Style/Line.
  - Thẻ số liệu tổng ASN / đã đủ / chưa đủ / tỷ lệ hoàn thành; bảng tổng hợp
    mức thiếu theo từng trường.
  - Cột `Dòng còn trống` phát hiện trường hợp một ASN nhiều dòng nhưng chỉ một
    phần dòng được điền.
  - Tải CSV danh sách đang lọc (`utf-8-sig`, mở trực tiếp bằng Excel).
- Tab 7.5: thêm màn hình **Dòng Chưa Có Mã ASN** – liệt kê từng dòng ` GCL detail`
  đang trống ô ASN, giữ đúng thứ tự sheet.
  - Thẻ số liệu số dòng / số PO / tổng Order qty / tổng CTN; dòng phụ hiển thị
    CBM, GW, số Line, số Style.
  - Bảng tổng hợp theo PIC; bộ lọc PIC và tìm kiếm PO/Line/Style/MPS#/Color/SO.
  - Bảng chi tiết có `Dòng dữ liệu`, `No`, PO, Line... để đối chiếu file gốc;
    `Dòng dữ liệu` là thứ tự parse, không phải số dòng Excel tuyệt đối.
  - Tải CSV danh sách đang lọc (`utf-8-sig`, mở trực tiếp bằng Excel).
  - Tab 7.4 hiển thị thông báo dẫn sang 7.5 khi file có dòng trống ASN.

---

## 3. Cải tiến exporter (`exporters.py`)

- Thêm sheet `0_Tong_Quan` (luôn có) và `6_Thieu_Chung_Tu` (tùy chọn).
- Mỗi sheet có AutoFilter, freeze header, in ngang fit-to-width.
- Ô boolean `has_*` được ghi dạng TRUE/FALSE thật và tô đỏ khi `False`.
- Giữ tương thích chữ ký cũ: hai tham số mới `tong_quan`, `thieu_chung_tu`
  đều là optional và nằm cuối.
- Benchmark nội bộ với dữ liệu kiểu app (HCX 87 dòng, Booking 200 dòng,
  WIP 100 dòng): ~**1,66 s**; xuất full 3.894 dòng × 64 cột mất ~29 s do
  openpyxl phải style từng ô (app đã giới hạn 200 dòng cho sheet này).

---

## 4. Kiểm thử

Thêm thư mục `tests/` với **39 test** dùng `unittest`, không đọc/ghi file
nghiệp vụ thật:

```powershell
cd "d:\Antigravity pj\excel"
$env:PYTHONIOENCODING="utf-8"
C:\Users\baom8\miniconda3\envs\bao\python.exe -m unittest discover -s tests -v
```

Kết quả hiện tại: **39/39 OK**.

Các nhóm được phủ:
- `test_utils.py`: số/ngày/blank/ASN, sửa `textRotation` lỗi.
- `test_file_router.py`: phân loại 5 nhóm, chống trùng tên/nội dung, file tạm.
- `test_parsers.py`: ưu tiên Shipping note, chống cộng đôi, bỏ footer rỗng.
- `test_feishu_sync.py`: anchor nhiều dòng, cross-fill, tổng hợp trạng thái ASN
  chưa cập nhật, dòng chưa có ASN, chat parser, ghi Excel nhiều dòng, bỏ qua mục
  không duyệt.
- `test_validators.py`: `in_scope`, dung sai CBM, cửa sổ Green light, bỏ đơn
  exported, ngưỡng 95%, gợi ý chia chuyến.
- `test_exporters.py`: sheet tổng quan, sheet thiếu chứng từ, AutoFilter,
  boolean cells.

---

## 5. Tài liệu

- `HUONG_DAN_SU_DUNG.md`: cập nhật Tab 1–7 (gồm 7.4/7.5), cơ chế chống nhân đôi,
  quy trình duyệt điền chéo, cách chạy test và bảng chẩn đoán lỗi.
- `ARCHITECTURE_AND_AGENT_HANDOVER.md`: cập nhật kiến trúc, contract
  `export_master_report`, anchor nhiều dòng, `in_scope`, contract dòng chưa ASN,
  quy tắc state của app, và bộ verification.

---

## 6. Lưu ý vận hành

- Ghi đè `Shipping note` bằng openpyxl mất ~30 s với file ~4,5 MB vì phải
  load/save toàn bộ styles. Đây là hành vi bình thường; không bấm lặp.
- `Cargo loading date` trong dữ liệu thật có ngày 2026; cột `ETD` có nhiều giá
  trị rác 2005 nên logic compliance ưu tiên `Cargo loading date` trước `ETD`.
- Không dùng thư mục `backup_20261102_200100/` làm nguồn chạy ứng dụng.
