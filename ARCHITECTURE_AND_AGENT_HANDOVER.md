# 🏗️ ARCHITECTURE & AI AGENT HANDOVER MANUAL
**Lacoste VA2 Logistics Automation & Multi-Source Cross-Reconciliation Hub**  
*Artiverse Apparel Co., Ltd – Factory VA2 (Vietnam)*

> **Target Audience**: AI Coding Agents, Senior Python Engineers, and System Architects reviewing, extending, refactoring, or maintaining this codebase.

---

## 1. SYSTEM CONTEXT & DOMAIN SPECIFICATION

The application is an enterprise-grade Streamlit web platform automating daily logistics, freight coordination, customs document cross-auditing, and chat-based operations for **Lacoste export apparel shipments** manufactured at Factory VA2.

### Real Files in Workspace (`d:\Antigravity pj\excel`):
1. **`HÀNG LC CHỜ XUẤT -CRD 02.11 đến 07.11.xlsx`**: Group 1 - Internal daily loading schedule across multi-country destination sheets (`LC-SEK`, `LC-UK`, `LC-FR`, `LC-USA`, `LC-CANADA`). Each sheet contains vertical stacked sub-tables separated by banner titles like `LIST XUẤT HÀNG...`.
2. **`Shipping note - Lacoste-VA2.xlsx`** & **`Book gop-Lacoste-VA2-19,20,21.OCT.xlsx`**: Group 2a - Master tracking workbook (~3,900 rows in sheet `' GCL detail'`). Corrupted with non-standard `textRotation="247"` in `xl/styles.xml`.
3. **`LC SS27 WIP VA2 2025 2026.10.13.xlsx`**: Group 2b - Work In Progress factory floor report. Sheets: `Summary`, `Prod Status`, `OTD`, `VA2`. Contains repeated week headers (`Summary for SS27`).
4. **`SI LC-GREECE BY SEA.xls`**: Group 3 - Shipping Instruction & Packing List (.xls legacy binary format).
5. **`Trucksheet_70490020809308.xlsx`**: Group 4a - Warehouse dispatch sheet with 2-tier header at rows 12 & 13.
6. **`VGM_Form_LCL_VN_70490020809308.xlsx`**: Group 4b - SOLAS Verified Gross Mass declaration form.
7. **`Market detail update - Supplier (JULY 2026).xlsx`**: Group 5 - Forwarder lookup, POD matrix, and C/O requirements.

---

## 2. MODULAR ARCHITECTURE OVERVIEW

```
d:\Antigravity pj\excel\
│
├── app.py                       # Main Streamlit UI application (7 Tabs)
├── file_router.py               # Smart classification, dedup & LocalFileWrapper
├── parsers.py                   # 7 Parsers for all 5 business groups
├── validators.py                # Cross-reconciliation, tolerance & SLA checks
├── exporters.py                 # Master report builder & template injectors
├── feishu_sync.py               # Module 7: Feishu updater & AI cross-sync
├── utils.py                     # Safe Excel engine, surgical XML fix, regex, dates
├── requirements.txt             # Dependency declarations
├── tests/                       # Offline unittest regression suite (no real files mutated)
├── backup_20261102_200100/      # Bản gốc trước nâng cấp – KHÔNG sửa/xóa
├── CHANGELOG.md                 # Lịch sử thay đổi & danh sách lỗi đã sửa
├── HUONG_DAN_SU_DUNG.md         # End-user operational guide (Vietnamese)
└── ARCHITECTURE_AND_AGENT_HANDOVER.md # This architectural handover document
```

---

## 3. CORE TECHNICAL PATTERNS & ANTI-CRASH PROTOCOLS

### 3.1. Triple-Fallback Safe Excel Reading & Surgical XML Repair (`utils.py`)
```mermaid
flowchart TD
    A[Excel File Bytes] --> B{Is .xls?}
    B -- Yes --> C[xlrd Fallback]
    B -- No --> D[Try python-calamine Engine]
    D -- Success --> E[Return Sheets Dict]
    D -- Fail --> F[Surgical Repair of xl/styles.xml]
    F --> G[Try openpyxl Engine]
    G -- Success --> E
    G -- Fail --> C
```
- **The Problem**: Openpyxl rejects any `textRotation` attribute greater than 180 (`ValueError: Value must be one of {0..180}`). `Shipping note` and `Book gop` files from corporate SAP/ERP exports contain `textRotation="247"`.
- **The Flawed Solution**: Replacing `xl/styles.xml` with a minimal 1-font stylesheet breaks openpyxl with `IndexError: list index out of range` because sheet cells retain style index references (`s="54"`).
- **The Correct Surgical Solution** (`utils._repair_xlsx_styles`):
  ```python
  # Sửa MỌI giá trị ngoài miền 0..180, kể cả âm / có khoảng trắng / dấu nháy.
  text = re.sub(
      r'(textRotation\s*=\s*["\'])(-?\d+)(["\'])',
      lambda m: f'{m.group(1)}0{m.group(3)}'
      if not (0 <= int(m.group(2)) <= 180) else m.group(0),
      text,
  )
  ```
  This preserves 100% of fonts, fills, cell borders, number formatting, and colors while enabling openpyxl to parse and edit the file without errors. A repair flag is only raised when at least one value was actually changed.

### 3.2. PyArrow Table Rendering Guardrails (`app.render_dataframe`)
Streamlit's internal PyArrow engine throws fatal runtime exceptions under two conditions:
1. **Duplicate Column Names**: Raised when multiple sub-tables or weekly summaries repeat the same header (`Summary for SS27`).
   - *Fix*: Call `make_unique_columns(cols)` to append `_1`, `_2` suffixes.
2. **Mixed Types in `object` Columns**: Raised when cells in the same column hold mixed integers and strings (e.g. `202653478734` and `'BX552022'`).
   - *Fix*: `render_dataframe` forces `df[col].apply(lambda x: "" if pd.isna(x) else str(x))` on all `object` dtypes before passing to `st.dataframe` or `st.data_editor`.

### 3.3. Sheet Deduplication to Prevent Double Counting (`parsers.py`)
In `HÀNG LC CHỜ XUẤT`, operators create a duplicate sheet when dispatch info arrives (e.g., `'LC-SEK 20.10 update'` alongside `'LC-SEK 20.10'`).
- `HangChoXuatParser` strips and normalizes names with `norm_sheet_name()`.
- It dynamically detects base sheet names corresponding to `update` sheets and automatically suppresses the base sheet, recording an informative warning.

### 3.4. Book Gộp Source Priority (`parsers.BookGopParser`)
Uploading both `Shipping note` and an older `Book gop` used to concatenate two copies of `GCL detail`, roughly doubling every metric (3,894 → 7,773 rows).
- **Rule**: If any file name contains `shipping note`, only those files become the GCL source; older `Book gop` files are skipped with an explicit warning.
- If no `Shipping note` exists, all `Book gop` files are concatenated.
- Only fully-empty footer rows and exact duplicate rows are removed; rows that share `Line/PO/ASN` but differ in carton/quantity are preserved.
- `ASN #` is renamed to `ASN` so downstream joins use one key.

### 3.5. Pre-Aggregation Cross-Reconciliation (`validators.py`)
In Packing Lists, Trucksheets, and Loading Schedules, a single ASN is fragmented into multiple rows by color, size, and carton breakdown.
- **Rule**: Never merge rows directly.
- **Protocol**: Always `groupby("_asn")` within each source and compute:
  $$\text{SUM}(\text{CTN}),\quad \text{SUM}(\text{PCS}),\quad \text{SUM}(\text{CBM}),\quad \text{SUM}(\text{GW\_KG}),\quad \text{SUM}(\text{NW\_KG})$$
- Apply strict tolerances:
  - $\Delta(\text{CTN}) = 0.0$
  - $\Delta(\text{PCS}) = 0.0$
  - $\Delta(\text{CBM}) \le 0.02\text{ m}^3$
  - $\Delta(\text{GW}) \le 0.5\text{ kg}$
  - $\Delta(\text{NW}) \le 0.5\text{ kg}$
- **Scope discipline**: `missing_docs` contains every ASN but only those with `in_scope=True` — at least one of HCX / SI / Trucksheet / VGM — are counted in `summary["missing"]`. ASNs found only in `Book gop` are reported separately as `book_gop_only`, preventing thousands of false "missing document" alerts.
- **Error surfacing**: unexpected exceptions are captured in `ReconciliationResult.errors` and displayed in Tab 2 instead of silently returning an empty result.
- Summary keys: `total_asn`, `in_scope_asn`, `ok`, `mismatch` (ASN-level), `mismatch_records` (row-level), `missing`, `missing_all`, `book_gop_only`, `errors`.

### 3.6. Master Export Contract (`exporters.export_master_report`)
Signature is backward-compatible; new optional params are appended:
```python
export_master_report(
    master_cho_xuat, danh_sach_xe, canh_bao_sai_lech,
    theo_doi_booking_co, tong_hop_wip,
    tong_quan=None,        # NEW: custom overview sheet
    thieu_chung_tu=None,   # NEW: missing-document matrix
) -> bytes
```
- `0_Tong_Quan` is always produced (auto-built from inputs when `tong_quan=None`).
- `6_Thieu_Chung_Tu` is produced when a non-empty matrix is supplied; `has_* = False` cells are highlighted red.
- Every sheet receives AutoFilter, frozen header, landscape/fit-to-width print setup, and auto-fit column widths.
- Boolean cells are written as native Excel booleans (not `1/0`) so warning detection works.
- The app intentionally caps `4_Theo_Doi_Booking_CO` at 200 rows and WIP at 100 rows; styling a 3,900 × 64 sheet cell-by-cell would take ~30 s.

### 3.7. Application State & UX Rules (`app.py`)
- `LocalFileWrapper` is defined **only** in `file_router.py` and imported; do not duplicate it in `app.py`.
- On each "Bắt Đầu Xử Lý Toàn Diện", derived state (`cross_changes`, `extracted_updates`, `repaired_excel_bytes`, `cross_fill_bytes`, `shipping_note_bytes`) is reset to prevent stale results from a previous file set.
- Sidebar logo is offline-safe: local `logo.png`/`logo.jpg`/`assets/logo.*` if present, otherwise HTML wordmark (no remote URL dependency).
- Tab 2 surfaces `reconciliation.errors`, exposes field/ASN/PO/Booking filters, and scopes the missing-document matrix to `in_scope` ASNs.
- Tab 5 exposes editable Booking No, plate, seals, tare weight, vendor, and consignee instead of hardcoded values; parsed Trucksheet values are only defaults.
- Tab 7.1 and 7.3 share `_load_original_shipping_note()` and display `applied/skipped` reports after writing.
- Tab 7.4 uses `build_asn_update_status()` to aggregate completeness at ASN level. It reflects the currently uploaded Shipping note; after applying a download in 7.1/7.3 the user must re-upload the new file to refresh the status.

---

## 4. MODULE 7: FEISHU SYNC SPECIFICATION (`feishu_sync.py`)

### 4.1. Anchor Indexing
`extract_anchors(gcl_df)` builds $O(1)$ memory lookup structures:
- `asn_to_row`: Clean ASN string (e.g. `7304070A`) $\rightarrow$ first row index (legacy compatibility).
- `asn_to_rows`: Clean ASN string $\rightarrow$ **all** row indices (authoritative for multi-row ASN).
- `po_to_rows`: Buyer PO string $\rightarrow$ list of row indices.
- `mps_to_rows`: MPS string $\rightarrow$ list of row indices.
- `row_data`: row index $\rightarrow$ original row dictionary (used for old-value preview).

### 4.2. Factory Slang Dictionary & Regex Mappings
| Slang Pattern (Regex) | Target Field | Normalized Value | Confidence |
| :--- | :--- | :--- | :---: |
| `\b(pass\|đạt\|ok\s*kiểm)\b` | `Inspection result` | `"Pass"` | 0.95 |
| `\b(\d{1,2}[./]\d{1,2}\s+tentac\|tentac)\b` | `Inspection result` | `"Tentac"` | 0.90 |
| `\b(fail\|kiểm\s*lại\|rớt)\b` | `Inspection result` | `"Kiểm lại"` | 0.90 |
| `\b(vải\s*chưa\s*về\|thiếu\s*vải)\b` | `REASON` | `"Vải chưa về"` | 0.92 |
| `\b(short\s*close\|shortclose)\b` | `Note` | `"Short close"` | 0.95 |
| `\b(đủ\s*hàng\|bù\s*xong)\b` | `Note` | `"Đủ hàng"` | 0.90 |
| `\b(BX\d{6}\|\b2026\d{8}\b)\b` | `SONumber` | Matched SO string | 0.98 |

### 4.3. Context Carry-Over Algorithm
When processing a multi-line conversation:
```
Chất: Đơn 7304070A đã pass rồi nhé, SO là BX552022
Chất: kiểm lại vì vải chưa về
```
The algorithm tracks `last_anchor = "7304070A"`. Line 2 inherits `7304070A`, applying `Inspection result = "Kiểm lại"` and `REASON = "Vải chưa về"` to that order.

### 4.4. Multi-Row Excel Write Contract (`apply_updates_to_shipping_note`)
- Input: original `.xlsx` bytes + list of approved updates (`anchor`, `anchor_type`, `field`, `new_val`, `approved`).
- Auto-detects the header row, resolves column aliases (`SO` → `SONumber`, `CRD` → `Cargo loading date`, `HBL` → `NOTE - HBL`, …), and coerces date strings to Excel dates.
- When `anchor_type = ASN`, **every Excel row with that ASN is updated** (real data can have up to 21 rows per ASN). Duplicate cell writes are deduplicated.
- `return_report=True` returns `(bytes, {"applied", "skipped", "details"})` so the UI can show how many cells were written and why items were skipped.
- Style repair happens before `openpyxl.load_workbook`, preserving all other sheets, formulas, fonts, and fills.

### 4.5. ASN Update Status Contract (`build_asn_update_status`)
- Input: parsed ` GCL detail` DataFrame and an optional list of field labels.
- Groups every color/size row by `clean_asn(ASN)`.
- Default fields: `SONumber`, `Cargo loading date`, `NOTE - HBL`, `Inspection result`. Optional aliases are defined in `ASN_UPDATE_FIELD_ALIASES` (also supports `HỆ thống book`, `Green light`, `ETD`, `Booking date`).
- A field counts as updated when **at least one row** of the ASN has a non-blank value; `blank_row_details` reports partial rows (e.g. `Inspection result: 18/21 dòng`).
- Returns `(status_df, summary)` where `status_df` is one row per ASN (`asn`, `po`, `style`, `line`, `pic`, `rows`, `exported`, field values, `missing_count`, `missing_fields`, `blank_row_details`, `status`).
- `summary` keys: `total_asn`, `active_asn`, `exported_asn`, `updated_asn`, `incomplete_asn`, `fields`, `field_stats`, `field_missing_rows`.
- `exported=True` only when every row of the ASN has an exported-like value (`Y`, `YES`, `TRUE`, `1`, `EXPORTED`, `SHIPPED`, `DONE`).
- Missing columns are treated as blank rather than raising, so older Shipping note layouts still render.

### 4.6. Rows Without ASN Contract (`build_rows_without_asn`)
- Input: parsed ` GCL detail` DataFrame.
- A row is missing ASN when `clean_asn(ASN)` is empty (blank, whitespace, `nan`, `-`, `N/A`).
- Returns `(rows_df, summary)` while preserving the sheet's row order.
- `rows_df` starts with `data_row` (1-based parsed data order, **not** the absolute Excel row) followed by `MISSING_ASN_OUTPUT_COLUMNS` from `MISSING_ASN_COLUMN_SPECS`: `No`, `Line`, `STYLE`, `MPS#`, `Buyer PO#`, `Color`, `Order qty`, `ctns`, `cbm`, `kgs`, `SONumber`, `PIC`, `HỆ thống book`, `Cargo loading date`, `NOTE - HBL`, `Inspection result`, `Destination2`, `Final Des`. Columns absent from the input are emitted as empty strings.
- `summary` keys: `total_rows`, `po_count`, `line_count`, `style_count`, `mps_count`, `qty_sum`, `ctn_sum`, `cbm_sum`, `kg_sum`, `by_pic` (per-PIC `rows`/`qty`/`ctns`/`cbm`/`kgs`).
- Empty input or a missing ASN column returns an empty DataFrame with canonical columns and a zeroed summary.
- UI Tab 7.5 is row-level and complements Tab 7.4, which stays ASN-level.

---

## 5. EXTENSION RECIPES FOR INCOMING AGENTS

### Recipe A: Adding a New Regex Slang Rule
Open `feishu_sync.py` and append a tuple to `FACTORY_SLANG_RULES`:
```python
(
    re.compile(r"\b(tên_lóng_mới|từ_khóa)\b", re.IGNORECASE),
    "Tên_Cột_Trong_GCL",
    "Giá_Trị_Chuẩn_Hóa",
    0.95,  # Độ tin cậy (float 0.0 - 1.0)
)
```

### Recipe B: Adding a New Column to Cross-Reconciliation
1. In `validators._aggregate_source`: Add the new column sum or first value.
2. In `validators.reconcile_documents`: Add comparison block with appropriate tolerance.
3. In `ReconciliationResult.mismatches`: Append record via `_add_mismatch`.

### Recipe C: Adding a New File Parser
1. Create `NewParser` in `parsers.py` implementing `.parse(files) -> tuple[Any, list[str]]`.
2. Add file pattern recognition to `_classify_by_name` in `file_router.py`.
3. Instantiate and invoke inside the sidebar execution block in `app.py`.

---

## 6. VERIFICATION SUITE

### 6.1. Offline regression tests (39 tests, no real files mutated)
```powershell
cd "d:\Antigravity pj\excel"
$env:PYTHONIOENCODING="utf-8"
C:\Users\baom8\miniconda3\envs\bao\python.exe -m unittest discover -s tests -v
```
Covers: numeric/date helpers, invalid `textRotation` repair, file dedupe/classification, Book gop source priority, multi-row cross-fill, ASN update-status aggregation, rows without ASN, chat parser, multi-row Excel writes, reconciliation scope/tolerances, compliance windows, vehicle advisor, and master export sheets.

### 6.2. Compile check
```powershell
C:\Users\baom8\miniconda3\envs\bao\python.exe -m py_compile app.py parsers.py validators.py feishu_sync.py exporters.py utils.py file_router.py
```

### 6.3. Streamlit smoke test (optional, headless)
```powershell
C:\Users\baom8\miniconda3\envs\bao\python.exe -c "
from streamlit.testing.v1 import AppTest
at = AppTest.from_file('app.py', default_timeout=120)
at.run()
print('exceptions:', len(at.exception))
"
```
With injected `processed_data` in `session_state`, the same harness can render all 7 tabs and exercise the 7.1 cross-fill scan/apply buttons plus the 7.4/7.5 filters and CSV exports.

### 6.4. Manual acceptance on real files
- Parse both `Shipping note` + old `Book gop`: GCL detail must stay ~3,894 rows (not ~7,773).
- Reconcile: inspect `summary` (`in_scope_asn`, `mismatch`, `missing`), not an absolute "100% perfect" claim.
- Tab 7.1: scan → review → apply → download; reopen the downloaded workbook to confirm all rows of a multi-row ASN changed.
- Tab 7.4: with the real Shipping note, default fields must show ~1,504 ASNs total / 163 active / 141 active ASNs missing at least one field; a multi-row ASN appears only once.
- Tab 7.5: the real Shipping note must list 860 blank-ASN rows / 307 POs; `data_row` is unique; PIC breakdown is Chất 608 / Hiền 231 / Nhâm 21.
- Tab 6: export and confirm `0_Tong_Quan` + `6_Thieu_Chung_Tu` exist and filters are enabled.

### 6.5. Backup rule
`backup_20261102_200100/` is the immutable pre-upgrade snapshot. Never delete, overwrite, or "clean" it during routine maintenance.
