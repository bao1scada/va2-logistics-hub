# VA2 Logistics Hub — Multi-Source Document Reconciliation & Export Automation

A Streamlit web application built for apparel export logistics operations to parse complex multi-format Excel workbooks, reconcile 5 independent document sources, monitor booking/COO SLA compliance, inject data into Trucksheet and VGM templates, generate 1-click Master Reports, and sync updates with Feishu/Zalo chats.

> **Note:** Sample business `.xlsx`/`.xls` spreadsheets are excluded from this repository via `.gitignore` for data confidentiality. Provide your own operational workbooks at runtime.

---

## Key Features

- **Smart File Router (`file_router.py`)**: Scans folders or drag-and-drop uploads, ignores Excel lock files (`~$`), deduplicates identical workbooks via MD5 hash and `(1)` suffixes, and classifies files into 5 operational categories.
- **Resilient Excel Parsers (`parsers.py`, `utils.py`)**: Triple-fallback workbook reader (`openpyxl`, `python-calamine`, `xlrd`) with automatic XML stylesheet (`styles.xml` `textRotation > 180`) micro-repair, 2-tier header support, Excel serial date conversion, and regex extraction for driver/license-plate/ID notes.
- **7 Operational Tabs (`app.py`)**:
  1. **Today's Shipments & Load Meter**: Interactive filters by sheet, plate, PO#, ASN, and Style#, with automatic cargo totals (`CTN`, `PCS`, `GW`, `NW`, `CBM`) and vehicle/container sizing (`1.5T` to `40'HC`).
  2. **5-Source Document Reconciliation (`validators.py`)**: Cross-checks Export Plan, Shipping Note / Master Book, Production WIP, SI & Packing List, and Trucksheet / VGM using ASN pre-aggregation (`CTN/PCS` tolerance `0`, `CBM` `0.02`, `GW/NW` `0.5`).
  3. **SLA Compliance Radar**: Tracks booking deadlines, Certificate of Origin (COO) readiness, and missing-document gaps across in-scope ASNs.
  4. **Market Lookup & Shipping Advice**: Searches supplier market updates and drafts shipping advice emails.
  5. **Trucksheet & VGM Template Injection (`exporters.py`)**: Populates official Trucksheet and VGM Excel templates while preserving layout and formulas.
  6. **1-Click Master Report Export**: Builds `Master_Logistics_Report_VA2.xlsx` with summary (`0_Tong_Quan`), 5 operational sheets, and `6_Thieu_Chung_Tu`, complete with AutoFilter, frozen headers, and landscape print setup.
  7. **Feishu Smart Updater & AI Cross-Sync (`feishu_sync.py`)**: Parses factory chat updates (hybrid Gemini AI + slang heuristics), tracks ASN/PO#/MPS# anchors, generates PIC follow-up reminders, and safely patches source Excel workbooks in-place.

---

## Project Structure

```text
va2-logistics-hub/
├── app.py                              # Main 7-tab Streamlit application
├── file_router.py                      # Smart file discovery, MD5 deduplication & routing
├── parsers.py                          # 7 domain-specific Excel parsers
├── validators.py                       # Multi-source reconciliation & SLA validation engine
├── exporters.py                        # Master Excel exporter & Trucksheet/VGM template injector
├── feishu_sync.py                      # Feishu/Zalo chat parser, cross-fill & Excel updater
├── utils.py                            # Triple-fallback Excel I/O, styles.xml repair & regex utils
├── tests/                              # unittest regression suite
├── requirements.txt                    # Python dependencies
├── ARCHITECTURE_AND_AGENT_HANDOVER.md  # Technical architecture notes
├── CHANGELOG.md                        # Bugfix & release history
└── HUONG_DAN_SU_DUNG.md                # Original Vietnamese user manual
```

---

## Prerequisites

- **Python 3.10+**
- Dependencies listed in `requirements.txt`:
  - `streamlit>=1.35`
  - `pandas>=2.0`
  - `openpyxl>=3.1`
  - `python-calamine>=0.2`
  - `xlrd>=2.0`
  - `XlsxWriter>=3.1`
  - `chardet>=5.0`

---

## Installation

```bash
git clone https://github.com/<your-username>/va2-logistics-hub.git
cd va2-logistics-hub
pip install -r requirements.txt
```

---

## Usage

### Run the Streamlit App
```bash
streamlit run app.py
```
The web UI opens at `http://localhost:8501`.

1. In the sidebar, enter a local folder path containing your operational `.xlsx`/`.xls` files and click **Scan Folder**, or drag-and-drop files directly into the uploader.
2. Click the process button to parse all 5 document groups and populate the 7 tabs.

### Run Unit Tests
The regression suite uses synthetic fixtures and does not touch production spreadsheets:
```bash
python -m unittest discover -s tests -v
```
