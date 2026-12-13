"""
file_router.py – Smart File Router cho VA2 Logistics Hub
=========================================================
- Loại bỏ file tạm (~$)
- Phát hiện & bỏ qua file trùng (duplicate detection qua tên + MD5)
- Phân loại file vào 5 nhóm nghiệp vụ + nhóm bỏ qua
"""

import io
import os
import re
from dataclasses import dataclass, field
from typing import Any

from utils import compute_md5


class LocalFileWrapper:
    """
    Wrapper cho file trên đĩa cứng để truyền vào route_files
    và các parser như đối tượng Streamlit UploadedFile.
    """
    def __init__(self, file_path: str):
        self.name = os.path.basename(file_path)
        with open(file_path, "rb") as f:
            self._bytes = f.read()
        self._buf = io.BytesIO(self._bytes)

    def read(self, *args, **kwargs):
        return self._buf.read(*args, **kwargs)

    def seek(self, *args, **kwargs):
        return self._buf.seek(*args, **kwargs)

    def getvalue(self):
        return self._bytes


# ============================================================================
# DATACLASS KẾT QUẢ PHÂN LOẠI
# ============================================================================

@dataclass
class FileRouteResult:
    """Kết quả phân loại toàn bộ file đã upload."""
    group1: list = field(default_factory=list)       # Hàng Chờ Xuất
    group2a: list = field(default_factory=list)      # Book Gộp
    group2b: list = field(default_factory=list)      # WIP
    group3: list = field(default_factory=list)       # SI & Packing List
    group4a: list = field(default_factory=list)      # Trucksheet
    group4b: list = field(default_factory=list)      # VGM Form
    group5: list = field(default_factory=list)       # Market Detail
    ignored: list = field(default_factory=list)      # [(filename, reason)]
    duplicates: list = field(default_factory=list)   # [(dup_name, original_name)]

    @property
    def total_valid(self) -> int:
        return (
            len(self.group1) + len(self.group2a) + len(self.group2b)
            + len(self.group3) + len(self.group4a) + len(self.group4b)
            + len(self.group5)
        )

    def summary(self) -> dict:
        return {
            "Nhóm 1 – Hàng Chờ Xuất": len(self.group1),
            "Nhóm 2a – Book Gộp": len(self.group2a),
            "Nhóm 2b – WIP": len(self.group2b),
            "Nhóm 3 – SI / Packing List": len(self.group3),
            "Nhóm 4a – Trucksheet": len(self.group4a),
            "Nhóm 4b – VGM Form": len(self.group4b),
            "Nhóm 5 – Market Detail": len(self.group5),
            "⚠️ File bỏ qua": len(self.ignored),
            "♻️ File trùng": len(self.duplicates),
        }


# ============================================================================
# PATTERN DEFINITIONS
# ============================================================================

# Regex chuẩn hóa tên file: xóa suffix " (1)", " (2)" v.v.
_RE_DUP_SUFFIX = re.compile(r"\s*\(\d+\)(?=\.\w+$)")


def _normalize_filename(name: str) -> str:
    """Xóa suffix duplicate ví dụ ' (1)' trước extension."""
    return _RE_DUP_SUFFIX.sub("", name)


def _is_temp_file(name: str) -> bool:
    """File tạm bắt đầu bằng ~$."""
    return name.startswith("~$")


def _classify_by_name(name: str) -> str:
    """
    Phân loại file dựa vào tên.
    Returns: 'group1' .. 'group5' hoặc 'ignored'
    """
    n = name.lower().strip()
    n_compact = re.sub(r"[\s_\-]+", "", n)

    # Nhóm 1: Hàng Chờ Xuất
    if ("chờ xuất" in n or "cho xuat" in n or "choxuat" in n
            or ("hàng lc" in n and "chờ" in n)
            or ("hang lc" in n and "cho" in n)
            or "hàng lc chờ" in n):
        return "group1"

    # Nhóm 2a: Book Gộp / Shipping Note
    if ("book gop" in n or "book_gop" in n or "bookgop" in n or "book gộp" in n
            or "shipping note" in n or "shipping_note" in n or "shippingnote" in n
            or ("book" in n and "lacoste" in n)):
        return "group2a"

    # Nhóm 2b: WIP
    if "wip" in n and ("lc" in n or "va2" in n or "lacoste" in n):
        return "group2b"

    # Nhóm 3: SI / Packing List
    if (n.startswith("si lc") or n.startswith("si_lc") or n.startswith("si-lc")
            or n_compact.startswith("silc")
            or "packing list" in n or "packing_list" in n or "packinglist" in n
            or n_compact.startswith("plist")):
        return "group3"

    # Nhóm 4a: Trucksheet
    if (n.startswith("trucksheet") or n.startswith("truck_sheet")
            or n.startswith("truck sheet") or "trucksheet" in n):
        return "group4a"

    # Nhóm 4b: VGM Form
    if n.startswith("vgm") or "vgm_form" in n or "vgm form" in n or n_compact.startswith("vgm"):
        return "group4b"

    # Nhóm 5: Market Detail
    if "market detail" in n or "market_detail" in n:
        return "group5"

    return "ignored"


# ============================================================================
# MAIN ROUTER
# ============================================================================

def route_files(uploaded_files: list[Any]) -> FileRouteResult:
    """
    Phân loại danh sách file upload vào các nhóm nghiệp vụ.

    Cơ chế chống trùng:
      1. Bỏ file tạm ``~$``.
      2. Loại file có *cùng tên chuẩn hóa* (bỏ hậu tố ``(1)``) và cùng MD5.
      3. Loại file có *nội dung MD5 trùng* dù tên khác nhau (ví dụ bản backup
         đặt tên khác của cùng một file).

    Args:
        uploaded_files: list Streamlit UploadedFile objects
                        (mỗi file có .name, .read(), .seek())

    Returns:
        FileRouteResult
    """
    result = FileRouteResult()

    # Map: normalized_name → (original_name, md5)
    seen_names: dict[str, tuple[str, str]] = {}
    # Map: md5 → original_name (phát hiện trùng nội dung khác tên)
    seen_hashes: dict[str, str] = {}

    for f in uploaded_files:
        fname = getattr(f, "name", "unknown.xlsx")

        # ---- Bước 1: File tạm ----
        if _is_temp_file(fname):
            result.ignored.append((fname, "File tạm (~$)"))
            continue

        # ---- Bước 1b: Chỉ nhận định dạng Excel ----
        if not fname.lower().endswith((".xlsx", ".xls", ".xlsm")):
            result.ignored.append((fname, "Không phải định dạng Excel (.xlsx/.xls/.xlsm)"))
            continue

        # ---- Bước 2: Duplicate detection ----
        f.seek(0)
        file_bytes = f.read()
        f.seek(0)

        norm = _normalize_filename(fname)
        md5 = compute_md5(file_bytes)

        if norm in seen_names:
            orig_name, orig_md5 = seen_names[norm]
            if md5 == orig_md5:
                result.duplicates.append((fname, orig_name))
                continue
            # Tên giống nhưng nội dung khác → giữ cả hai, đánh dấu
            # (vẫn phân loại bình thường)

        if md5 in seen_hashes:
            # Nội dung y hệt nhưng khác tên: giữ bản đầu tiên để tránh nhân đôi số liệu.
            result.duplicates.append((fname, seen_hashes[md5]))
            continue

        seen_names[norm] = (fname, md5)
        seen_hashes[md5] = fname

        # ---- Bước 3: Phân loại ----
        group = _classify_by_name(fname)

        group_map = {
            "group1": result.group1,
            "group2a": result.group2a,
            "group2b": result.group2b,
            "group3": result.group3,
            "group4a": result.group4a,
            "group4b": result.group4b,
            "group5": result.group5,
        }

        if group == "ignored":
            result.ignored.append((fname, "Không thuộc nhóm Logistics nào"))
        else:
            group_map[group].append(f)

    return result
