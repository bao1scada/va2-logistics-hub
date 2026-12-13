"""
Bộ test hồi quy cho các module lõi của VA2 Logistics Hub.

Chạy từ thư mục gốc dự án:
    python -m unittest discover -s tests -v

Các test chỉ dùng dữ liệu tổng hợp trong bộ nhớ, KHÔNG đọc/ghi file Excel
nghiệp vụ thật để tránh làm hỏng dữ liệu của người dùng.
"""

import os
import sys

# Cho phép import các module ở thư mục gốc dự án khi chạy unittest.
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)
