#!/bin/bash
# Chạy ứng dụng PDF → Excel Xe Thường
cd "$(dirname "$0")"
source .venv/bin/activate
echo "✅ Đang khởi động app tại http://localhost:8502"
open "http://localhost:8502"  # Tự mở trình duyệt trên Mac
streamlit run app.py --server.port 8502
