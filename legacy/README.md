# Thư mục Lưu trữ Mã nguồn Cũ (Legacy Archive)

Thư mục này lưu trữ các tệp script dòng lệnh (CLI standalone) và giao diện cũ đã được thay thế hoặc tích hợp hoàn toàn vào Cổng thông tin Web chính thức (`Streamlit Web Portal`).

## 1. Danh sách tệp lưu trữ

| Tên tệp trong thư mục này | Nguồn gốc ban đầu | Lý do lưu trữ & Thay thế |
| :--- | :--- | :--- |
| `khop_hoadon_theo_ft.py` | `tools/khop_hoadon_theo_ft.py` | Đã tích hợp trọn gói vào giao diện Web **Khớp HĐ theo mã FT** (`views/khop_hoadon_ft.py`) và thuật toán lõi `core/ft_invoice_matcher.py`. |
| `lay_sao_ke_odoo.py` | `tools/lay_sao_ke_odoo.py` | Đã tích hợp vào module kết nối Odoo `tools/odoo_lay_giaodich.py` và màn hình Web **Sao kê & Đối chiếu Odoo** (`views/doi_chieu.py`). |
| `tai_hoadon_meinvoice.py` | `tools/tai_hoadon_meinvoice.py` | Đã tích hợp vào client meInvoice dùng chung `core/meinvoice.py` và Tab 2 trong `views/khop_hoadon_ft.py`. |
| `tai_hoadon_meinvoice_view.py` | `views/tai_hoadon_meinvoice.py` | Đã sáp nhập hoàn chỉnh thành Tab 2 (Quét & Tải hóa đơn meInvoice độc lập) trong `views/khop_hoadon_ft.py`. |

## 2. Lưu ý
- Các tệp này được giữ lại **chỉ với mục đích tham khảo lịch sử hoặc tra cứu cú pháp**.
- Toàn bộ nghiệp vụ hàng ngày của phòng kế toán được thực hiện trực tiếp trên giao diện Web (`chay_web.bat`).
