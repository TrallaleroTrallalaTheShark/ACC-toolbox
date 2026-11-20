# Thư mục Scripts (Tiện ích khởi tạo & Phân tích độc lập)

Thư mục này chứa các script Python dòng lệnh hỗ trợ xuất file Excel mẫu hoặc phân tích báo cáo:

## Danh sách script:

1. **`build_sample_manifest.py`**:
   - Khởi tạo file mẫu `BANG_KE_DOI_UNG_HO_SO_MSB_MAU_MANIFEST.xlsx` mô phỏng 6 hình thái đối ứng chứng từ ngân hàng & 317 dòng giao dịch mẫu của sổ phụ.
   - Thường dùng để làm hồ sơ mẫu giải trình với kiểm toán / ngân hàng.

2. **`build_single_manifest.py`**:
   - Tạo file gộp `BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx` gồm 3 sheet:
     - `Mau_Phan_Loai`: Các hình thái đối ứng mẫu.
     - `Tong_Hop_317_Giao_Dich`: Tổng hợp 317 lệnh chi ngân hàng.
     - `Chi_Tiet_Tung_Hoa_Don`: Chi tiết từng tờ hóa đơn và mã đơn PO mua hàng.

> **Lưu ý**: Trong giao diện Web (`views/khop_hoadon_ft.py`), việc xuất Excel phân tích các giao dịch cần bổ sung hoặc xuất bảng kê đã được tự động hóa trực tiếp bằng module `core/excel_styler.py`. Các script trong thư mục này phục vụ mục đích chạy độc lập hoặc tạo dữ liệu mẫu kiểm thử.
