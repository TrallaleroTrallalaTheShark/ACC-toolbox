# Hộp đồ nghề kế toán (Web Portal - ACC-toolbox)

Cổng thông tin web nội bộ tự động hóa các tác vụ kế toán, đối chiếu số liệu ngân hàng, quản lý hóa đơn điện tử meInvoice và báo cáo chấm công KPI Odoo.

---

## 🚀 Hướng dẫn khởi chạy nhanh trên Windows (Không cần quyền Admin)

1. **Cài đặt lần đầu**: Bấm đúp file `cai_dat.bat`. Script sẽ tự động tạo môi trường ảo Python `.venv` và cài đầy đủ thư viện cần thiết.
2. **Khởi động ứng dụng**: Bấm đúp file `chay_web.bat`. Trình duyệt web sẽ tự động mở địa chỉ `http://localhost:8501`.
3. **Đẩy cập nhật lên GitHub**: Bấm đúp file `day_len_github.bat`. Hệ thống sẽ tự động quét các thay đổi, đóng gói commit và đồng bộ lên kho GitHub `ACC-toolbox`.
4. **Dừng ứng dụng**: Bấm đúp `dung_web.bat` hoặc đóng cửa sổ đen đang chạy.

---

## 🛠️ Danh mục công cụ trên Cổng thông tin

| Công cụ | Mô tả chức năng | Màn hình |
| :--- | :--- | :--- |
| **📊 Dashboard & KPI** | Tổng hợp tình hình chi tiền, phát hiện đơn gấp và tự động gửi báo cáo giờ công lên Odoo. | `views/home.py` |
| **📑 Khớp HĐ meInvoice theo mã FT** | Quy trình trọn gói 3-in-1: Bóc tách sổ phụ MSB ➔ Tra cứu Odoo ➔ Tải meInvoice ➔ Đổi tên PDF theo mã FT ➔ Xuất Master Excel. Tích hợp Tab quét tải meInvoice độc lập. | `views/khop_hoadon_ft.py` |
| **🧾 Sao kê & Đối chiếu Odoo** | Trích xuất toàn bộ giao dịch các ngân hàng từ Odoo, đối chiếu chênh lệch thu/chi với phần mềm kế toán MISA, tự động khử trùng STAN và xử lý chuyển tiền nội bộ. | `views/doi_chieu.py` |
| **📋 Kiểm tra PO & Note mua hàng** | Tra cứu ghi chú của team mua hàng trên Odoo theo mã PO trước khi lập đề nghị thanh toán. | `views/kiem_tra_po.py` |
| **✂️ Tách phiếu báo nợ** | Tách từng trang trong file PDF giấy báo nợ ngân hàng MSB và tự động đặt tên theo mã đơn mua hàng (DMH). | `views/tach_dmh.py` |
| **💳 Đẩy sao kê Shinhan lên MISA** | Phân loại tự động chi phí thẻ tín dụng Shinhan sang tài khoản 6422 (16-WEBSITE / 31-CPCONGTAC) và xuất file Excel import MISA. | `views/shb_to_misa.py` |

---

## 🤖 Hướng dẫn dành cho Lập trình viên & AI Agents

Dự án có hệ thống tài liệu chuẩn mực giúp mọi thành viên và AI Agent (Claude, ChatGPT, Cursor, Copilot, Gemini...) hiểu rõ kiến trúc trong 30 giây:
- **`AGENTS.md`**: Hướng dẫn chi tiết về cấu trúc mã nguồn, bản đồ file, quy tắc mã hóa Windows UTF-8, bảo mật DPAPI và quy ước lập trình.
- **`CHANGELOG.md`**: Nhật ký chi tiết lịch sử thay đổi qua từng ngày.
- **`docs/diagrams/`**: Sơ đồ kiến trúc và luồng xử lý quy trình.
- **`scripts/README.md`**: Mô tả các script phụ trợ tạo dữ liệu mẫu và bảng kê độc lập.

---

## 🔐 Bảo mật kết nối Odoo & Token meInvoice
- Thông tin đăng nhập Odoo (URL, DB, User, API Key) và Token meInvoice được bảo vệ an toàn bằng công nghệ mã hóa **Windows DPAPI** thông qua module `core/secrets_store.py`.
- Chỉ người dùng đăng nhập trên chính máy tính Windows đó mới có thể giải mã thông tin.
- Khi chia sẻ mã nguồn hoặc đẩy lên GitHub, không bao giờ lo ngại rò rỉ thông tin xác thực.
