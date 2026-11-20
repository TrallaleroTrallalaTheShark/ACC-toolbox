# HƯỚNG DẪN DÀNH CHO AI AGENTS (AGENTS.md)
> **Dự án**: ACC-toolbox (Hộp đồ nghề kế toán - Web Portal)  
> **Kho GitHub**: `https://github.com/TrallaleroTrallalaTheShark/ACC-toolbox.git`  
> **Nền tảng**: Python 3.11+, Streamlit, Windows 10/11  
> **Cập nhật gần nhất**: 30/10/2026

Tài liệu này được thiết kế để bất kỳ **AI Agent nào (ChatGPT, Claude, Cursor, Copilot, Gemini, Windsurf...)** khi đọc vào có thể nắm bắt 100% ngữ cảnh, kiến trúc dự án, tình trạng thay đổi gần đây và các quy tắc bắt buộc khi can thiệp mã nguồn.

---

## 1. TỔNG QUAN DỰ ÁN & VAI TRÒ
Ứng dụng là một **Cổng thông tin Web nội bộ (Web Portal)** phục vụ phòng kế toán doanh nghiệp nhằm tự động hóa các tác vụ phức tạp, tốn thời gian:
1. **Khớp hóa đơn meInvoice theo mã FT**: Tự động đọc sao kê ngân hàng MSB, bóc tách đơn mua hàng (DMH), kết nối Odoo & MISA meInvoice, tải hóa đơn điện tử PDF/XML và đổi tên file PDF theo mã FT (`<Mã_FT>.pdf`) trọn gói 3-in-1.
2. **Đối chiếu sao kê Odoo - MISA**: Tải toàn bộ giao dịch mọi ngân hàng từ Odoo (qua XML-RPC), đối chiếu chênh lệch thu/chi với phần mềm kế toán MISA, tự động ghép chuyển tiền nội bộ, xử lý khử trùng lặp STAN, nhận diện chi phí lương và bảo toàn số liệu.
3. **Dashboard điều hành & Chốt KPI công việc**: Quét thư mục phiếu báo nợ hàng ngày (`D:\Phiếu Báo Nợ`), tổng hợp số tiền chi, phát hiện đơn gấp và tự động gửi báo cáo giờ công (Timesheet sheet & line) lên Odoo.
4. **Tách phiếu báo nợ**: Tách từng trang giấy báo nợ PDF ngân hàng MSB và đổi tên theo mã DMH.
5. **Đẩy sao kê thẻ Shinhan lên MISA**: Bóc tách chi phí thẻ tín dụng Shinhan, phân loại tiểu khoản chi phí 6422 (16-WEBSITE / 31-CPCONGTAC) và xuất file Excel import MISA.
6. **Kiểm tra PO & Note mua hàng**: Tra cứu nhanh ghi chú từ team mua hàng trên Odoo trước khi duyệt thanh toán.

---

## 2. BẢN ĐỒ CẤU TRÚC THƯ MỤC (DIRECTORY TREE)

```text
D:\WEB_PORTAL\
├── doichieu_web\                  # [REPO GIT CHÍNH] Mã nguồn toàn bộ ứng dụng
│   ├── app.py                     # Entry point chính của ứng dụng Streamlit
│   ├── AGENTS.md                  # Hướng dẫn này (dành cho mọi AI Agent)
│   ├── CHANGELOG.md               # Nhật ký chi tiết các đợt cập nhật tính năng
│   ├── README.md                  # Hướng dẫn sử dụng cho người dùng cuối
│   ├── requirements.txt           # Danh sách thư viện Python cần thiết
│   │
│   ├── core/                      # Các module xử lý logic nghiệp vụ dùng chung
│   │   ├── registry.py            # [QUAN TRỌNG] Đăng ký công cụ hiển thị trên Web (TOOLS)
│   │   ├── partner_classifier.py  # Thuật toán 5 lớp nhận diện NCC hoàn tiền vs Khách hàng thanh toán
│   │   ├── hr_appraisal.py        # Tự động hóa đánh giá nhân sự tháng & tích hợp AI Gemini
│   │   ├── ft_invoice_matcher.py  # Thuật toán khớp mã FT, bóc tách PO & meInvoice
│   │   ├── excel_styler.py        # Module xuất Excel chuẩn mực kế toán (openpyxl)
│   │   ├── meinvoice.py           # Client kết nối & tải hóa đơn MISA meInvoice
│   │   ├── odoo_conn.py           # Quản lý phiên kết nối XML-RPC tới Odoo
│   │   ├── odoo_po.py             # Tra cứu thông tin PO mua hàng Odoo
│   │   ├── runner.py              # Tiện ích thực thi script với thư mục tạm
│   │   ├── secrets_store.py       # Ghi nhớ mật khẩu/Token bằng Windows DPAPI an toàn
│   │   ├── timesheet_kpi.py       # Thống kê thanh toán & gửi chấm công lên Odoo
│   │   ├── shinhan_misa.py        # Xử lý sao kê thẻ Shinhan -> MISA
│   │   ├── tach_dmh.py            # Tách PDF phiếu báo nợ MSB
│   │   ├── theme.py               # Giao diện, màu sắc, custom CSS, metric cards
│   │   └── pixel_icons.py         # Bộ icon pixel art nhúng sẵn (SVG / Base64)
│   │
│   ├── views/                     # Các trang màn hình giao diện Streamlit
│   │   ├── home.py                # Dashboard tổng quan & chốt KPI
│   │   ├── khop_hoadon_ft.py      # [ACTIVE] Quy trình 3-in-1 Khớp FT & Tải meInvoice
│   │   ├── doi_chieu.py           # [ACTIVE] Sao kê & Đối chiếu Odoo - MISA
│   │   ├── kiem_tra_po.py         # [ACTIVE] Kiểm tra PO mua hàng
│   │   ├── tach_dmh.py            # [ACTIVE] Tách phiếu báo nợ
│   │   └── shb_to_misa.py         # [ACTIVE] Chuyển đổi sao kê Shinhan -> MISA
│   │
│   ├── tools/                     # Các công cụ hỗ trợ backend & kết nối
│   │   ├── doi_chieu_odoo_misa.py # Script lõi đối chiếu Odoo - MISA
│   │   ├── partner_directory.json # Danh bạ đệm 6.886 STK & 16.437 đối tác Odoo (load 36ms)
│   │   ├── invoice_directory.json # Danh bạ đệm 7.186 hóa đơn bán ra Odoo chưa thanh toán (load 20ms)
│   │   ├── guid_taikhoan.json     # Ánh xạ GUID sang 40 tài khoản ngân hàng Odoo
│   │   ├── odoo_lay_giaodich.py   # CLI tải giao dịch ngân hàng Odoo
│   │   ├── share.py               # Chia sẻ web qua Cloudflare Tunnel
│   │   └── cloudflared.exe        # Binary Cloudflare Tunnel
│   │
│   ├── legacy/                    # [LƯU TRỮ] Mã nguồn CLI & View cũ (tham khảo lịch sử)
│   │   ├── README.md              # Ghi chú vai trò và nguồn gốc các tệp đã lưu trữ
│   │   ├── khop_hoadon_theo_ft.py # Script CLI cũ (đã chuyển vào views/khop_hoadon_ft.py)
│   │   ├── lay_sao_ke_odoo.py     # Script CLI cũ (đã chuyển vào views/doi_chieu.py)
│   │   ├── tai_hoadon_meinvoice.py# Script CLI cũ (đã chuyển vào core/meinvoice.py)
│   │   └── tai_hoadon_meinvoice_view.py # Giao diện cũ (đã chuyển vào Tab 2 khop_hoadon_ft.py)
│   │
│   ├── scripts/                   # Script khởi tạo báo cáo mẫu độc lập
│   │   ├── README.md              # Giải thích vai trò của các script
│   │   ├── build_sample_manifest.py
│   │   └── build_single_manifest.py
│   │
│   ├── docs/                      # Tài liệu & Sơ đồ kiến trúc
│   │   └── diagrams/              # Sơ đồ quy trình (workflow_khop_ft.svg)
│   │
│   ├── static/                    # Font chữ offline, icon assets
│   ├── wallpaper/                 # Video & ảnh nền Pixel Art cho giao diện
│   │
│   └── *.bat / *.vbs              # Các script khởi chạy nhanh trên Windows
│       ├── chay_web.bat           # Bấm đúp để khởi động Web Portal
│       ├── day_len_github.bat     # Tự động add, commit và push lên GitHub
│       ├── cai_dat.bat            # Tự động tạo .venv và cài requirements
│       ├── dung_web.bat           # Dừng tiến trình web đang chạy ngầm
│       └── ...
│
├── Hóa đơn đầu vào/              # [DỮ LIỆU NGUỒN & KHO LƯU FILE CỦA NGƯỜI DÙNG]
│   ├── meInvoice 01_08-31_08/     # Kho hóa đơn meInvoice tải về tháng 8
│   ├── meInvoice 01_09-30_09/     # Kho hóa đơn meInvoice tải về tháng 9
│   └── Trả hóa đơn MSB-TC/        # Thư mục chứa các file PDF đã đổi tên <Mã_FT>.pdf
│
└── Thu__chi_tien.xlsx             # File mẫu xuất từ phần mềm kế toán MISA (dùng cho Đối chiếu)
```

---

## 3. TÌNH TRẠNG CÁC TÍNH NĂNG (ACTIVE VS DEPRECATED)

| Tên màn hình / Công cụ | File mã nguồn | Đăng ký trong `registry.py`? | Trạng thái & Ghi chú |
| :--- | :--- | :---: | :--- |
| **Tổng quan & Chốt KPI** | `views/home.py` | Mặc định (Default) | **Hoạt động chính**. Quét PBN hằng ngày, nộp Timesheet Odoo & Đánh giá nhân sự tháng (Gemini AI). |
| **Tra cứu chứng từ** | `views/tra_cuu_chung_tu.py` | ✅ `tra_cuu_chung_tu` | **Hoạt động chính (MỚI)**. Truy vết đa chiều mã FT, PO, meInvoice, tính bù trừ cọc & tải PDF. |
| **Tra cứu Hợp đồng & Hồ sơ NH** | `views/tra_cuu_hop_dong.py` | ✅ `tra_cuu_hop_dong` | **Hoạt động chính (MỚI)**. Tìm HĐMB theo DMH, HĐNT theo NCC & tự động gom hồ sơ trả trước (chuẩn Bách Liên). |
| **Khớp hóa đơn theo mã FT** | `views/khop_hoadon_ft.py` | ✅ `khop_hoadon_ft` | **Hoạt động chính (3-in-1)**. Khớp sao kê Odoo, tải meInvoice và đổi tên PDF theo FT. |
| **Đối chiếu Odoo - MISA** | `views/doi_chieu.py` | ✅ `doichieu` | **Hoạt động chính**. Đối chiếu Odoo vs MISA, hỗ trợ STAN, lương, khế ước vay, tách TK DHP. |
| **Kiểm tra ghi chú PO** | `views/kiem_tra_po.py` | ✅ `kiemtrapo` | **Hoạt động**. Tra cứu ghi chú phòng mua hàng trên Odoo theo lô PO. |
| **Tách phiếu báo nợ MSB** | `views/tach_dmh.py` | ✅ `tachdmh` | **Hoạt động**. Tách PDF giấy báo nợ theo số DMH. |
| **Sao kê Shinhan -> MISA** | `views/shb_to_misa.py` | ✅ `shinhan_misa` | **Hoạt động**. Xuất file Excel chi phí 6422 cho MISA. |
| *Mã nguồn & View cũ* | `legacy/*` | ❌ Không đăng ký | **ĐÃ LƯU TRỮ (Archived)**. Chuyển vào `legacy/` để lưu vết lịch sử, không chạy trực tiếp. |

---

## 4. QUY TẮC CỐT LÕI CHO AI AGENT KHI SỬA CODE

### 🔒 1. Tuyệt đối không xóa hoặc ghi đè dữ liệu tài chính
- Thư mục `D:\WEB_PORTAL\Hóa đơn đầu vào` và file `D:\WEB_PORTAL\Thu__chi_tien.xlsx` là **dữ liệu nghiệp vụ thật của công ty**. Tuyệt đối không xóa, di chuyển hoặc can thiệp bừa bãi.
- Thư mục `D:\Phiếu Báo Nợ` trên máy người dùng là dữ liệu chứng từ thanh toán ngân hàng hằng ngày, không được ghi đè nếu chưa có xác nhận.

### 🌐 2. Môi trường Windows & Mã hóa Tiếng Việt (UTF-8)
- Môi trường chạy trực tiếp trên Windows PowerShell/CMD.
- Bất kỳ file Python nào đọc/ghi file hoặc in ra màn hình (`print`, log, CLI) đều **bắt buộc** dùng `encoding="utf-8"`, và nên có:
  ```python
  import sys
  if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
      sys.stdout.reconfigure(encoding="utf-8")
  ```
- Không dùng hardcoded forward slash hoặc backslash tùy tiện; ưu tiên dùng `pathlib.Path`.

### 🔐 3. Quản lý bí mật & Token (Secrets & DPAPI)
- Dự án sử dụng `core.secrets_store` để mã hóa mật khẩu Odoo và Token meInvoice qua **Windows DPAPI** (chỉ giải mã được bởi user Windows đang đăng nhập).
- Tuyệt đối **không bao giờ** ghi mật khẩu, API key, Bearer token trực tiếp vào code hoặc commit lên Git.

### 🧩 4. Quy ước kiến trúc khi thêm tính năng mới
- Nếu tạo thêm công cụ mới:
  1. Viết logic nghiệp vụ trong `core/<ten_logic>.py`.
  2. Tạo giao diện trong `views/<ten_giao_dien>.py`.
  3. Khai báo công cụ vào danh sách `TOOLS` trong `core/registry.py`.
  4. Tận dụng `core/theme.py` cho header, metric cards, banner thông báo và `core/excel_styler.py` cho xuất file Excel.

### 🚀 5. Quy trình đẩy code lên GitHub
- Thư mục `doichieu_web` là Git repo (`origin: https://github.com/TrallaleroTrallalaTheShark/ACC-toolbox.git`).
- Người dùng có thể click đúp file `day_len_github.bat` để tự động kiểm tra, stage, commit và push lên GitHub.
- Trước khi thông báo cho người dùng, Agent hãy kiểm tra `git status` để đảm bảo không còn file rác untracked.

### 📝 6. BẮT BUỘC CẬP NHẬT CHANGELOG.MD & AGENTS.MD
- **Quy tắc bắt buộc**: Bất kỳ AI Agent nào (ChatGPT, Claude, Cursor, Copilot, Windsurf...) khi thực hiện thay đổi logic, thêm tính năng mới, tái cấu trúc hoặc dọn dẹp file, **BẮT BUỘC PHẢI CẬP NHẬT** file `CHANGELOG.md` trước khi kết thúc tác vụ:
  1. Thêm đề mục ngày theo định dạng `## [YYYY-MM-DD] - <Tiêu đề tóm tắt>` (nếu cùng ngày thì thêm bullet point vào mục ngày hôm đó).
  2. Nêu rõ: file đã sửa/tạo mới, tóm tắt lý do thay đổi và ảnh hưởng tới hệ thống.
  3. Nếu có cập nhật trạng thái tính năng (Active / Deprecated / Merged), cập nhật đồng bộ bảng tại Mục 3 trong `AGENTS.md`.

---

## 5. CÁC ĐỢT CẬP NHẬT GẦN NHẤT (QUICK RECAP)
- **18/11/2026**:
  - **Thu Thập Trọn Vẹn Tất Cả Hóa Đơn (1:N) Của Đơn Quá Khứ & Soi Nhanh Từng Hóa Đơn Trong Gói Ngân Hàng (`views/tra_cuu_hop_dong.py`, `core/contract_finder.py`)**:
    - **Lấy đủ 100% hóa đơn**: Xử lý triệt để các đơn mua hàng cũ có nhiều hóa đơn (1:N, như `DMH103380` có 2 HĐ 1558 & 1559 tổng 6.485.100 đ). Quét đầy đủ toàn bộ hóa đơn từ Odoo và tìm file PDF thật tương ứng.
    - **Đóng gói ZIP đầy đủ**: Nén trọn vẹn cả 2 file PDF hóa đơn vào ZIP (`4_1_...` và `4_2_...`), cam kết 100% file PDF.
    - **Soi nhanh độc lập từng hóa đơn**: Bổ sung nút `👁️ Soi nhanh HĐ 1` và `👁️ Soi nhanh HĐ 2` trực tiếp tại danh mục tệp để kế toán kiểm tra nhanh từng tờ hóa đơn.
- **17/11/2026**:
  - **Bổ Sung PDF Đơn Mua Hàng Có Dấu 2 Bên, Bộ Đôi Chứng Từ Quá Khứ & Cam Kết 100% Tệp PDF Trong Gói Ngân Hàng (`views/tra_cuu_hop_dong.py`, `core/contract_finder.py`)**:
    - **Cơ sở thanh toán đơn hiện tại**: Hỗ trợ nhận diện mẫu Đơn mua hàng (MISA SME / ERP) ký đóng dấu 2 bên của Bên Bán và Bên Mua Bách Liên (như mẫu `DMH103635_CPT.pdf`) làm căn cứ thanh toán nộp ngân hàng. Tự động quét từ thư mục máy tính (`D:\WEB_PORTAL\Hợp đồng & Đơn mua hàng`, `D:\Phiếu Báo Nợ`...) và hỗ trợ kéo thả Upload trực tiếp.
    - **Bộ đôi chứng từ quá khứ**: Ngân hàng yêu cầu chứng minh lịch sử giao dịch thành công bằng CẢ HAI: (1) Hóa đơn GTGT PDF thật đã thanh toán + (2) HĐMB hoặc DMH có dấu 2 bên cũ đi kèm (ví dụ đơn cũ `DMH92565` với hóa đơn `0109879269_C26TYY_00001447.pdf` 12.960.000 đ). Khớp MST nghiêm ngặt loại trừ 100% hóa đơn của nhà cung cấp khác. Hỗ trợ Dropdown chọn đơn cũ và ô Upload bổ sung file scan.
    - **Cam kết 100% file PDF trong ZIP**: Loại bỏ triệt để file `.txt` khỏi file ZIP, chỉ nén đúng các file `.pdf` hợp lệ theo tiêu chuẩn kiểm duyệt của Ngân hàng.
    - **Modal Soi nhanh đa nguồn**: Một popup duy nhất (@st.dialog) hỗ trợ xem nhanh PDF từ Odoo attachment, file máy tính và file tải lên, bóc tách Số đơn hàng/HĐ, ngày lập, Bên bán, Bên mua, MST, Tổng tiền và Dấu 2 bên.
  - **Ra Mắt Module Tra Cứu Hợp Đồng & Tự Động Gom Hồ Sơ Ngân Hàng Cho Đơn Trả Trước (`views/tra_cuu_hop_dong.py`, `core/contract_finder.py`)**:
    - **Nghiệp vụ cốt lõi**: Phục vụ việc giải ngân và duyệt lệnh chuyển tiền tại các ngân hàng đối với các Đơn mua hàng (DMH) cọc hoặc trả trước 100% (DKTT không công nợ) khi chưa có hóa đơn.
    - **Lọc nghiêm ngặt chuẩn Bách Liên**: Áp dụng thuật toán 3 lớp (Tên file, Nội dung PDF `pypdf`, và Note mua hàng Odoo) để **CHỈ LẤY HỢP ĐỒNG THUỘC CÔNG TY CP BÁCH LIÊN (MST 0102110410)**, loại trừ 100% các hợp đồng hoặc đơn hàng thuộc HTECH (như vụ `NA068-B0526/HĐTM/CPT-HTECH`) hoặc bên thứ 3.
    - **3 Tính năng tích hợp**:
      + Tab 1: Tra cứu HĐMB theo mã DMH (hỗ trợ hàng loạt mã).
      + Tab 2: Tra cứu HĐNT theo Nhà cung cấp (bóc tách mã NCC, brand acronym).
      + Tab 3: Gom trọn gói hồ sơ Ngân hàng (HĐMB cũ + Hóa đơn GTGT PDF thật đã thanh toán + HĐNT Bách Liên). Gói ZIP **CHỈ CHỨA CÁC FILE PDF**, tuyệt đối không nén file .txt.
      + Tính năng Soi nhanh (@st.dialog): Bấm nút "👁️ Soi nhanh" để mở modal popup kiểm tra hợp đồng / hóa đơn PDF native, tự động bóc tách số HĐ, ngày ký, bên bán, bên mua, giá trị và kiểm tra MST Bách Liên.
- **16/11/2026**:
  - **Đưa "Phí ngân hàng" & "Lãi vay ngân hàng" Chưa Hạch Toán Vào Nhóm "Cần xử lý" & Tự Động Gợi Ý Định Khoản (`tools/doi_chieu_odoo_misa.py`)**:
    - **Chuyển nhóm nghiệp vụ**: Chuyển `"Phí ngân hàng"`, `"Lãi vay ngân hàng (trích nợ tự động định kỳ)"` và `"Chi phí lãi vay gom tháng (đối chiếu tổng)"` từ `WATCH_GROUPS` (Dòng theo dõi) sang `NEED_GROUPS` (Dòng cần xử lý) và cập nhật thứ tự ưu tiên trong `TODO_ORDER`.
    - **Hiển thị trực quan**: Mọi khoản phí dịch vụ và trích nợ lãi vay đã trừ tiền trên Odoo/sao kê nhưng MISA chưa lập chứng từ (như `HB.0912577083-20261109` phí Homebanking Techcombank 220.000 đ của Bách Liên và ADG, phí SMS Banking ACB 122.100 đ, các lệnh trích lãi khế ước vay/thấu chi...) lập tức hiển thị tại tab và sheet **`Cần xử lý`** với nhãn màu cam `_ORANGE` (`#FCE4D6` / `#843C0C`).
    - **Mở rộng nhận diện Regex**: Bao quát toàn bộ các biến thể thu phí: `THU PHI`, `PHI DICH VU`, `PHI QUAN LY`, `PHI DUY TRI`, `PHI THUONG NIEN`, `SMS BANKING`, `HOMEBANKING`, `FAST E-BANK`.
    - **Gợi ý tự động**: Thêm gợi ý định khoản thông minh tại cột `Gợi ý`:
      + Phí ngân hàng: `"💡 Phí ngân hàng: Lập UNC / Phiếu chi phí dịch vụ Nợ 6425 (hoặc 6427) / Có 112"`.
      + Lãi vay ngân hàng: `"💡 Lãi vay ngân hàng: Kiểm tra khế ước/STK, lập UNC chi phí lãi vay Nợ 635 / Có 112 (hoặc gom vào UNC tổng cuối tháng)"`.
      + UNC gom lãi vay MISA: `"💡 UNC gom lãi vay MISA: Đối chiếu tổng số tiền với các món trích nợ lãi lẻ của ngân hàng trong tháng"`.
- **14/11/2026**:
  - **Bảng Điều Chỉnh Số Dư Sau Giải Trình Động (Excel SUMIFS) & Trực Quan Hóa Hàng Đã Hạch Toán (`core/bank_balance_report.py`)**:
    - **Nâng cấp Sheet 1 (`Báo cáo số dư`)**: Bổ sung nhóm cột `ĐIỀU CHỈNH SAU GIẢI TRÌNH (+/-)` và `CHÊNH LỆCH THỰC TẾ (NET)`. Hỗ trợ **bù trừ thông minh cho giao dịch nhầm TK / nhầm ngày**: Tự động CỘNG (+) ngân hàng thực nhận (`Báo có`/`Báo nợ`) và TRỪ (-) ngân hàng bị vào nhầm (`MISA`), giúp cả 2 ngân hàng đồng thời khớp về 0 đ khi xác nhận.
    - **Tinh gọn & Nâng cấp Sheet 2 (`Giải trình chênh lệch`)**:
      + Bỏ cột `Hướng xử lý` (kế toán phải làm) tĩnh theo yêu cầu của người dùng.
      + Bổ sung cột `Xác nhận điều chỉnh` (Col 10 - J) tích hợp Dropdown Data Validation (`Chưa hạch toán`, `Đã hạch toán`, `Đã hạch toán (khác ngày)`, `Đã hạch toán (nhầm TK)`).
      + Bổ sung cột `Ghi chú giải trình` (Col 11 - K) cho kế toán note lý do tự do.
      + Cài đặt Conditional Formatting: Tự động highlight cả dòng màu xanh pastel mint dịu mắt (`#E6F4EA`) và chữ xanh đậm (`#14532D`) khi chọn `Đã hạch toán`.
- **13/11/2026**:
  - **Khôi Phục & Nâng Cấp Công Cụ Tạo Link Chia Sẻ HTTPS (`tools/share.py`, `tao_link_chia_se.bat`)**:
    - Khôi phục file nhị phân `tools/cloudflared.exe` (55.3 MB) trên đĩa máy tính sau đợt untrack Git, đảm bảo `tao_link_chia_se.bat` hoạt động bình thường.
    - Nâng cấp `tools/share.py`: Tự động tải `cloudflared.exe` từ Cloudflare chính thức nếu phát hiện thiếu file; tự động kiểm tra cổng 8501 và nhắc nhở bật Web nếu chưa chạy; bổ sung shortcut [tao_link_chia_se.bat](file:///D:/WEB_PORTAL/tao_link_chia_se.bat) ở thư mục gốc `D:\WEB_PORTAL`.
  - **Loại Trừ Hàng Mua Trả Lại (`in_refund`/`PXK`) & Chấm Điểm Chống Ghi Đè HĐ Thuế MISA (`core/ft_invoice_matcher.py`)**:
    - **Loại trừ `in_refund`**: Lọc `move_type == 'in_invoice'`, loại bỏ 100% các phiếu trả hàng xuất kho (`PXK...`) bị Odoo gom chung vào `purchase.order.invoice_ids`. Khắc phục triệt để lỗi báo thiếu hóa đơn giả tại `DMH103805` (FT26279D2L4X) và 5 giao dịch tương tự khác.
    - **Chống ghi đè HĐ Thuế**: Nhóm ứng viên theo `matched_move_id` và chấm điểm `_score_tax` theo tên NCC (+15đ/từ) và số tiền (+50đ). Khắc phục triệt để lỗi ghi đè tại `DMH100129` (FT26279FTSG9) bị nhận diện nhầm từ Việt Dũng sang Phúc Anh, tự động khớp và đổi tên file có sẵn `0108370077_C26TVD_1252.pdf` -> `FT26279FTSG9_5.pdf`.
    - **Kết quả rà soát**: Tổng cộng 6 giao dịch `in_refund` và 3 giao dịch ghi đè HĐ thuế trên toàn hệ thống đã được xử lý chuẩn xác. Tỷ lệ đáp ứng hóa đơn tháng 10 đạt **106/111 lệnh chi (95,50%)**, 0 giao dịch thiếu 1 phần.
  - **Bóc Tách Đích Danh DMH & Tờ HĐ Còn Thiếu trong Giao Dịch 1:N, Tự Động Điều Hướng Siêu Liên Kết Đa Tệp (Sheet 2 -> Sheet 3)**:
    - **Bóc tách chi tiết DMH & HĐ thiếu (`core/ft_invoice_matcher.py`, `core/excel_styler.py`)**: Phân rã từng dòng trong `sub_df` đối chiếu với tập file trên đĩa để xác định chính xác danh sách các mục thiếu. Bổ sung cột `DMH còn thiếu` trong `df_need_attention` và file Excel xuất `DANH_SACH_GIAO_DICH_CAN_BO_SUNG_HOA_DON.xlsx`. Cột `Lý do & Hướng xử lý` nêu rõ đích danh: `Mã DMH - Ký hiệu & Số HĐ - NCC - Số tiền [File kỳ vọng]`, giúp kế toán xử lý ngay không cần mở Odoo dò tìm.
    - **Điều hướng siêu liên kết đa tệp (`scripts/build_single_manifest.py`)**: Giải quyết giới hạn Excel chỉ cho phép 1 hyperlink/ô. Tại Sheet 2, nếu giao dịch có nhiều file PDF, ô Tên file hiển thị `🔗 {N} file HĐ (Xem chi tiết Sheet 3)` và gắn link nhảy trực tiếp sang dòng của giao dịch đó tại Sheet 3 (`Chi_Tiet_Tung_Hoa_Don`). Tại Sheet 3, mỗi hóa đơn nằm trên 1 dòng riêng: file có sẵn có link mở trực tiếp, file thiếu hiển thị màu đỏ đậm `(Chưa có file)` kèm nhãn cảnh báo `(⚠️ Thiếu file PDF)` và nền đỏ nhạt `#FEE2E2`. Cột STT tại Sheet 3 có link nhảy ngược lại Sheet 2.
  - **Rà Soát, Dọn Dẹp Toàn Diện Thư Mục Dự Án & Nâng Cấp An Toàn Dữ Liệu**:
    - **Dọn dẹp script debug & log**: Di chuyển toàn bộ script thử nghiệm từ `scratch/` và log cũ `streamlit_server.log` vào `_trash_20261113/` (đã đưa vào `.gitignore`). Xóa bỏ thư mục rỗng `D:\WEB_PORTAL\scratch`.
    - **Nâng cấp bảo mật `.gitignore`**: Chặn triệt để nguy cơ lộ lọt dữ liệu tài chính khi chạy `day_len_github.bat`: cấm commit `*.xlsx`, `*.xls`, `*.pdf`, `*.csv`, `*.docx`, `.env*`, `*.dat`, `*.exe`, `_trash_*/`.
    - **Tối ưu hóa dung lượng Git**: Untrack file nhị phân `tools/cloudflared.exe` (55.3 MB) khỏi Git index (`git rm --cached`) mà vẫn bảo toàn 100% file thực thi vật lý trên đĩa phục vụ `tao_link_chia_se.bat` và `tools/share.py`.
    - **Khử hardcode đường dẫn cá nhân**: Cập nhật `DEFAULT_DOWNLOAD_DIR` trong `core/meinvoice.py` sử dụng `Path.home() / "Downloads" / "HoaDon_meInvoice"` linh hoạt đa môi trường. Khai báo tường minh `numpy>=1.24.0` trong `requirements.txt`.
    - **Đồng bộ hóa tài liệu AI**: Đồng bộ toàn bộ nội dung hướng dẫn `AGENTS.md` giữa thư mục gốc `D:\WEB_PORTAL` và repo con `doichieu_web`.
- **12/11/2026**:
  - **Khắc phục Lỗi Khóa File `PermissionError` & Tự Động Nhận Diện / Bóc Tách PDF Bổ Sung Thủ Công Theo Mã FT**:
    - **An toàn khi Xuất Output (`core/excel_styler.py`, `core/ft_invoice_matcher.py`, `scripts/build_single_manifest.py`, `views/khop_hoadon_ft.py`)**: Bổ sung `safe_save_workbook` và fallback ZIP timestamp (`_capnhat_HHMMSS`), tự động lưu ra file dự phòng và hiện `st.warning` thân thiện nếu Excel đang mở file đích, ngăn hoàn toàn lỗi sập trang Web.
    - **Nhận diện File PDF Thủ Công Khi Odoo Chưa Tạo Bill (`core/ft_invoice_matcher.py`, `core/excel_styler.py`, `scripts/build_single_manifest.py`)**:
      + Bổ sung `find_ft_pdfs_on_disk` và `extract_pdf_invoice_meta` (bóc tách trực tiếp MST, Ký hiệu, Số HĐ, Ngày HĐ, Tổng tiền từ hóa đơn GTGT PDF).
      + Đưa các giao dịch đã có `<Mã_FT>.pdf` trên đĩa (như `FT26302V5TDZ.pdf`, `FT26287GYHYY.pdf`) vào trạng thái hoàn tất ngay lập tức (nâng tỷ lệ tháng 10 lên **104/111 lệnh chi - 93.7%**), điền đủ thông tin vào Bảng kê gửi MSB và Bảng kê đối chiếu (`Đã đủ PDF (Thủ công)`) kèm hyperlink `../Hóa đơn tháng XX/...`.
      + **Đồng bộ cột `Phân loại` Sheet 2 khớp 100% Web Portal (`scripts/build_single_manifest.py`)**: Chuyển các giao dịch `1:N` / `N:1` chưa có file (`0/N`) sang nhãn `Chưa có` (đỏ) và thiếu một phần (`1/2`) sang nhãn `Thiếu 1 phần` (cam), đảm bảo số liệu lọc trên Excel (21 + 1 = 22) khớp tuyệt đối với Web Portal.

- **11/11/2026**:
  - **Động hóa 100% Bảng Kê Đối Chiếu Hóa Đơn MSB, Nhận diện Thu Nợ Lãi Vay & Làm Rõ Ranh Giới Tờ HĐ vs Lệnh Chi**:
    - **Động hóa Toàn diện `BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx` (`scripts/build_single_manifest.py`, `core/ft_invoice_matcher.py`)**:
      + Loại bỏ dữ liệu tĩnh tháng 9 (317 dòng). Chuyển `generate_single_merged_manifest` sang nhận trực tiếp `rows`, `df_mapping` từ file sao kê người dùng tải lên.
      + Tên Sheet 2 tự động sinh theo kỳ thực tế: `Tong_Hop_{len(actual_rows)}_Giao_Dich` (ví dụ `Tong_Hop_119_Giao_Dich`).
      + Dòng 5 (Summary Box) và Sheet 3 (`Chi_Tiet_Tung_Hoa_Don`) tự động tổng hợp số liệu chính xác theo file tải lên: Tổng số lệnh chi, số lệnh chi cần HĐ, số lệnh chi đã hoàn tất 100% HĐ, số file PDF hoàn tất, số lệnh chi cần bổ sung, số lệnh chi miễn trừ (nội bộ/lãi vay) và công thức siêu liên kết tương đối (`=HYPERLINK("Hóa đơn tháng XX/FT....pdf")`).
    - **Tự động Nhận diện Giao dịch Thu Nợ Lãi Vay Ngân Hàng MSB (`core/ft_invoice_matcher.py`)**:
      + Nhận diện các lệnh MSB trích nợ lãi định kỳ qua mã bút toán `AAACT...` và diễn giải `Debit Interest...` / `lãi vay`.
      + Tự động đưa vào nhóm miễn trừ `is_interest` (không yêu cầu hóa đơn VAT mua hàng), giúp giảm số lệnh chi cần HĐ từ 113 xuống 111 (tháng 10/2026), nâng tỷ lệ hoàn thành từ 88.5% lên **90.1% (100 / 111 lệnh chi)** mà không báo thiếu HĐ giả.
    - **Làm Rõ Ranh Giới Nghiệp vụ giữa "Tờ Hóa Đơn" vs "Lệnh Chi Ngân Hàng" (`views/khop_hoadon_ft.py`)**:
      + Giải thích minh bạch sự khác biệt giữa *Tờ hóa đơn đã có trên Odoo/NAS (161/162 tờ)* với *Lệnh chi ngân hàng đã đáp ứng (100/111 lệnh chi)*.
      + **Bước 2 (Kiểm tra NAS)**: Chuẩn hóa nhãn thẻ chỉ số thành *"Tờ HĐ Sẵn Sàng (Odoo)"* (badge *"Tờ HĐ Odoo"*) và *"Tờ HĐ Thiếu Trên NAS"*. Bổ sung Banner cảnh báo: Có bao nhiêu lệnh chi (9 lệnh chi) đã có PO trên Odoo nhưng *chưa được tạo Hóa đơn mua hàng (Vendor Bill)*, hướng dẫn kế toán tạo Bill để Odoo có Ký hiệu & Số HĐ tìm file trên NAS.
      + **Bước 3 (Đổi tên & Đóng gói Output)**: Cập nhật thông báo hoàn tất minh bạch giữa số file PDF đã nhân bản & đổi tên mới (161 file) và số lệnh chi ngân hàng được đáp ứng (100 / 111 lệnh chi, 90.1%), giải trình rõ lý do còn lại 11 lệnh chi cần xử lý (9 đơn chưa tạo Bill trên Odoo + 2 đơn gối đầu/thiếu 1 phần). Tự động hóa thống kê động loại bỏ các số liệu cứng cũ.
    - **Tối ưu hóa Tái Đóng Gói Output & Xóa Cache RAM (`core/ft_invoice_matcher.py`, `views/khop_hoadon_ft.py`)**:
      + Tự động gọi `_pdf_cache.clear()` khi xuất gói output, đảm bảo người dùng bổ sung file thủ công vào thư mục tháng sẽ được hệ thống quét tươi 100%. Nút `📦 Đóng gói trọn bộ hồ sơ Output` phản hồi tức thì tỷ lệ đáp ứng và số file mới.

- **12/11/2026**:
  - **Khử Lệch Chi Giả TK Hoài Phương (DHP), Tinh gọn Giải Trình Chênh Lệch & Chống Ghép Nhầm Hóa đơn (`core/bank_balance_report.py`, `core/partner_classifier.py`)**:
    - **Tính chuẩn `Chi/Thu MISA Quỹ` cho DHP từ kết quả đối chiếu thực tế**: Thay thế điều kiện trùng mệnh giá `q_amt in b_deb_amts` bằng việc trích xuất đúng các `PC/PT` đã đối chiếu với giao dịch ngân hàng từ `df_chi` / `df_thu` (loại bỏ các phiếu tiền mặt thuần túy `100k`, `1.5M` trùng mệnh giá), khử hoàn toàn độ lệch giả `+2,78M / +5,20M` ở cột Chi DHP.
    - **Làm sạch Sheet `Giải trình chênh lệch`**: Loại bỏ các dòng `Phiếu thu/chi Quỹ tiền mặt (không qua ngân hàng)` và dòng `Chưa ghi sổ` bị trùng; bổ sung giải trình chính xác cho **chứng từ Chưa ghi sổ (chữ xanh)** và **Lãi tiền gửi ngân hàng (`Interest amount`)**.
    - **Sắp xếp lại thứ tự `classify_receipt` & chống ghép nhầm số tiền tròn**: Đưa `misa_partner` và `matched_partner_id` lên trước `match_unpaid_invoices` (tránh `84k Micomax` bị ghép nhầm `Panasonic`); chặn ghép nhầm hóa đơn cũ đối với số tiền tròn/nhỏ khi tên người chuyển không khớp (tránh `TRAN THI NGA 3.6M` ghép nhầm `EV FOXCONN`); mở rộng `INTEREST_KW` bắt `"Interest amount"`.

- **10/11/2026**:
  - **Tương thích File Sao kê Thấu chi Tự Tải MSB Internet Banking (IBS Corp) (`core/ft_invoice_matcher.py`, `core/bank_balance_report.py`)**:
    - **Khắc phục lỗi Dimension XML & Truncate của openpyxl**: File tải từ MSB IBS Corp mang thẻ `<dimension ref="A1:I12"/>`, khiến chế độ `read_only=True` tự ngắt sau dòng tiêu đề 12. Giải quyết bằng `ws.reset_dimensions()` và cơ chế fallback tự động nạp DOM `read_only=False`.
    - **Nhận diện Tiêu đề Song ngữ & Ánh xạ Cột Động**: Hỗ trợ tiêu đề song ngữ `STT/NO`, `Ngày giao dịch/Transaction Date`, `Số bút toán/Reference No`, `Diễn giải/Transaction Description`, `Nợ/Debit`, `Có/Credit`... Tự động ánh xạ vị trí cột động, tương thích 100% cả file ngân hàng gửi và file tự tải.
    - **Lọc Bỏ Dòng Tổng Phát Sinh & Chú Thích**: Xử lý an toàn `int(float(str(stt_val).strip()))` để bỏ qua các dòng tổng kết `Tổng phát sinh trong kỳ...` và chú thích in ấn cuối file.
    - **Chuẩn hóa Ngày Giờ & Số Tiền**: Tự động bóc tách ngày từ chuỗi có giờ (`30/10/2026 10:49` -> `30/10/2026`), thiết lập `dayfirst=True` cho `pd.to_datetime` (ngăn lỗi đảo ngày `01/10` thành `10/01`), chuyển đổi số tiền có dấu phẩy phân tách nghìn.
    - **Kết quả Kiểm thử Thực tế**: Đọc trọn vẹn 119/119 giao dịch tháng 10/2026 từ file `ReportIBSCorpAccountStatement_20261110150002.xlsx`, kết nối Odoo sinh 180 dòng mapping và quét khớp 79/162 hóa đơn có sẵn trên ổ chia sẻ IT NAS.
  - **Tự động Nhận diện NCC Hoàn tiền qua Tên Pháp nhân Người chuyển, Bóc tách Mã FT Thanh toán Gốc & Tối ưu Chỉ mục $O(1)$**:
    - **Khắc phục Lệch Nhận diện Luồng Thu giữa Code Sao kê và Tool Tra cứu (`core/partner_classifier.py`, `tools/doi_chieu_odoo_misa.py`)**:
      + **Khớp Tên pháp nhân người chuyển siêu tốc ($O(1)$ <1ms)**: Xây dựng bảng tra cứu chỉ mục nhanh `norm_name_map` (15.736 đối tác) và `core_name_map` (15.468 thương hiệu cốt lõi) từ `partner_directory.json`. Khi STK ngân hàng người chuyển chưa lưu trên Odoo (ví dụ FPT Long Châu chuyển từ STK MB `0913396668899`, trong khi Odoo chỉ lưu STK chính Vietinbank `113002672043`), hệ thống chuẩn hóa tên người chuyển bằng `norm_partner_name` và đối chiếu ngay lập tức với danh bạ. Nếu đối tác là NCC (`sup == 1` hoặc mã `NCC...`), định danh chính xác là **`NCC hoàn tiền`** kèm căn cứ rõ ràng, gợi ý định khoản `Nợ 112 / Có 331`.
      + **Bóc tách Mã FT thanh toán gốc trong Diễn giải**: Phát hiện mã giao dịch gốc `FT2\d{12,14}` trong remark báo Có (ví dụ: `LONGCHAU1 FT26311500120847...` tham chiếu đúng lệnh thanh toán mua hàng `FT26311500120847` trước đó), tự động kết nối luồng hoàn trả đơn hàng.
      + **Học động STK mới (Auto-learning STK)**: Tự động ghi nhớ STK mới vào `bank_map` trong RAM cache khi đã định danh được pháp nhân, giúp các giao dịch tiếp theo nhận diện tức thì $O(1)$.
      + **Hạ độ ưu tiên `flow_category = 'customer'` của Odoo**: Đưa kiểm tra `flow_cat == 'customer'` xuống tầng dự phòng cuối cùng, ngăn Odoo "đánh lừa" kết luận vội vàng trước khi kiểm tra tên đối tác và từ khóa.
    - **Tối ưu hóa Tool Tra cứu Chứng từ (`core/document_tracer.py`)**: Nâng cấp Bước 4.2 tra cứu tên đối tác từ vòng lặp $O(N)$ (70ms) sang tra cứu $O(1)$ (<1ms) qua `norm_name_map`, tăng tốc gấp 70 lần.
    - **Kết quả Thực tế Case `FT26311409269096`**: Nhận diện chuẩn xác 100% `NCC hoàn tiền`, đối tác `[NCC6840] CÔNG TY CỔ PHẦN DƯỢC PHẨM FPT LONG CHÂU`, đưa vào đúng tab **"Cần xử lý"** (nhóm `NCC hoàn tiền chưa có phiếu thu`) để nhắc kế toán lập phiếu thu `NTTK`.

- **09/11/2026**:
  - **Tự động Nhận diện Bút toán Chưa Ghi Sổ (Màu Xanh Lá & Xanh Lam) trên MISA, Phân lập Nhóm Riêng & Không Tính Vào Tổng Chi/Thu**:
    - **Nhận diện chuẩn xác Màu Xanh Lá & Xanh Lam (`is_unposted_color`)**: Tự động phát hiện các chứng từ MISA chưa ghi sổ / bỏ ghi (thường lập trước khi tiền đi) có chữ màu xanh lá (`#008000` / `FF008000` trên MISA SME) hoặc màu xanh lam (`#0070C0` / Theme 4 trên MISA AMIS) qua RGB Hex (`g >= 80` hoặc `b >= 80`), Theme Color Office (Theme 4, 8, 9, 10), và Indexed color (`COLOR_INDEX`).
    - **Không cộng vào Tổng Chi / Tổng Thu**: Loại trừ hoàn toàn bút toán `is_unposted` khỏi `MISA chi (tiền)`, `MISA thu (tiền)` trong `summarize`, `by_day` (`tools/doi_chieu_odoo_misa.py`) và `core/bank_balance_report.py`. Khử sạch các lệch tiền giả khi kế toán lập trước UNC trên MISA nhưng tiền chưa đi qua ngân hàng (ví dụ 6 UNC vận chuyển Hateco 27,5M trên HTECH ngày 07/11).
    - **Trình bày Minh bạch & Bảo toàn 100% ĐẠT**: Liệt kê các bút toán này vào `Chi - Tất cả` / `Thu (Có)` với trạng thái `Chưa ghi sổ`, nhóm `Chưa ghi sổ (Chưa hạch toán trên MISA)` (thuộc `WATCH_GROUPS`), `Chênh lệch = None`. Bảo toàn số liệu (Conservation Check) giữ vững chuẩn tuyệt đối **100% ĐẠT**.
    - **Tự động Phân tích Hai Tình Huống Thực Tế Giữa Odoo & MISA**:
      + **Tình huống 1 (Odoo có tiền trừ, MISA lập phiếu nhưng CHƯA GHI SỔ)**: Odoo đưa vào `Cần xử lý` (`Odoo có – MISA không có`), ghi chú rõ: `"Ngân hàng đã trừ tiền; trên MISA đã lập phiếu <UNC> (<Số_tiền> đ) nhưng CHƯA GHI SỔ (chữ màu xanh) - Kế toán cần vào MISA bấm Ghi sổ"`.
      + **Tình huống 2 (MISA lập phiếu trước, Odoo không có tiền đi)**: MISA đưa vào nhóm `Chưa ghi sổ (Chưa hạch toán trên MISA)` với ghi chú `"Chứng từ MISA chưa ghi sổ (chữ màu xanh, tiền chưa đi qua ngân hàng)"`, không bị đánh là thiếu trên ngân hàng và tổng chi/thu khớp hoàn toàn.
    - **Kết quả Kiểm thử Ngày 07/11/2026**: MSB Chi khớp 100% từng đồng 207.025.984 đ (lệch 0 đ); HTECH Chi khớp 100% 0 đ (lệch 0 đ); Bảo toàn số liệu đạt **100% ĐẠT** (Odoo 68 dòng, MISA 69 dòng; 0 dòng trùng/thiếu).

- **07/11/2026**:
  - **Tối ưu hóa Giao diện Ultra-Wide, Cache Quét NAS & Dọn dẹp Code Vá Nóng**:
    + **Mở rộng Sidebar Liquid Glass (`core/theme.py`)**: Nâng `min-width: 310px !important;` cho thanh bên, chống cắt ngắn tiêu đề menu trên màn hình 21:9 Ultra-Wide.
    + **Tối ưu hóa Cache Quét Ổ chia sẻ IT (`views/khop_hoadon_ft.py`)**: Lưu đệm kết quả quét NAS 3.054 PDF trong `session_state`, loại bỏ độ trễ khi click giao diện. Rút gọn tiêu đề tab thành *"🚀 Khớp HĐ theo mã FT (Ổ IT)"* và *"🔧 meInvoice dự phòng"*.
    + **Dọn dẹp code vá nóng (`views/doi_chieu.py`)**: Dỡ bỏ các khối `importlib.reload` tạm thời, làm sạch mã nguồn.
    + **Bảo toàn Git Tracking**: Đưa 1.259 dòng của `core/bank_balance_report.py` vào Git theo dõi.
  - **Kích hoạt Đối chiếu Chi tiết Từng Dòng Thẻ Tín Dụng Shinhan Visa (`_VS`) (`tools/doi_chieu_odoo_misa.py`)**:
    + Thẻ tín dụng Shinhan (`700001747484-BLIEN_SHIN_VS`) đã được tự động hóa hạch toán chi tiết từng dòng qua Web Portal (`views/shb_to_misa.py` / `core/shinhan_misa.py`), xuất file Excel nhập khẩu MISA theo từng giao dịch riêng lẻ phân loại 6422 (16-WEBSITE, 31-CPCONGTAC). Do đó, MISA không còn ghi nhận gộp theo chu kỳ sao kê.
    + Dỡ bỏ bypass thẻ (`CARD_SUFFIXES = ()`), xóa bỏ nhãn nhóm `Thẻ - ghi gộp`. Mọi giao dịch Odoo chưa có chứng từ MISA được đưa vào `Odoo có – MISA không có` trong tab "Cần xử lý" để kế toán bổ sung chứng từ. Sổ thẻ Shinhan Visa trên bảng tổng hợp được đánh giá kết luận theo chuẩn `OK` hoặc `CẦN XEM`.
    + Kết quả kiểm thử thực tế trên Tháng 10: Khớp 121/123 dòng (78 dòng theo số tiền + đối tác, 39 dòng theo `o_phieu`, 4 dòng số tiền nhiều món), bắt đúng 2 món lệch thực tế (`Green SM` 201k Odoo và `UNC67423` 149k MISA), Conservation Check đạt chuẩn **100% ĐẠT**.
  - **Khắc phục Triệt để Lỗi Số dư đầu kỳ / cuối kỳ bị âm trên Báo cáo số dư (`core/bank_balance_report.py`)**:
    - **Nguyên nhân**: File Odoo xuất theo thứ tự thời gian giảm dần (mới nhất ở trên). Code cũ lấy dòng đầu tiên (thực chất là số dư cuối ngày) gán vào `Số dư đầu kỳ`, sau đó trừ tiếp chi phí phát sinh khiến chi phí bị trừ 2 lần làm số dư cuối kỳ MSB và HTECH bị âm.
    - **Khắc phục qua Graph Transition Resolver (`resolve_balance_chain`)**: Giải mã chuỗi số dư thực tế theo phương trình $B_{\text{after}} = B_{\text{before}} + \text{Thu} - \text{Chi}$, tự động tìm đúng số dư đầu kỳ ($B_{\text{start}}$) và số dư cuối kỳ ($B_{\text{end}}$), hoàn nguyên công thức $\text{Số dư đầu kỳ} = \text{Số dư cuối kỳ} - \text{Thu} + \text{Chi}$.
    - **Kết quả**: MSB đầu kỳ **833.107.772 đ**, cuối kỳ **+370.299.854 đ** (dương chuẩn 100%); HTECH đầu kỳ **166.157.844 đ**, cuối kỳ **+64.997.781 đ** (dương chuẩn 100%, khớp MISA từng đồng). Đã cập nhật file [Bao_cao_so_du_ngan_hang_2026-11-06.xlsx](file:///D:/Users/nv404/Downloads/Bao_cao_so_du_ngan_hang_2026-11-06.xlsx).
  - **Tự động Nhận diện Bán ngoại tệ Đa mã FT (FX) & Khớp hoàn toàn Giao dịch 17.000 USD (06/11)**:
    - **Bóc tách đa mã FT trong Diễn giải Chuyển tiền nội bộ (`tools/doi_chieu_odoo_misa.py`)**: Xây dựng hàm `_extract_ctnb_codes` thay thế `tok.split(';')[0]`, bắt trọn vẹn cả 2 mã FT trước và sau dấu `;` (ví dụ: `FT26310258744834; FT26310258744914 Bán ngoại tệ 17.000USD`).
    - **Thuật toán Khớp Bán ngoại tệ (FX) Toàn diện 3 Chiều**: Tự động ghép chéo mã FT giữa Nợ ngoại tệ (`FT26310258744834`, 17.000 USD) và Có VNĐ (`FT26310258744914`, 432.378.000 đ); xử lý số tiền ngoại tệ kiểu Việt Nam (`_parse_num_flexible`: `17.000` -> `17000`); hỗ trợ đối chiếu qua `partner_acc` đối ứng; hỗ trợ tự động ghép cả khi chỉ có 1 mã FT hoặc chỉ có nội dung chữ.
    - **Chuẩn hóa Số liệu CTNB trên Bảng kiểm soát số dư (`core/bank_balance_report.py`)**: Lấy theo `Số tiền Nợ` / `Số tiền Có` thực tế của từng tài khoản, loại bỏ trượt lệch tiền tệ.
    - **Kết quả Thực tế 06/11/2026**: Phiếu `CTNB01430` khớp 100% Khớp, xóa bỏ hoàn toàn 2 cảnh báo giả trong Cần xử lý (`Ngoại tệ - chưa ghép` và `Chuyển nội bộ - không thấy`), CTNB 0/1 cần xem; Cần xử lý giảm còn 8 dòng thực chất; Bảo toàn số liệu đạt **100% ĐẠT** (Odoo 128 dòng, MISA 114 dòng). Đã xuất các file: `2026-11-06.xlsx`, `2026-11-06 (2).xlsx` và `Bao_cao_so_du_ngan_hang_2026-11-06.xlsx`.
- **06/11/2026**:
  - **Tự động hóa Đối chiếu TK Hoài Phương (DHP - Techcombank), Khớp Lãi vay MSB 167M & Khử lệch Dữ liệu Tháng 10**:
    - **Tự động đối chiếu TK Hoài Phương (`19077100539016-BLIEN@DHP_TCB_TT`)**: Dỡ bỏ bypass `is_dhp(acct)`, cho phép thuật toán đối chiếu trực tiếp ngân hàng DHP với cả MISA Quỹ (243 dòng PC/PT) và MISA Ngân hàng (31 dòng UNC/NTTK). Hỗ trợ nạp file MISA Quỹ qua `--misa-quy` và Web Portal runner.
    - **Phân lập Phiếu chi/thu Quỹ tiền mặt vào `WATCH_GROUPS`**: Nhận diện các phiếu chi/thu tiền mặt thủ quỹ (`PC...`, `PT...`, dòng `Q...`) không phát sinh giao dịch ngân hàng vào nhóm *"Phiếu chi/thu Quỹ tiền mặt (không qua ngân hàng)"*, giữ nguyên dữ liệu trong báo cáo nhưng không làm loãng tab "Cần xử lý".
    - **Ghép thông minh qua `o_phieu` Odoo (Pass 3b)**: Đối soát tự động giữa số phiếu MISA đã lưu trên Odoo (như `PC35390`) với số chứng từ MISA khi khớp đúng số tiền, giúp 109/121 giao dịch Odoo DHP khớp ngay lập tức.
    - **Khớp N UNC Tất toán Khế ước vay (Pass 1b)**: Bổ sung Pass 1b gom N UNC thành 1 cụm khớp đúng số tiền giao dịch Nợ Odoo, khử hoàn toàn lỗi chiếm mã và xóa bỏ 100% 4 dòng "Lệch tiền" giả trên MSB (`H0726299GCBB0JLF` 65,87M và `H0726287DHCLCFH0` 201,2M).
    - **Khớp 100% Lãi vay định kỳ MSB 167 Triệu đồng**: Khớp chính xác chứng từ kế toán MISA `UNC67130` (`167,066,755 đ`) với 42 món ngân hàng MSB tự động trích nợ lãi định kỳ rạng sáng 26/10 (`Thu no vayTo Account 30000...`, tổng `167,066,755 đ`, chênh lệch 0 đ).
    - **Bảo toàn số liệu đạt 100% ĐẠT trên dữ liệu Tháng 10/2026**: Odoo đủ 3.953 dòng, MISA đủ 3.728 dòng; CTNB 0/93 cần xem (100% khớp chắc chắn); Tổng Chi MSB 030 khớp chính xác từng đồng 13.551.753.950 đ (chênh lệch 0 đ); Dòng Cần xử lý giảm từ 284 dòng xuống còn 58 dòng thực chất. Đã xuất 2 file kết quả tháng 10 vào `Downloads`: `DoiChieu_T10_2026.xlsx` và `Bao_cao_so_du_ngan_hang_T10_2026.xlsx`.

- **06/11/2026**:
  - **Chuyển đổi Nguồn Hóa đơn sang Ổ chia sẻ IT NAS & Tinh gọn Quy trình Khớp FT**:
    - **Tích hợp Ổ chia sẻ IT (`\\10.10.100.17\ACC_INV\BLIEN\incoming`)**: Thay thế hoàn toàn thư mục cục bộ `D:\WEB_PORTAL\Hóa đơn đầu vào`, tự động migrate cấu hình `core/secrets_store.py` và bảo toàn kho file PDF đã đổi tên tại `D:\WEB_PORTAL\Trả hóa đơn MSB-TC`. Người dùng có thể xóa an toàn thư mục `Hóa đơn đầu vào` cục bộ.
    - **Bóc tách Tên file Đa định dạng IT NAS (`core/ft_invoice_matcher.py`)**: Nhận diện tức thì chuẩn file IT tải về Odoo (`<MST>_<MẫuSố>_<Series>_<SốHĐ>_<Ngày>_<TênNCC>.pdf`), lập chỉ mục >3.000 file PDF trên ổ NAS trong **0.16s** qua RAM index $O(1)$.
    - **Kiểm tra Số lượng Đơn sẵn sàng trên NAS (`check_invoices_availability_on_nas`)**: Đối chiếu nhanh số hóa đơn có sẵn vs số đơn cần trên sổ phụ ngân hàng, hiển thị tỷ lệ % đáp ứng và xuất danh sách các đơn còn thiếu.
    - **Tinh gọn Giao diện 3 bước (`views/khop_hoadon_ft.py`)**: Bước 1 (Nạp Sổ phụ MSB & Odoo) &rarr; Bước 2 (Kiểm tra HĐ trên Ổ IT NAS, hướng dẫn chạy tải bù trên Odoo `account.meinvoice.wizard` nếu thiếu) &rarr; Bước 3 (Khớp & Đổi tên `<Mã_FT>.pdf`, xuất trọn bộ 3 tệp Output: `Bảng kê MSB.xlsx`, `Hoa_don_MSB.zip`, `BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx`).
  - **Tự động Đối chiếu Giao dịch Bán Ngoại tệ (FX) & Phân lập Tài khoản USD (`tools/doi_chieu_odoo_misa.py`, `core/bank_balance_report.py`)**:
    - Nâng cấp thuật toán `match_ctnb` ghép cặp chuyển nội bộ đa tiền tệ (bán USD thu VND, e.g. `CTNB01429` bán `10,880.6 USD` thu `277,368,255 VND` qua mã GD `FX2630907763`). Bóc tách số tiền USD từ diễn giải MISA và tự động liên kết vế Nợ USD trên Odoo. Trạng thái đạt `Khớp` 100%, khử hoàn toàn giao dịch 10.880,6 USD khỏi danh sách Chi chưa khớp.
    - Phân lập triệt để tài khoản `_USD` khỏi 10 tài khoản VND trọng yếu, tránh cộng nhầm tiền ngoại tệ vào tiền đồng. Giúp số dư và phát sinh Chi MB VND (`951486868`) đạt chuẩn xác tuyệt đối `18.372.433 đ` (chênh lệch Chi = 0 đ, Khớp 100%).
  - **Khắc phục Số liệu Chuyển tiền nội bộ (CTNB) & Tự động Lập Bảng Giải trình Chênh lệch (`core/bank_balance_report.py`, `core/runner.py`)**:
    - **Tích hợp CTNB vào Tổng Phát sinh MISA**: Khắc phục lỗi MISA `Số tài khoản NH = NaN` đối với các chứng từ `CTNB`, tích hợp bảng kết quả `df_nb` đưa `TK chuyển đi (Nợ)` vào Chi MISA (MSB 030 tăng chính xác 200.000.000 đ từ `CTNB01428`, đạt `561.521.571 đ` như hạch toán) và đưa `TK nhận (Có)` vào Thu MISA (Standard Chartered nhận 200.000.000 đ, bù trừ hoàn hảo với Báo có ngân hàng để Khớp Thu 100%).
    - **Tự động Điền Bảng Giải trình Chênh lệch Sheet 2**: Khắc phục lỗi chuỗi `'nan'` trong pandas, nạp toàn diện bảng `chi` và `thu` từ `runner` để bóc tách 100% các khoản chênh lệch: 5 khoản thu MSB (186.082.280 đ), 7 khoản thu MB (618.117.369 đ), 3 khoản thu Shinhan (89.378.802 đ), `UNC68593` (594.000 đ) sửa máy pha cà phê chưa trừ tiền, 3 khoản ghi nợ quốc tế StanChart (173.161.384 đ), phí duy trì MB (10.881 đ), chi TK DHP (80.000 đ). Định dạng ngày `DD/MM/YYYY`, ghi chú nguyên nhân và hướng xử lý chuẩn mực.
- **05/11/2026**:
  - **Báo cáo Kiểm soát Số dư Ngân hàng Hàng ngày & Giải quyết Tài khoản DHP (Bách Liên)**:
    - **Tự động hóa Báo cáo Kiểm soát Số dư 10 Tài khoản Trọng yếu (`core/bank_balance_report.py`)**:
      + Quản lý danh mục 10 tài khoản trọng yếu (VND) của CÔNG TY CỔ PHẦN BÁCH LIÊN (MSB chính, MSB thấu chi, TCB chính, TCB DHP, TCB HTECH, TCB ADG, MB, Shinhan TT, Shinhan Visa, Standard Chartered), loại bỏ ACB và các tài khoản ngoại tệ/tạm ngưng theo đúng yêu cầu điều hành.
      + Bóc tách tự động đa định dạng sao kê ngân hàng gốc (MSB, Techcombank, Shinhan, MBBank, Standard Chartered), xử lý chuẩn hóa số liệu: khử dòng tổng cộng lặp của MSB, chuyển đổi số âm thành dương cho vế Ghi nợ của Techcombank, chuẩn hóa ngày tháng và số dư đầu/cuối kỳ.
      + Chuyển đổi linh hoạt danh sách sao kê tải lên thành định dạng bảng Odoo XML-RPC chuẩn (`bank_statements_to_odoo_format`).
      + Xuất File Excel Báo cáo Số Dư chuẩn mực Kế toán trưởng (`export_daily_balance_excel`) gồm 3 Sheet: (1) Báo cáo số dư (công thức Excel tính tự động khớp mẫu biểu công ty `Bảng kê số dư ngân hàng tháng 10.2026.xlsx`), (2) Giải trình chênh lệch, (3) Chi tiết DHP (NH & Quỹ).
    - **Giải quyết triệt để bài toán Tài khoản DHP (`19077100539016-BLIEN@DHP_TCB_TT`)**:
      + Nhận diện bản chất lưỡng tính Quỹ - Ngân hàng của tài khoản DHP: các khoản chi được kế toán hạch toán ở cả phân hệ Ngân hàng (UNC) và phân hệ Quỹ (PC); các khoản nộp tiền mặt vào TK DHP được hạch toán là Phiếu chi (PC) ở Quỹ nhưng thể hiện là Báo có (Thu) trên sao kê ngân hàng.
      + Đối chiếu chính xác 100% chi phí DHP tháng 10: 123 giao dịch Chi ngân hàng (336.560.747 đ) khớp trọn vẹn với 25 UNC tab Ngân hàng (88.656.345 đ) + 97 PC tab Quỹ (247.904.402 đ), nhận diện chính xác trường hợp gộp 2:1 (`PC35339` = 12.870.000 đ cho 2 lệnh chuyển 6.435.000 đ).
      + Phát hiện 3 chứng từ hạch toán trùng cả UNC/NTTK và PC/PT trên MISA (1.218.240 đ, 2.135.000 đ, 100.000 đ) và 7 khoản thu chưa lên MISA (40.365.307 đ).
    - **Nâng cấp Hệ thống Runner & Giao diện Web (`core/runner.py`, `views/doi_chieu.py`)**:
      + Mở rộng `JobResult` và `run_reconcile` hỗ trợ đa luồng dữ liệu: nạp sao kê tự động từ Odoo hoặc tải lên hàng loạt file Excel sao kê gốc từ các ngân hàng (`bank_files`); nhận đồng thời cả File MISA tab Ngân hàng và File MISA tab Quỹ.
      + Bước 2 (Nguồn sao kê): Thêm tùy chọn tải nhiều file sao kê ngân hàng gốc trực tiếp.
      + Bước 3 (Nguồn MISA): Thiết kế 2 ô kéo thả trực quan: Box 1 (File MISA tab Ngân hàng - Bắt buộc) & Box 2 (File MISA tab Quỹ - Tùy chọn).
      + Màn hình kết quả: Trưng bày Bảng Kiểm Soát Số Dư 10 Tài Khoản Trọng Yếu ngay đầu trang với 4 thẻ KPI tổng hợp (Tổng số dư, Tổng Thu, Tổng Chi, Tỷ lệ Khớp/Lệch), kèm nút bấm chính `📥 Tải Báo cáo Số dư (Excel Kế toán trưởng)`.
- **04/11/2026**:
  - **Nâng cấp Liquid Glass cho Tabs, Mở rộng Ultra-Wide 21:9 & Chuẩn hóa Tiêu đề UI**:
    - **Liquid Glass Tabs Dock & Panels (`core/theme.py`)**: Tái thiết kế toàn bộ hệ thống `[data-baseweb="tab-list"]` thành dock kính mờ bo tròn, tab đang chọn phát sáng viền cam `#FF5A1F` dạ quang ấm áp. Bọc `[data-baseweb="tab-panel"]` trong thẻ kính Liquid Glass bán trong suốt chống lẫn vào Live Wallpaper. Nâng độ rộng tối đa `max-width` lên `min(1480px, 94vw)` tối ưu cho màn hình Ultra-Wide 21:9.
    - **Chuẩn hóa Tiêu đề & Mô tả ngắn gọn (`core/registry.py` & cả 7 views)**: Đưa toàn bộ tên gọi công cụ và mô tả về ngôn ngữ kế toán thông thường, ngắn gọn, dễ hiểu: *Tổng quan, Tra cứu chứng từ, Khớp hóa đơn theo mã FT, Đối chiếu Odoo - MISA, Kiểm tra ghi chú PO, Tách phiếu báo nợ MSB, Sao kê Shinhan -> MISA*.
    - **Sửa lỗi & Tối ưu hiệu năng**: Sửa icon Sidebar kính lúp bị tàng hình của Tra cứu (`core/pixel_icons.py`); xóa mã FT gán cứng mặc định trong ô tìm kiếm 360° (`views/tra_cuu_chung_tu.py`); xử lý an toàn chống lỗi `IndexError` khi xóa ngày (`views/doi_chieu.py`); sửa màu chữ chìm `#475569` (`views/khop_hoadon_ft.py`); tối ưu hóa tìm PDF hóa đơn bằng RAM index $O(1)$ (<2ms) (`core/document_tracer.py`); bổ sung model Gemini chính thức (`gemini-2.5-flash`, `2.0`, `1.5`) vào fallback (`core/hr_appraisal.py`); bổ sung `pillow` vào `requirements.txt`.
- **02/11/2026**:
  - **Tự động hóa Đánh giá nhân sự hàng tháng (HR Appraisal - Odoo Mẫu số 97) tích hợp Gemini AI Copilot**:
    - **Xây dựng module lõi `core/hr_appraisal.py`**:
      + Tự động quét số liệu nghiệp vụ thực tế trong tháng: Quét thư mục `D:\Phiếu Báo Nợ` (ví dụ tháng 10: 20 ngày công, 1.747 lượt PO, 1.709 mã DMH, 87,3 đơn/ngày, 11,2 tỷ đồng); truy vấn Odoo XML-RPC lấy giờ công timesheet `PJ2728`, đơn gấp `TASK_GAP` và số hóa đơn meInvoice MSB khớp theo FT.
      + Tích hợp trực tiếp Google Gemini API (`gemini-3.1-flash-lite`, `gemini-3.5-flash-lite`, `gemini-3.8-flash`) với cơ chế Multi-Model Auto-Fallback. Áp dụng Few-shot Prompting dựa trên văn phong phiếu mẫu `DG1980` của nhân viên Lê Quốc An (`NV404`) để tự động sinh câu trả lời cho cả 10 câu hỏi (3 Phần).
      + Tích hợp Smart Fallback Template đảm bảo luôn sinh bản nháp ngay cả khi không có mạng/API Key.
      + Dựng bảng HTML table 2 cột tương thích 100% với `hr.appraisal.template` 97 và trường `employee_feedback` của Odoo.
      + Đồng bộ 1-click lên Odoo XML-RPC: Tạo mới / cập nhật `hr.appraisal`, hỗ trợ đăng phản hồi gửi Quản lý (`employee_feedback_published = True`) và trả đường link mở trực tiếp phiếu Odoo.
    - **Bảo mật Gemini API Key bằng Windows DPAPI (`core/secrets_store.py`)**: Mã hóa an toàn tại `APPDATA/odoo_doichieu/gemini_key.dat`.
    - **Tích hợp giao diện trực tiếp trên Dashboard (`views/home.py`)**:
      + Bộ chọn tháng/năm linh hoạt (tự gợi ý tháng vừa qua nếu đầu tháng).
      + 4 Metric cards trực quan tổng quan tháng (Ngày công, PO chi, Tiền chi, Giờ công Odoo).
      + Nút bấm `⚡ AI Gemini Phân tích & Soạn nháp`.
      + Hiển thị thẻ card câu hỏi chuyên nghiệp với viền cam thương hiệu `#FF5A1F` (`FULL_QUESTIONS`), liệt kê đầy đủ toàn bộ câu hỏi lớn và câu hỏi con chi tiết (Câu 1.1, Câu 2.1-2.6, 3.1-3.2, 4.1...).
      + 4 Tabs trực quan xem trước & chỉnh sửa câu trả lời (Phần 1: Công việc, Phần 2: Văn hóa, Phần 3: Bình chọn đồng nghiệp tặng sao ⭐, Tùy chọn & AI Key).
      + AI tinh chỉnh / viết lại linh hoạt: Nút `⚡ AI Soạn lại Phần [1/2/3]` và expander `✨ Yêu cầu AI viết lại riêng mục này` dưới từng câu hỏi trong cả 10 câu.
      + Khắc phục triệt để lỗi web tự động reload mỗi vài phút: Thiết lập `fileWatcherType = "none"` trong `config.toml` và dọn dẹp các tiến trình ngầm xung đột.
      + Khắc phục lỗi AI viết lại không hiển thị: Xây dựng hàm đồng bộ Streamlit widget state `set_single_answer` và `set_form_answers`, cập nhật tức thì trên text area và hiển thị `st.toast`.
      + Tự động bóc tách & nạp câu trả lời từ phiếu đã có trên Odoo: `extract_answers_from_feedback_html`, tự động nhận diện phiếu cũ (như `DG1980` tháng 9) và bổ sung nút `🔄 Nạp từ Odoo`.
      + Thanh hành động lưu/cập nhật Odoo kèm link trực tiếp.
  - **Tự động xử lý Kế toán gõ nhầm mã FT (`UNC67211`) & Tối ưu hóa Entity Similarity 2 chiều**:
    - Nhận diện ca `UNC67211` (Phú Thịnh, 19.800 đ) bị copy nhầm mã `FT26299038995009` của `UNC67210` (VKTech). Nâng cấp `entity_sim` trong `tools/doi_chieu_odoo_misa.py` hỗ trợ so khớp bao hàm 2 chiều (`name_sim(no, nm, "contain")`), giúp tên viết tắt trên sao kê ngân hàng (`CTY TNHH MTV SX VA KD PHU THINH`) khớp 100% với tên pháp nhân đầy đủ trên MISA.
    - Hệ thống tự động ghép `UNC67211` với mã đúng `FT26299009460684` theo số tiền và đối tác, ghi chú cảnh báo minh bạch trên báo cáo, giảm dòng cần xử lý `n_need` từ 25 xuống còn **24 dòng**, bảo toàn số liệu giữ vững 100% ĐẠT.
  - **Tự động đối chiếu Khế ước vay MB/MSB & Phân lập TK DHP (tab Quỹ MISA)**:
    - **Khảo sát cơ chế trừ tiền MB/MSB & Hạch toán MISA**: MB dùng tiền tố `LD...`, trừ lãi lẻ dồn dập ngày 25-28; MSB dùng STK vay `30000...` hoặc thấu chi. Kế toán MISA hạch toán gốc 1:1 hoặc 1:N theo PO, còn lãi hàng chục món lẻ được gom thành 1 UNC tổng cuối tháng (MB: `UNC67141`, MSB: `UNC67130`). Nâng cấp regex `loan_re`, xử lý ghép 1:N gốc, và tự động đưa các món lãi định kỳ vào `WATCH_GROUPS`.
    - **Phân lập các khoản chi TK DHP (`19077100539016-BLIEN@DHP_TCB_TT`)**: Do TK DHP hạch toán ở tab Quỹ (tiền mặt) trên MISA nên file xuất tab Ngân hàng không có UNC đối ứng. Tự động nhận diện `is_dhp`, chuyển toàn bộ chi TK DHP vào nhóm theo dõi `Chi TK DHP (hạch toán tab Quỹ MISA)`, tạo Tab riêng `"Chi TK DHP (n)"` trên UI Web và Sheet riêng `"Chi TK DHP (tab Quỹ)"` trong Excel.
    - **Hiệu quả thực tế**: Dòng cần xử lý `n_need` giảm từ 136 xuống 25 dòng (**giảm 81.6%** công sức rà soát thủ công); Bảo toàn số liệu (Conservation Check) giữ vững **100% ĐẠT** (Odoo 1.000 dòng, MISA 840 dòng, 0 dòng trùng/thiếu).
  - **Truy vết ngược Hóa đơn bán ra Odoo (Reverse Invoice Tracing) cho giao dịch ẩn người chuyển**:
    - Giải quyết dứt điểm các giao dịch báo có ngân hàng NAPAS 24/7 bị ẩn/cắt thông tin người chuyển (`beneficiary_acct_name = False`, `beneficiary_acct_no = False`), điển hình khoản `59.985.000đ` (FINGER COTS, VALVE).
    - Triển khai thuật toán truy vết ngược tại Lớp 1B trong `core/partner_classifier.py`:
      + Khớp số HĐ trong diễn giải (`HD 6711`, `Inv 6711`...) xử lý cả trả 100% và trả 1 phần (`[1 Phần HĐ]`).
      + Khớp chính xác số tiền `amount_total` với 7.186 hóa đơn bán ra Odoo (`account.move` loại `out_invoice`, trạng thái chưa thanh toán). Kết hợp lọc token tên khách hàng và tháng thanh toán.
      + Khớp số nợ còn lại `amount_residual` khi khách hàng thanh toán đợt sau / tất toán nợ tồn.
    - Tạo tệp đệm `tools/invoice_directory.json` (1.5 MB, nạp 20ms) kèm hàm tự động làm mới `update_invoice_directory`.
    - Đồng bộ hiển thị: tự động điền `[Mã_KH] Tên KH (Truy vết từ HĐ ...)` vào cột "Người thụ hưởng / chuyển" và "Người hưởng/chuyển (Odoo)" trên Sao kê Odoo và Đối chiếu MISA; hiển thị chứng cứ minh bạch trong "Căn cứ nhận diện"; định khoản gợi ý chi tiết Nợ 112 / Có 131 trong tab Cần xử lý.
    - Sửa `sys.path` trong `tools/odoo_lay_giaodich.py` đảm bảo chạy CLI từ mọi nơi; bảo toàn số liệu 100% ĐẠT.
  - **Tối ưu hóa hiệu năng & UI (Phase 1)**:
    - Loại bỏ `importlib.reload(...)` trong `app.py` và `views/shb_to_misa.py` giúp tránh reload lặp và giảm tải CPU.
    - Caching phiên meInvoice qua `st.session_state` trong `views/khop_hoadon_ft.py`, loại bỏ hoàn toàn HTTP GET ping meInvoice mỗi khi bấm nút / gõ phím.
    - Bổ sung in-memory mtime cache cho `_load_disk_cache()` trong `core/timesheet_kpi.py`, tránh đọc và parse file JSON 448 KB khi refresh trang.
    - Vector hóa tìm kiếm giao dịch trong `views/doi_chieu.py` thay thế vòng lặp `apply(..., axis=1)`, lọc tức thì trên các cột nghiệp vụ trọng điểm.
    - Gỡ theo dõi file video nền lớn `wallpaper/klee.mp4` (18.7 MB) trên Git index (`git rm --cached`) theo đúng `.gitignore`.
  - **Dọn dẹp mã nguồn thừa & Quy hoạch legacy (Phase 2)**:
    - Tạo thư mục `legacy/` kèm `legacy/README.md`.
    - Di chuyển 3 script CLI cũ (`tools/khop_hoadon_theo_ft.py`, `tools/lay_sao_ke_odoo.py`, `tools/tai_hoadon_meinvoice.py`) và view cũ `views/tai_hoadon_meinvoice.py` sang `legacy/`.
    - Xóa các file batch CLI thừa (`chay_khop_hoadon_ft.bat`, `chay_lay_sao_ke_odoo.bat`, `chay_tai_hoadon_meinvoice.bat`).
- **31/10/2026**:
  - **Tự động nhận diện 2 luồng Thu: NCC hoàn tiền vs Khách hàng thanh toán**:
    - Xây dựng module lõi `core/partner_classifier.py` với thuật toán nhận diện 5 lớp: (0) Khử nhiễu nội bộ & lãi NH, (1) Khớp chính xác STK ngân hàng đối tác `res.partner.bank`, (2) Đối chiếu đối tác Odoo/MISA theo `supplier_rank` và `customer_rank`, (3) Bóc tách mã Đơn mua hàng `DMH`/`PO` và từ khóa hoàn tiền (`hoàn trả`, `back tiền`, `trả tiền thừa`, `hủy đơn`...), (4) Khớp MST và chuẩn hóa tên pháp nhân, (5) Xử lý đối tác 2 chiều.
    - Tạo tệp đệm `tools/partner_directory.json` gồm 6.886 STK và 16.437 đối tác Odoo, nạp bộ nhớ chỉ trong 36ms.
    - Cập nhật `tools/odoo_lay_giaodich.py` và `tools/doi_chieu_odoo_misa.py`: Thêm 2 cột `Luồng thu` và `Căn cứ nhận diện` vào sheet `Thu (Có)` và `Giao dịch`.
    - Tự động nhận diện các khoản NCC hoàn tiền chưa hạch toán trên MISA, đưa vào nhóm `NCC hoàn tiền chưa có phiếu thu` và ưu tiên hiển thị ở tab **Cần xử lý** kèm định khoản gợi ý chi tiết `Nợ 112 / Có 331 (hoặc giảm chi phí/1388)`.
  - **Sửa lỗi công cụ đẩy code GitHub (`day_len_github.bat`)**: Sửa lỗi mã hóa ký tự UTF-8 và CRLF trên Windows khiến cửa sổ CMD bị thoát ngay lập tức; tái cấu trúc script không dùng khối `(...)` lồng nhau; tạo bản sao chạy nhanh tại thư mục gốc `D:\WEB_PORTAL\day_len_github.bat` và `chay_web.bat`.
  - **Lấy dữ liệu hạch toán trực tiếp từ Odoo & Đối chiếu tự động 100%**:
    - **Không cần tải file MISA thủ công**: Cập nhật `core/runner.py` và `views/doi_chieu.py` cho phép trích xuất chứng từ MISA trực tiếp từ Odoo model `account.payment` (BAWithDraw - UNC, BADeposit - NTTK) qua XML-RPC.
    - **Đối chiếu 1-click**: Bổ sung chế độ `⚡ Bắt đầu đối chiếu tự động (100% từ Odoo)` tự động kéo cả 2 nguồn từ Odoo và chạy đối chiếu trọn gói.
    - **Tích hợp từ điển 40 tài khoản ngân hàng**: Tạo `tools/guid_taikhoan.json` ánh xạ 100% GUID sang tài khoản ngân hàng thực tế, loại bỏ triệt để lỗi `(chưa rõ TK)`.
    - **Tự động ghép chuyển tiền nội bộ Odoo**: Bổ sung cơ chế auto-pairing cặp Nợ - Có nội bộ công ty trong `match_ctnb`, ghép tự động 144 cặp (48,1 tỷ đồng), giữ kiểm tra bảo toàn số liệu 100% ĐẠT.
- **30/10/2026**:
  - **Đóng gói trọn bộ hồ sơ đầu ra (Output Package) cho Ngân hàng MSB & Đối chiếu nội bộ**:
    - **Xuất Bảng kê hóa đơn gửi MSB chuẩn 1:1 theo template**: Viết hàm `export_msb_bank_statement_excel` (`core/excel_styler.py`) xuất file `Bảng kê hóa đơn <tháng-năm> - MSB.xlsx` khớp từng cột, màu vàng `#FFFF00`, gom nhóm theo mã FT và công thức `=D-F` tự động.
    - **Nén hóa đơn gửi kèm email**: Viết hàm `create_monthly_invoices_zip` (`core/ft_invoice_matcher.py`) nén toàn bộ PDF hóa đơn của thư mục tháng thành `Hoa_don_<tháng-năm>_MSB.zip`.
    - **Rút gọn Phân loại trong Bảng kê đối chiếu**: Cập nhật `scripts/build_single_manifest.py` dùng ký hiệu ngắn gọn `1:1`, `1:N`, `N:1`, `Nội bộ`, `Chưa có` cho file `BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx`.
    - **Quy hoạch thư mục đầu ra `Trả hóa đơn MSB-TC\output`**: Viết hàm `export_complete_output_package` đóng gói cả 3 tệp hồ sơ trực tiếp vào thư mục `D:\WEB_PORTAL\Hóa đơn đầu vào\Trả hóa đơn MSB-TC\output`.
    - **Tích hợp giao diện Bước 3 (`views/khop_hoadon_ft.py`)**: Tự động sinh package khi đổi tên, thêm nút đóng gói độc lập, hiển thị 4 nút tải và mở thư mục Explorer, nhận diện file output sẵn có trên đĩa.
  - **Phân loại hóa đơn theo tháng & Cơ chế lọc bỏ qua đơn đã có (Bước 3)**:
    - Bổ sung hàm `extract_month_subfolder()`: Tự động phân loại file PDF hóa đơn theo tháng giao dịch (`Hóa đơn tháng 9`, `Hóa đơn tháng 10`...) bên trong thư mục `Trả hóa đơn MSB-TC`.
    - Cơ chế **bỏ qua (skip) đơn đã có sẵn**: Khi quét hoặc xuất lại Bước 3 nhiều lần, hệ thống nhận diện file đã tồn tại và tự động bỏ qua trong vài mili-giây, không đọc lại PDF hay sao chép đè.
    - **Chỉ bổ sung các đơn chưa có**: Chỉ lọc tìm kiếm trong kho meInvoice các mã FT thực sự còn thiếu.
    - Tự động gom và di chuyển toàn bộ 298 file PDF từ thư mục gốc vào đúng thư mục `Hóa đơn tháng 9`.
    - Hợp nhất Bảng kê đối chiếu Master thành 1 file duy nhất `BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx` (3 sheets), cập nhật công thức Hyperlink mở file PDF trỏ trực tiếp vào thư mục tháng.
- **29/10/2026**:
  - **Tối ưu hình nền Ultra-Wide 21:9 & Tùy chỉnh độ tối viền nền**: Chuyển sang hiển thị toàn màn hình native tràn viền chuẩn tỷ lệ Ultra-Wide 21:9; tích hợp thanh trượt tùy chỉnh độ tối viền nền (`sidebar_darkness_control`) trực quan từ 0% đến 100% trên Sidebar; giảm độ tối lớp phủ đen overlay mặc định chỉ còn 0%-15% giúp hình nền sáng rõ rực rỡ và các thẻ glassmorphism trong trẻo.
  - **Nâng cấp Tách Phiếu Báo Nợ & Quản lý RAM**: Bỏ popup modal trong `tach_dmh.py`, tự động mở và cưỡng chế làm nổi thư mục Explorer lên màn hình (SendKeys ALT bypass), bỏ checkbox thừa; thêm nút "Xóa RAM / Làm mới phiên" trong `doi_chieu.py`, `khop_hoadon_ft.py`, `tach_dmh.py`.
  - **Tối ưu hóa hiệu năng (Nhóm 1 & Nhóm 2)**: Chuyển Live Wallpaper sang `/app/static/` HTTP streaming (giảm 11MB payload), bỏ `importlib.reload`, sửa vòng lặp $O(N^2)$ quét đĩa trong `tach_dmh.py`, nâng cấp `openpyxl` `read_only=True` và cache mtime thư mục PDF.
  - Dọn sạch các file rác AI (`patch_manifest.py`, `doi_chieu_odoo_misa.py.bak`).
  - Chuyển `mermaid-diagram.svg` vào `docs/diagrams/workflow_khop_ft.svg`.
  - Cập nhật thuật toán khử trùng lặp STAN và phân hệ lương trong `tools/doi_chieu_odoo_misa.py`.
  - Nâng cấp `day_len_github.bat` thành công cụ tự động commit & push thông minh.
  - Thiết lập tài liệu chuẩn hóa `AGENTS.md` và `CHANGELOG.md`.
- **28/10/2026**:
  - Tích hợp module `core/excel_styler.py` định dạng Excel xuất khẩu chuẩn kế toán.
  - Bổ sung hàm `analyze_transaction_status(...)` trong `core/ft_invoice_matcher.py` để phân loại 5 trạng thái lệnh chi và xuất file danh sách các giao dịch cần bổ sung hóa đơn.
- **27/10/2026**:
  - Hoàn thiện tính năng tải hàng loạt meInvoice qua Token và tự động lưu mật khẩu DPAPI.
- **26/10/2026**:
  - Khởi tạo dự án & commit ban đầu lên GitHub.
