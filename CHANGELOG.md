# NHẬT KÝ THAY ĐỔI DỰ ÁN (CHANGELOG)

Tài liệu này ghi nhận toàn bộ lịch sử thay đổi, nâng cấp và tinh chỉnh tính năng trong dự án **ACC-toolbox (Hộp đồ nghề kế toán - Web Portal)**. Các AI Agent và lập trình viên cần tham khảo trước khi thực hiện chỉnh sửa mã nguồn.

---

## [2026-11-19] - Xử Lý Triệt Để Trường Hợp Đơn Hàng Chưa Có File PDF Hóa Đơn Cũ & Khắc Phục Lỗi AttributeError NoneType (`views/tra_cuu_hop_dong.py`, `core/contract_finder.py`)

- **Bối cảnh & Lỗi phát sinh**:
  - Khi tra cứu đơn mua hàng `102881` (thuộc NCC `[NCC10123] CÔNG TY CỔ PHẦN ĐIỆN TỬ 179`), hệ thống báo lỗi đỏ: `Lỗi gom hồ sơ: 'NoneType' object has no attribute 'get'`.
  - **Nguyên nhân gốc rễ**:
    1. NCC này có 11 đơn mua hàng quá khứ và 10 hóa đơn trên Odoo, nhưng trên máy tính kế toán tại thời điểm tra cứu chưa có sẵn file PDF scan thật của các hóa đơn này (`pdf_count == 0`).
    2. Thuật toán tự động tìm đơn tốt nhất trước đây nếu không tìm thấy file PDF nào trên máy sẽ để `selected_past_po = None`.
    3. Tại dòng tạo bản giải trình giao dịch (`manifest_text`), câu lệnh `{selected_past_po.get('amount_total', 0):,.0f} VND` gọi trực tiếp `.get()` trên `None`, gây ra `AttributeError`.
- **Các giải pháp & nâng cấp đã thực hiện**:
  1. **Bổ Sung Cơ Chế Fallback Đơn Quá Khứ Tốt Nhất Khi Chưa Có File PDF**:
     - Nếu trong kho máy tính chưa có sẵn file PDF hóa đơn nào, hệ thống không bỏ cuộc hay để trống `selected_past_po`, mà tự động chọn đơn quá khứ tốt nhất (ưu tiên đơn đã có hóa đơn Odoo posted và ngày đặt hàng mới nhất, ví dụ `DMH91155`).
     - Trích xuất thông tin hóa đơn Odoo liên quan (`C26TYY-00007714_2F819B2B`) và hiển thị trạng thái `🟠 Chưa có file PDF trên máy` để kế toán biết chính xác tờ hóa đơn nào cần tải lên bổ sung.
  2. **Bọc Phòng Thủ 100% An Toàn Cho Biến `None`**:
     - Tại `contract_finder.py`: Kiểm tra an toàn trước khi truy xuất giá trị đơn quá khứ (`past_val_str`), tên đơn (`past_name_str`) và hợp đồng (`past_c_name_str`).
     - Tại `views/tra_cuu_hop_dong.py`: Bọc an toàn `(Đơn {past_po['name'] if past_po else ''})` tại mục 3 chứng từ đối chứng, tránh lỗi khi hiển thị.
  3. **Tối Ưu Dropdown Lựa Chọn Đơn Quá Khứ**:
     - Kiểm tra nếu nhà cung cấp chưa có đơn quá khứ nào (`not po_choices`), hiển thị thông báo hướng dẫn nhẹ nhàng thay vì kích hoạt Selectbox rỗng gây lỗi Streamlit.
     - Cập nhật nhãn trạng thái HĐ GTGT linh hoạt (`ĐÃ THANH TOÁN HOÀN TẤT` vs `CHƯA CÓ DỮ LIỆU HÓA ĐƠN`).

## [2026-11-18] - Thu Thập Trọn Vẹn Tất Cả Hóa Đơn (1:N) Của Đơn Quá Khứ & Soi Nhanh Từng Hóa Đơn Trong Gói Ngân Hàng

- **Thu Thập & Đóng Gói Toàn Bộ Hóa Đơn Của Đơn Đối Chứng (`core/contract_finder.py`, `views/tra_cuu_hop_dong.py`)**:
  - **Bối cảnh & Yêu cầu**:
    + Đối với một số đơn mua hàng trong quá khứ (như `DMH103380` giá trị 6.485.100 đ của CPT), nhà cung cấp xuất **2 hóa đơn GTGT** cộng lại đúng bằng giá trị đơn hàng: HĐ 1558 (4.422.600 đ) và HĐ 1559 (2.062.500 đ).
    + Trước đây hệ thống chỉ lấy 1 hóa đơn đầu tiên (`p_invs[0]`), dẫn đến thiếu sót hóa đơn thứ 2 khi nộp ngân hàng.
    + Người dùng yêu cầu hệ thống phải luôn lấy **đủ tất cả các hóa đơn** của đơn hàng và cho phép bấm nút **Soi nhanh** xem trực tiếp cả 2 hóa đơn một cách tiện lợi.
  - **Các Cải Tiến Đã Triển Khai**:
    1. **Thu Thập Danh Sách Toàn Diện Hóa Đơn (`get_po_invoice_items`)**:
       - Quét toàn bộ `invoice_ids` của đơn hàng trên Odoo, lọc trạng thái `move_type == 'in_invoice'` và `state == 'posted'`.
       - Tự động tìm kiếm file PDF gốc của từng hóa đơn trên máy tính (`find_local_invoice_file`), xác nhận trạng thái tồn tại file (`has_pdf`).
       - Sắp xếp hóa đơn theo ngày tháng và số thứ tự tăng dần.
    2. **Xếp Hạng Đơn Quá Khứ Ưu Tiên Tuyệt Đối Đơn Đủ 100% File PDF Hóa Đơn**:
       - Thuật toán tự động ưu tiên các PO quá khứ có **đủ 100% file PDF thật của tất cả các hóa đơn** cấu thành (như `DMH103380` đủ cả 2 file `0109879269_C26TYY_00001558.pdf` và `0109879269_C26TYY_00001559.pdf`).
    3. **Đóng Gói ZIP Đầy Đủ Từng Hóa Đơn (100% PDF)**:
       - Khi đơn có 1 hóa đơn: Đặt tên `4_LichSu_HoaDon_GTGT_{inv}.pdf`.
       - Khi đơn có nhiều hóa đơn (1:N): Đánh số thứ tự rõ ràng `4_1_LichSu_HoaDon_GTGT_{inv1}.pdf`, `4_2_LichSu_HoaDon_GTGT_{inv2}.pdf`... Đảm bảo không bỏ sót bất kỳ hóa đơn nào trong file ZIP nộp ngân hàng.
    4. **Giao Diện Trực Quan & Soi Nhanh Từng Hóa Đơn Riêng Biệt**:
       - Card 2 hiển thị rõ: `• Hóa đơn GTGT cũ: 2 hóa đơn (Tổng: 6.485.100 đ) | 🟢 Đủ 2/2 file PDF gốc`.
       - Danh mục tệp 4 phân rã thành từng dòng con cho từng hóa đơn (kèm số tiền và ngày tháng).
       - Mỗi dòng hóa đơn đều có nút riêng biệt: **`👁️ Soi nhanh HĐ 1`** và **`👁️ Soi nhanh HĐ 2`** giúp kế toán kiểm tra tức thì từng tờ hóa đơn trước khi tải gói ZIP.

## [2026-11-17] - Bổ Sung File PDF DMH Có Dấu 2 Bên, Bộ Đôi Chứng Từ Quá Khứ & Cam Kết 100% Tệp PDF Trong Gói Ngân Hàng

- **Nâng Cấp Toàn Diện Module Hồ Sơ Ngân Hàng Cho Đơn Trả Trước (`core/contract_finder.py`, `views/tra_cuu_hop_dong.py`)**:
  - **Bối cảnh & Yêu cầu Bổ sung**:
    + Người dùng phản hồi: Trong file ZIP nộp ngân hàng trước đó vẫn còn sót file `.txt`, yêu cầu **loại bỏ 100% file `.txt`, chỉ giữ lại các file `.pdf`** (Hóa đơn và Hợp đồng/DMH).
    + Đối với Đơn mua hàng được search (như `DMH103635`): Kế toán cần có **file PDF Đơn mua hàng có dấu 2 bên (Bên Bán & Bên Mua Bách Liên)** để làm cơ sở thanh toán chứng minh cho ngân hàng duyệt chi.
    + Đối với đơn hàng trong lịch sử (như `DMH92565`): Ngân hàng yêu cầu phải có **CẢ BỘ ĐÔI**: (1) Hóa đơn GTGT PDF thật đã thanh toán VÀ (2) Hợp đồng mua bán hoặc Đơn mua hàng có dấu 2 bên cũ đi kèm.
  - **Các Cải Tiến & Giải Pháp Đã Triển Khai**:
    1. **Bổ Sung Nhận Diện "Đơn Mua Hàng Có Dấu 2 Bên" (`extract_contract_quick_meta`)**:
       - Hỗ trợ toàn diện mẫu in Đơn mua hàng kế toán (MISA SME / ERP) bên cạnh Hợp đồng kinh tế:
         * Bóc tách chính xác: Số đơn hàng (`DMH103635`), Ngày lập (`11/11/2026`), Bên bán (CPT), Bên mua (Bách Liên), MST (`0102110410`), Tổng tiền thanh toán (`55.724.760 đ`).
         * Nhận diện con dấu & chữ ký: Bắt cặp `ĐẠI DIỆN BÊN MUA` và `ĐẠI DIỆN BÊN BÁN` (`has_two_parties_sign = True`).
       - Tự động định danh loại chứng từ: `Đơn mua hàng có dấu 2 bên` vs `Hợp đồng mua bán` vs `Hợp đồng nguyên tắc`.
    2. **Mở Rộng Tìm Kiếm Cục Bộ & Tích Hợp Kéo Thả Upload (`find_local_contract_or_dmh`)**:
       - Quét tự động thư mục chứng từ máy tính: `D:\WEB_PORTAL\Hợp đồng & Đơn mua hàng`, `D:\Phiếu Báo Nợ`, `D:\WEB_PORTAL\Hóa đơn đầu vào`, Downloads...
       - Tìm thấy ngay file mẫu `DMH103635_CPT.pdf` (246 KB) đã lưu trong thư mục cục bộ!
       - Bổ sung ô Upload kéo thả trực tiếp trên giao diện: Cho phép kế toán tải lên file PDF DMH có dấu mới, hệ thống tự động lưu vào kho và cập nhật ngay vào gói hồ sơ.
    3. **Bộ Đôi Chứng Từ Quá Khứ & Khớp Hóa Đơn Nghiêm Ngặt Theo MST NCC (`find_local_invoice_file`)**:
       - Khắc phục triệt để lỗi khớp nhầm hóa đơn: Bổ sung điều kiện kiểm tra nghiêm ngặt MST. Nếu tên file có MST khác với MST của NCC (vd MST CPT `0109879269` vs `0105815592`), hệ thống loại trừ ngay lập tức.
       - Tự động nhận diện chính xác file Hóa đơn GTGT gốc thật của `DMH92565`: `D:\WEB_PORTAL\Hóa đơn đầu vào\melInvoice 01_09-30_09\0109879269_C26TYY_00001447.pdf` (12.960.000 đ).
       - Bổ sung hộp chọn Dropdown cho phép kế toán linh hoạt chuyển đổi giữa các đơn mua hàng cũ của NCC (như `DMH92565`, `DMH103380`...).
       - Cung cấp ô Upload file PDF DMH có dấu / HĐMB cũ cho đơn quá khứ nếu đơn đó chưa có file scan trên hệ thống.
    4. **Cam Kết Gói ZIP 100% File PDF (0 File TXT)**:
       - Đảm bảo trong `build_bank_advance_pack` và `zipfile.ZipFile`, mọi tệp thêm vào đều có đuôi `.pdf` (`if not fname.lower().endswith(".pdf"): continue`).
       - Bản tóm tắt giải trình chỉ hiển thị trên giao diện Web qua Streamlit Expander, tuyệt đối không tạo hoặc nén file `.txt` vào ZIP.
       - Cấu trúc 4 tệp PDF chuẩn trong file ZIP:
         * `1_CoSoThanhToan_DMH103635_CoDau.pdf` (Cơ sở thanh toán đơn hiện tại).
         * `2_HDNT_BachLien_NCC4862.pdf` (Hợp đồng nguyên tắc Bách Liên).
         * `3_LichSu_DMH92565_CoDau.pdf` (HĐMB / DMH có dấu giao dịch quá khứ).
         * `4_LichSu_HoaDon_GTGT_0109879269_C26TYY_00001447.pdf` (Hóa đơn GTGT gốc giao dịch quá khứ).
    5. **Nâng Cấp Modal Soi Nhanh Đa Nguồn (`preview_universal_pdf_modal`)**:
       - Một modal duy nhất hỗ trợ soi nhanh tức thì cho: Tệp Odoo attachment, Tệp máy tính (Local Path), và Tệp vừa tải lên (Bytes).

## [2026-11-16] - Đưa "Phí ngân hàng" & "Lãi vay ngân hàng" Vào Nhóm "Cần xử lý" & Tự Động Gợi Ý Định Khoản

- **Chuyển "Phí ngân hàng" & "Lãi vay ngân hàng" từ `WATCH_GROUPS` sang `NEED_GROUPS` (`tools/doi_chieu_odoo_misa.py`)**:
  - **Bối cảnh & Vấn đề**: 
    + Giao dịch ngân hàng trừ phí dịch vụ tự động (như `HB.0912577083-20261109` - Phí Homebanking Techcombank 220.000 đ của Bách Liên và ADG, phí SMS Banking ACB 122.100 đ...).
    + Giao dịch ngân hàng tự động trích nợ lãi định kỳ (như các lệnh `Debit Interest`, `THU LAI THAU CHI`, trích lãi MSB, MB...) và các UNC gom chi phí lãi vay trên MISA chưa khớp tổng.
    + Trước đây tool xếp 2 nhóm này vào `WATCH_GROUPS` (Dòng theo dõi) nên không hiển thị ở tab "Cần xử lý", dẫn đến kế toán dễ bỏ sót hoặc thắc mắc vì sao chênh lệch không thấy nhắc xử lý.
  - **Giải pháp Nâng cấp**:
    + Chuyển `"Phí ngân hàng"`, `"Lãi vay ngân hàng (trích nợ tự động định kỳ)"` và `"Chi phí lãi vay gom tháng (đối chiếu tổng)"` từ `WATCH_GROUPS` sang `NEED_GROUPS`.
    + Đảm bảo mọi khoản phí và trích lãi ngân hàng chưa hạch toán đều lập tức xuất hiện tại tab **`Cần xử lý`** trên Web Portal và sheet **`Cần xử lý`** trong file Excel đối chiếu.
    + Thêm các nhóm này vào danh sách thứ tự ưu tiên `TODO_ORDER`.
    + Đổi màu hiển thị sang màu cam `_ORANGE` (`FCE4D6` / `843C0C`) đồng bộ với nhóm các giao dịch cần lập chứng từ bổ sung (`Thuế/hải quan chưa có UNC`, `Khế ước vay chưa có UNC`).
    + Mở rộng biểu thức chính quy (regex) nhận diện phí ngân hàng bao quát mọi trường hợp: `THU PHI`, `PHI DICH VU`, `PHI QUAN LY`, `PHI DUY TRI`, `PHI THUONG NIEN`, `SMS BANKING`, `HOMEBANKING`, `FAST E-BANK`.
    + Bổ sung gợi ý hạch toán thông minh tự động tại cột Gợi ý:
      * Phí ngân hàng: `"💡 Phí ngân hàng: Lập UNC / Phiếu chi phí dịch vụ Nợ 6425 (hoặc 6427) / Có 112"`.
      * Lãi vay trích nợ lẻ: `"💡 Lãi vay ngân hàng: Kiểm tra khế ước/STK, lập UNC chi phí lãi vay Nợ 635 / Có 112 (hoặc gom vào UNC tổng cuối tháng)"`.
      * UNC gom lãi vay MISA: `"💡 UNC gom lãi vay MISA: Đối chiếu tổng số tiền với các món trích nợ lãi lẻ của ngân hàng trong tháng"`.

## [2026-11-14] - Nâng Cấp Bảng Điều Chỉnh Số Dư Sau Giải Trình Động (Excel SUMIFS) & Trực Quan Hóa Hàng Đã Hạch Toán (Soft Mint Green)

- **Động Hóa Công Thức Bảng Điều Chỉnh Số Dư Ngân Hàng (`core/bank_balance_report.py`)**:
  - **Bối cảnh & Nhu cầu**: Khi đối chiếu ngân hàng, có nhiều giao dịch thực tế kế toán đã hạch toán (hoặc hạch toán vào sổ quỹ DHP, hạch toán nhầm tài khoản, lệch thời điểm) nhưng thuật toán đối chiếu chưa nhận diện tự động được. Khi xuất Báo cáo số dư nộp Kế toán trưởng, việc Bảng chính vẫn báo đỏ lệch hàng chục triệu/trăm triệu gây khó khăn cho việc giải trình và theo dõi rủi ro thực tế.
  - **Giải pháp Nâng cấp Sheet 1 (`Báo cáo số dư`)**:
    + Bổ sung nhóm cột **`ĐIỀU CHỈNH SAU GIẢI TRÌNH (+)`**: Cột `Thu điều chỉnh (+)` (M) và `Chi điều chỉnh (+)` (N), sử dụng công thức động `=SUMIFS('Giải trình chênh lệch'!$F:$F, 'Giải trình chênh lệch'!$C:$C, $B{r}, 'Giải trình chênh lệch'!$E:$E, "Thu*", 'Giải trình chênh lệch'!$J:$J, "*Đã hạch toán*")`.
    + Bổ sung nhóm cột **`CHÊNH LỆCH THỰC TẾ (NET)`**: Cột `Thu lệch ròng` (O) và `Chi lệch ròng` (P) tự động bù trừ độ lệch ban đầu với số tiền đã được xác nhận giải trình.
    + Bổ sung cột **`Tình trạng sau giải trình`** (Q): Động hóa bằng công thức `=IF(AND(ABS(O{r})<1, ABS(P{r})<1), IF(AND(ABS(K{r})<1, ABS(L{r})<1), "🟢 Khớp 100%", "🟢 Khớp sau giải trình"), "🔴 Còn lệch thực tế")`.
    + Thêm công thức tổng cộng tại Dòng Tổng kết cho cả cột điều chỉnh và chênh lệch ròng, kèm nhãn đánh giá tổng quát: `"🟢 TOÀN BỘ ĐÃ KHỚP"` / `"🔴 CÒN CHÊNH LỆCH THỰC TẾ"`.
    + Bổ sung Conditional Formatting cho Sheet 1: Tự động đổi màu ô Tình trạng và Chênh lệch ròng khi người dùng thao tác ở Sheet 2.

- **Tinh Gọn & Trực Quan Hóa Sheet 2 (`Giải trình chênh lệch`) (`core/bank_balance_report.py`)**:
  - **Bỏ cột `Hướng xử lý`**: Loại bỏ cột "kế toán phải làm" tĩnh theo yêu cầu của người dùng để bảng thông thoáng, tập trung vào bản chất giao dịch.
  - **Bổ sung cột `Xác nhận điều chỉnh` (Col 10 - J)**: Tích hợp **Data Validation Dropdown** với các lựa chọn: `Chưa hạch toán`, `Đã hạch toán`, `Đã hạch toán (khác ngày)`, `Đã hạch toán (nhầm TK)`. Mặc định khi xuất file là `Chưa hạch toán`.
  - **Bổ sung cột `Ghi chú giải trình` (Col 11 - K)**: Dành riêng cho kế toán note tự do lý do nghiệp vụ (ví dụ: *Khoản của chi, đang hạch toán; Hạch toán nhầm TK; PC35503 ngày 10/11...*).
  - **Trực quan hóa Highlight dòng đã hạch toán (Conditional Formatting)**:
    + Cài đặt luật định dạng có điều kiện tự động: `=ISNUMBER(SEARCH("Đã hạch toán", $J5))`.
    + Khi kế toán chọn hoặc nhập bất kỳ trạng thái nào có chứa `"Đã hạch toán"`, **toàn bộ dòng từ cột A đến K lập tức chuyển sang màu nền xanh pastel mint dịu mắt (`#E6F4EA`) và chữ xanh đậm (`#14532D`)**, giúp phân biệt rõ ràng các giao dịch đã xử lý xong mà vẫn êm mắt, chuyên nghiệp và chuẩn mực thẩm mỹ tài chính.

## [2026-11-13] - Loại Trừ Chứng Từ Trả Hàng (in_refund / PXK) & Chống Ghi Đè Hóa Đơn Thuế MISA (Chấm Điểm Thông Minh)

- **Khôi Phục & Nâng Cấp Công Cụ Tạo Link Chia Sẻ HTTPS (`tools/share.py`, `tao_link_chia_se.bat`)**:
  - **Nguyên nhân**: Khi thực hiện untrack `cloudflared.exe` khỏi Git index để giảm dung lượng repo, lệnh checkout/merge của Git đã xóa file thực thi vật lý `tools/cloudflared.exe` khỏi thư mục làm việc, khiến `tao_link_chia_se.bat` báo lỗi `Không tìm thấy cloudflared.exe`.
  - **Khắc phục & Nâng cấp**:
    + Khôi phục nguyên vẹn file nhị phân `tools/cloudflared.exe` (55.3 MB) về thư mục `tools/` (được `.gitignore` bảo vệ tuyệt đối, không bị commit hay đẩy lên GitHub).
    + Nâng cấp `tools/share.py`: Bổ sung cơ chế tự động tải `cloudflared.exe` trực tiếp từ máy chủ Cloudflare nếu máy người dùng bị thiếu; bổ sung kiểm tra cổng 8501 và cảnh báo thân thiện nếu Web Portal chưa bật; xử lý ngắt tiến độ và dọn dẹp tiến trình an toàn khi đóng cửa sổ.
    + Tạo shortcut [D:\WEB_PORTAL\tao_link_chia_se.bat](file:///D:/WEB_PORTAL/tao_link_chia_se.bat) ở cấp gốc giúp bấm đúp tạo link chia sẻ trực tiếp mà không cần mở thư mục con.

## [2026-11-10] - Tự động Nhận diện NCC Hoàn tiền qua Tên Pháp nhân Người chuyển, Bóc tách Mã FT Thanh toán Gốc & Tối ưu Chỉ mục $O(1)$

- **Khắc phục Lệch Nhận diện Luồng Thu giữa Code Sao kê và Tool Tra cứu (`core/partner_classifier.py`, `tools/doi_chieu_odoo_misa.py`)**:
  - **Bối cảnh nghiệp vụ**: Khi Nhà cung cấp (NCC) chuyển tiền hoàn lại (do hết hàng, hủy đơn, thừa tiền...) từ một số tài khoản ngân hàng phụ (ví dụ FPT Long Châu chuyển từ STK MB `0913396668899`, trong khi Odoo chỉ lưu STK chính Vietinbank `113002672043`), engine cũ chỉ tra cứu STK trong `bank_map` nên bị trượt. Ngoài ra, Odoo tự động gán nhãn `flow_category = 'customer'` cho các món tiền vào (báo Có), và nội dung chuyển khoản tự động của NCC thường trích dẫn mã FT của lệnh thanh toán gốc (ví dụ `LONGCHAU1 FT26311500120847...`) thay vì các từ khóa tiếng Việt thông thường. Hậu quả là engine sao kê phân loại nhầm thành *"Khách hàng thanh toán"*.
  - **Nâng cấp Thuật toán Phân loại 5 Lớp (`core/partner_classifier.py`)**:
    + **Lớp 1A - Khớp Tên pháp nhân người chuyển siêu tốc ($O(1)$ <1ms)**:
      Xây dựng bảng tra cứu chỉ mục nhanh `norm_name_map` (15.736 đối tác) và `core_name_map` (15.468 thương hiệu cốt lõi) từ `partner_directory.json` trong `load_partner_directory`.
      Chuẩn hóa tên người chuyển bằng hàm `norm_partner_name` (bỏ dấu tiếng Việt, mở rộng viết tắt thông dụng: `CTY`, `CP`, `TNHH`, `DP`, `MTV`, `SX`, `TM`, `DV`, `XD`, `TT`, `CN`, `TC`, `XNK`, `KHQT`...).
      Nếu tên người chuyển khớp với NCC trong danh bạ (`sup == 1` hoặc mã `NCC...`), hệ thống lập tức định danh là **`luong_thu = "NCC hoàn tiền"`**, ghi rõ căn cứ tên đối tác và mã FT gốc.
    + **Bóc tách Mã FT thanh toán gốc trong Diễn giải**: Phát hiện cấu trúc mã giao dịch `FT2\d{12,14}` xuất hiện trong nội dung báo Có. Tự động nhận diện mối liên kết giữa lệnh hoàn tiền và lệnh chi mua hàng trước đó của Bách Liên.
    + **Học động Số tài khoản mới (Auto-learning STK)**: Khi một STK mới chuyển tiền đến và khớp được với pháp nhân NCC/KH qua tên, hệ thống tự động ghi nhớ cặp `(STK, Partner)` vào `bank_map` trong RAM cache, giúp tất cả các giao dịch tiếp theo của STK này được nhận diện tức thì $O(1)$ theo STK.
    + **Hạ độ ưu tiên của trường `flow_category` Odoo**: Chuyển nhánh kiểm tra `flow_cat == 'customer'` xuống tầng dự phòng cuối cùng (Lớp 7B), ngăn không cho Odoo "đánh lừa" kết luận vội vàng trước khi kiểm tra tên đối tác và từ khóa.
  - **Tối ưu hóa Tốc độ Tra cứu Chứng từ (`core/document_tracer.py`)**:
    + Nâng cấp Bước 4.2 tra cứu tên đối tác từ vòng lặp $O(N)$ (70ms) sang tra cứu trực tiếp qua bảng chỉ mục `norm_name_map` và `core_name_map` $O(1)$ (<1ms), tăng tốc độ tra cứu gấp 70 lần.
  - **Kết quả Kiểm thử trên Case Thực tế `FT26311409269096`**:
    + Nhận diện chính xác 100%: `luong_thu = "NCC hoàn tiền"`, `can_cu = "Khớp tên pháp nhân người chuyển của NCC ([NCC6840] CÔNG TY CỔ PHẦN DƯỢC PHẨM FPT LONG CHÂU) + Diễn giải trích dẫn mã FT thanh toán gốc FT26311500120847"`, gợi ý hạch toán `Nợ 112 / Có 331`.
    + Đưa giao dịch vào đúng tab **"Cần xử lý"** (nhóm `NCC hoàn tiền chưa có phiếu thu`) để nhắc kế toán kiểm tra đơn mua `DMH102939` và lập phiếu thu `NTTK`.

## [2026-11-09] - Tự động Nhận diện Bút toán Chưa Ghi Sổ (Màu Xanh Lá & Xanh Lam) trên MISA, Phân lập Nhóm Riêng & Không Tính Vào Tổng Chi/Thu

- **Nhận diện Toàn diện Bút toán Chưa Ghi Sổ qua Màu Sắc (`tools/doi_chieu_odoo_misa.py`, `core/bank_balance_report.py`)**:
  - **Bối cảnh nghiệp vụ**: Trên phần mềm kế toán MISA (SME / AMIS), các chứng từ tạm lập hoặc bỏ ghi (chưa ghi sổ / draft / unposted) thường xuất hiện khi kế toán tạo trước phiếu chi/thu nhưng tiền chưa thực đi tại ngân hàng. MISA thể hiện trực quan các dòng này bằng chữ **Màu Xanh Lá** (`#008000` / `FF008000`) trên MISA SME hoặc **Màu Xanh Lam** (`#0070C0` / `#0000FF` / Theme 4) trên MISA AMIS. Khi xuất ra file Excel (`Thu__chi_tien.xlsx`), các dòng này vẫn được xuất ra. Nếu nạp cả vào tính tổng sẽ làm đội chi phí MISA và tạo ra chênh lệch giả với sao kê ngân hàng.
  - **Nâng cấp Thuật toán Nhận diện Đa Sắc Màu (`is_unposted_color`)**:
    + **Xanh lá (Green - chuẩn mặc định MISA SME)**: Phát hiện thành phần Green vượt trội (`g >= 80 and g > r + 20 and g > b + 15`), nhận diện chuẩn xác mã màu `FF008000` của MISA SME.
    + **Xanh lam (Blue - chuẩn MISA AMIS / Office Accent 1)**: Phát hiện thành phần Blue vượt trội (`b >= 80 and b > r + 20 and b >= g - 25 and r < 160`), bao quát `#0070C0`, `#0000FF`, `#0563C1`, `#4472C4`...
    + **Theme Color & Indexed Color**: Hỗ trợ Theme 4, Theme 8, Theme 9, Theme 10 (`tint < 0.85`) và đối chiếu bảng mã chuẩn `COLOR_INDEX` của openpyxl.
    + Không nhận nhầm màu Đen thông thường (`#000000` / Theme 1) của các chứng từ đã ghi sổ chính thức.
  - **Quét Tốc độ cao bằng openpyxl (`get_unposted_excel_rows`)**: Mở file Excel `read_only=True` và `data_only=True` (<0.15s), quét font color và fill color của 20 cột đầu, trả về tập các chỉ số dòng Excel có màu xanh.
  - **Nhận diện Dự phòng qua Cột Trạng Thái (`is_unposted_row_by_col`)**: Nhận diện các giá trị `Chưa ghi sổ`, `Bỏ ghi`, `Chưa ghi`, `Draft`, `Unposted`, `False`, `0`.

- **Tách Lập Trạng Thái Riêng & Không Tính Vào Tổng Chi/Thu (`tools/doi_chieu_odoo_misa.py`)**:
  - **Không cộng vào Tổng Chi / Tổng Thu**:
    + Trong `summarize` (Bảng tóm tắt theo tài khoản) và `by_day` (Bảng phát sinh theo ngày / theo ngày x tài khoản), lọc sạch các dòng `is_unposted == True` ra khỏi `mc` và `mt`.
    + Trong `core/bank_balance_report.py`, `load_misa_file` lọc sạch dòng chưa ghi sổ.
    + Kết quả: Tổng Chi MISA trên báo cáo phản ánh chính xác 100% số tiền đã ghi sổ thực tế, không bị đội thêm số tiền của các phiếu tạm lập.
  - **Trình bày Minh bạch trên Sheet "Chi - Tất cả" và "Thu (Có)"**:
    + Trạng thái: `Chưa ghi sổ`.
    + Nhóm: `Chưa ghi sổ (Chưa hạch toán trên MISA)` (được khai báo vào `WATCH_GROUPS` nên không làm loãng tab `Cần xử lý`).
    + `Chênh lệch (MISA - Odoo) = None` để không làm sai lệch chỉ số chênh lệch.
    + Bảo toàn số liệu (Conservation Check) giữ vững chuẩn tuyệt đối **100% ĐẠT** vì mỗi chứng từ chưa ghi sổ vẫn có mặt với đầy đủ `Dòng MISA (file)`.

- **Tự động Phân tích Hai Tình Huống Thực Tế Giữa Odoo & MISA**:
  - **Tình huống 1 (Odoo có tiền trừ, MISA đã lập phiếu nhưng CHƯA GHI SỔ)**:
    + Thuật toán đối soát tự động giữa giao dịch Odoo chưa khớp và tập chứng từ chưa ghi sổ (`mc_unp` / `mt_unp`) theo mã giao dịch hoặc theo (số tiền + ngày gần nhau + đối tác).
    + Giao dịch Odoo được đưa vào tab `Cần xử lý` (`Odoo có – MISA không có`), kèm ghi chú hướng dẫn hành động cụ thể cho kế toán:
      `"Ngân hàng đã trừ tiền; trên MISA đã lập phiếu <Số_CT> (<Số_tiền> đ) nhưng CHƯA GHI SỔ (chữ màu xanh) - Kế toán cần vào MISA bấm Ghi sổ"`.
  - **Tình huống 2 (MISA lập phiếu trước, Odoo không có tiền đi qua ngân hàng)**:
    + Điển hình như các UNC lập khoán hoặc tạm tính (ví dụ 6 UNC vận chuyển Hateco `UNC68741-UNC68746` tổng 27,516,100 đ trên tài khoản HTECH ngày 07/11/2026).
    + Các phiếu này được liệt kê tại `Chi - Tất cả` với nhóm `Chưa ghi sổ (Chưa hạch toán trên MISA)` và ghi chú `"Chứng từ MISA chưa ghi sổ (chữ màu xanh, tiền chưa đi qua ngân hàng)"`.
    + KHÔNG bị báo lỗi `MISA có – Odoo không có` (không tính là thiếu tiền ngân hàng).
    + Tổng Chi tài khoản HTECH ngày hôm đó trên MISA là 0 đ, khớp hoàn toàn với sao kê ngân hàng 0 đ (chênh lệch 0 đ)!

- **Kết quả Kiểm thử Thực tế trên Dữ liệu Ngày 07/11/2026**:
  - **HTECH TCB (`19029780266669-HTECH_TCB_TT`)**: Chi ngân hàng 0 đ, Chi MISA 0 đ &rarr; **Khớp 100% (Chênh lệch 0 đ)**; toàn bộ 6 UNC xanh lá Hateco (27,5M) được cách ly an toàn vào nhóm Chưa ghi sổ.
  - **MSB (`03001010124882-BLIEN_MSB_TT`)**: Chi ngân hàng 207.025.984 đ, Chi MISA 207.025.984 đ &rarr; **Khớp 100% từng đồng (Chênh lệch 0 đ)**; 2 UNC xanh lá `UNC68796` (627k) và `UNC68795` (385k) được cách ly an toàn.
  - **Bảo toàn Số liệu (Conservation Check)**: **100% ĐẠT** (Odoo đủ 68 dòng, MISA đủ 69 dòng; mỗi dòng xuất hiện đúng 1 lần). Tab Cần xử lý rút gọn về đúng 1 dòng thực chất (NCC8074 hoàn tiền 1,595,000 đ chưa lập phiếu thu).

## [2026-11-07] - Tự động Nhận diện Bán ngoại tệ Đa mã FT (FX), Đối chiếu Chi tiết Thẻ Shinhan Visa & Tối ưu UI Ultra-Wide

- **Tối ưu hóa Giao diện Ultra-Wide, Cache Quét NAS & Dọn dẹp Code Vá Nóng**:
  - **Mở rộng Sidebar Liquid Glass (`core/theme.py`)**: Thiết lập `min-width: 310px !important;` cho `[data-testid="stSidebar"]` và content bên trong, giúp các tiêu đề tiếng Việt (*Khớp hóa đơn theo mã FT, Đối chiếu Odoo - MISA, Kiểm tra ghi chú PO...*) hiển thị trọn vẹn, không bị co cụm hoặc cắt ngắn thành `...` trên màn hình Ultra-Wide 21:9.
  - **Tối ưu hóa Cache Quét Ổ chia sẻ IT (`views/khop_hoadon_ft.py`)**: Bổ sung bộ nhớ đệm `nas_check_cache_key` trong `session_state` cho hàm `check_invoices_availability_on_nas`. Không quét lại 3.054 file PDF qua mạng nội bộ SMB mỗi khi bấm widget, đưa thời gian phản hồi giao diện về dưới 10ms. Tinh gọn tên 2 tab thành *"🚀 Khớp HĐ theo mã FT (Ổ IT)"* và *"🔧 meInvoice dự phòng"*.
  - **Dọn dẹp code vá nóng (`views/doi_chieu.py`)**: Gỡ bỏ khối `importlib.reload(runner)` và `importlib.reload(bank_balance_report)` tạm thời, trả lại cấu trúc import sạch sẽ.
  - **Theo dõi Git đầy đủ cho Module Báo cáo Số dư (`core/bank_balance_report.py`)**: Đưa 1.259 dòng mã nguồn Bảng kiểm soát số dư 10 tài khoản trọng yếu vào Git tracking.

- **Kích hoạt Đối chiếu Chi tiết Từng Dòng Thẻ Tín Dụng Shinhan Visa (`_VS`) (`tools/doi_chieu_odoo_misa.py`)**:
  - **Bối cảnh nghiệp vụ**: Thẻ tín dụng Shinhan (`700001747484-BLIEN_SHIN_VS`) hiện đã được tự động hóa hạch toán chi tiết từng dòng qua tab "Hạch toán thẻ Shinhan" trên Web Portal (`views/shb_to_misa.py` / `core/shinhan_misa.py`), xuất file Excel nhập khẩu MISA theo từng giao dịch riêng lẻ phân loại tiểu khoản chi phí 6422 (16-WEBSITE, 31-CPCONGTAC). Do đó, MISA không còn ghi nhận gộp một cục theo sao kê chu kỳ thẻ.
  - **Dỡ bỏ bypass thẻ (`CARD_SUFFIXES = ()`)**: Chuyển đổi toàn bộ quy trình đối chiếu thẻ `_VS` sang đối chiếu chi tiết từng dòng phát sinh như một tài khoản ngân hàng bình thường.
  - **Xóa bỏ phân loại tự động vào `Thẻ - ghi gộp`**: Các món Odoo chi thẻ chưa có chứng từ MISA sẽ được đưa vào đúng nhóm `Odoo có – MISA không có` trong tab "Cần xử lý" (với ghi chú *"Ngân hàng đã trừ tiền nhưng MISA chưa có UNC"*) để kế toán nhận biết và bổ sung chứng từ trên MISA.
  - **Đánh giá kết luận sổ thẻ bình thường**: Sổ thẻ Shinhan Visa trên bảng tổng hợp được đánh giá kết luận theo tiêu chuẩn chuẩn mực kế toán `OK` (nếu khớp toàn bộ) hoặc `CẦN XEM` (nếu còn dòng chưa khớp), thay vì ép cứng nhãn `THẺ (ghi gộp)`.
  - **Kết quả Kiểm thử trên Dữ liệu Tháng 10**:
    + 121/123 dòng chi thẻ tự động khớp chính xác 100% (78 dòng theo số tiền + đối tác thực thể, 39 dòng theo số phiếu MISA `o_phieu` trên Odoo, 4 dòng theo số tiền nhiều món).
    + Bắt đúng 2 dòng chênh lệch thực tế cần xử lý: 1 dòng Odoo `Green SM` (201.000 đ) chưa có UNC trên MISA, và 1 dòng MISA `UNC67423` (149.283 đ) chưa có giao dịch Odoo (chênh lệch thực tế đúng -51.717 đ).
    + Kiểm tra bảo toàn (Conservation Check): Giữ vững chuẩn tuyệt đối **100% ĐẠT** (Odoo đủ 3.953 dòng, MISA đủ 3.485 dòng, 0 dòng trùng/thiếu).

- **Tự động Bóc tách Đa mã FT trong Diễn giải Chuyển tiền nội bộ (`tools/doi_chieu_odoo_misa.py`)**:
  - **Khắc phục triệt để lỗi cắt chuỗi sau dấu chấm phẩy**: Trước đây `tok` sử dụng `split(";")[0]` dẫn đến việc nếu diễn giải MISA chứa 2 mã FT độc lập cho 2 vế Nợ/Có (ví dụ: `FT26310258744834; FT26310258744914 Bán ngoại tệ 17.000USD`), mã FT thứ hai bị bỏ qua hoàn toàn.
  - Xây dựng hàm `_extract_ctnb_codes` trích xuất đầy đủ toàn bộ mã giao dịch ngân hàng chuẩn (`FT...`, `FX...`, `LD...`, chuỗi alphanumeric dài) ở cả 2 vế trước và sau dấu chấm phẩy, đồng thời lọc sạch stopwords tiếng Việt không dấu.
- **Thuật toán Khớp Bán ngoại tệ (FX) Toàn diện 3 Chiều (`tools/doi_chieu_odoo_misa.py`)**:
  - **Khớp trực tiếp theo Mã FT chéo**: Khi phiếu MISA ghi cả mã Nợ (TK USD) và mã Có (TK VNĐ), hệ thống tự động nhận diện vế VNĐ (`credit = 432,378,000 đ`) và ghép ngay vế USD (`debit = 17,000 USD`) có mã `FT26310258744834` trên tài khoản ngoại tệ `19129780266019-HTECH_TCB_TT_USD`.
  - **Khắc phục lỗi phân tích số tiền ngoại tệ kiểu Việt Nam (`_parse_num_flexible`)**: Xử lý trường hợp kế toán ghi dấu chấm hàng nghìn như `17.000USD` (trước đây hàm `replace(',', '.')` biến thành `17.0 USD` thay vì `17,000 USD`). Hàm mới linh hoạt hỗ trợ cả dạng số nguyên phân cách nghìn (`17.000` -> `17000`) lẫn số lẻ thập phân (`10880.6` -> `10880.6`).
  - **Hỗ trợ đối chiếu đối ứng qua tài khoản đối tác (`partner_acc`)**: Tự động so khớp tài khoản đích giữa 2 bút toán Odoo (`19029780266669` <-> `19129780266019`).
  - **Tự động ghép vế FX độc lập (Pass 1b & 2b_fx)**: Hỗ trợ tự động bắt cặp ngay cả khi diễn giải MISA chỉ ghi 1 trong 2 mã FT, hoặc chỉ ghi nội dung `Bán ngoại tệ 17.000USD` mà không có mã FT.
- **Khắc phục Triệt để Lỗi Số dư đầu kỳ / cuối kỳ bị âm trên Báo cáo số dư (`core/bank_balance_report.py`)**:
  - **Nguyên nhân gốc rễ**: File giao dịch Odoo xuất theo thứ tự thời gian giảm dần (giao dịch mới nhất ở trên cùng). Hàm tính số dư cũ lấy nhầm số dư của dòng đầu tiên (thực chất là số dư cuối ngày - closing balance) gán vào biến `Số dư đầu kỳ`. Sau đó công thức lại tiếp tục trừ đi tổng phát sinh Chi trong ngày, dẫn đến việc chi phí bị trừ 2 lần khiến số dư cuối kỳ của MSB (-92M / -138M) và HTECH (-36M) bị âm vô lý.
  - **Khắc phục bằng Graph Transition Resolver (`resolve_balance_chain`)**:
    + Xây dựng thuật toán giải mã chuỗi chuyển tiếp số dư: Dựa trên phương trình $B_{\text{after}} = B_{\text{before}} + \text{Thu} - \text{Chi}$, thuật toán tự động nhận diện điểm xuất phát $B_{\text{start}}$ (số dư đầu kỳ, không có giao dịch nào dẫn tới nó) và điểm kết thúc $B_{\text{end}}$ (số dư cuối kỳ, không có giao dịch nào rời khỏi nó) độc lập với thứ tự sắp xếp và timestamp.
    + Hoàn nguyên số dư đầu kỳ chính xác tuyệt đối: $\text{Số dư đầu kỳ} = \text{Số dư cuối kỳ} - \text{Thu} + \text{Chi}$.
  - **Kết quả Thực tế**:
    + **MSB 030**: Đầu kỳ **833.107.772 đ**, Thu 48.781.480 đ, Chi 511.589.398 đ $\rightarrow$ Số dư cuối kỳ ngân hàng **+370.299.854 đ** (Dương chuẩn 100%, hết âm).
    + **HTECH 6669**: Đầu kỳ **166.157.844 đ**, Thu 432.378.000 đ, Chi 533.538.063 đ $\rightarrow$ Số dư cuối kỳ ngân hàng **+64.997.781 đ** (Dương chuẩn 100%, Khớp MISA từng đồng).
    + Đã cập nhật file [Bao_cao_so_du_ngan_hang_2026-11-06.xlsx](file:///D:/Users/nv404/Downloads/Bao_cao_so_du_ngan_hang_2026-11-06.xlsx) trong `Downloads`.
- **Chuẩn hóa Số liệu CTNB trên Bảng kiểm soát số dư (`core/bank_balance_report.py`)**:
  - Cập nhật `ctnb_out` và `ctnb_in` ưu tiên lấy theo cột `Số tiền Nợ` và `Số tiền Có` thực tế của từng tài khoản, tránh trường hợp tài khoản ngoại tệ USD bị tính nhầm số tiền VNĐ quy đổi của phiếu MISA.
- **Kết quả Thực tế trên Dữ liệu 06/11/2026**:
  - Phiếu `CTNB01430` (`432,378,000 đ`) tự động khớp **100% Khớp** với Nợ `FT26310258744834` (`17,000 USD`, tỷ giá 25.434) và Có `FT26310258744914` (`432,378,000 đ`).
  - Xóa bỏ hoàn toàn 2 cảnh báo giả trong danh sách Cần xử lý: `Ngoại tệ - chưa ghép` (17.000 USD) và `Chuyển nội bộ - không thấy` (CTNB01430).
  - Tỷ lệ phiếu nội bộ cần xem: **0/1 (100% Khớp chắc chắn)**.
  - Số dòng Cần xử lý giảm từ 10 xuống còn **8 dòng** thực chất (các món Odoo DHP chưa có UNC trên MISA và 2 khoản lệch tiền hải quan/làm tròn 1đ).
  - Kiểm tra bảo toàn (Conservation Check): Đạt chuẩn tuyệt đối **100% ĐẠT** (Odoo đủ 128 dòng, MISA đủ 114 dòng).
  - Đã xuất trọn bộ file kết quả vào `Downloads`: `2026-11-06.xlsx`, `2026-11-06 (2).xlsx` và `Bao_cao_so_du_ngan_hang_2026-11-06.xlsx`.

## [2026-11-06] - Tự động hóa Đối chiếu TK Hoài Phương (DHP - Techcombank), Khớp Lãi vay MSB 167M & Khử lệch Dữ liệu Tháng 10

- **Tự động Đối chiếu TK Hoài Phương (`19077100539016-BLIEN@DHP_TCB_TT`) với MISA Quỹ & Ngân hàng (`tools/doi_chieu_odoo_misa.py`, `core/runner.py`)**:
  - **Khắc phục triệt để lỗi bỏ qua TK Hoài Phương**: Trước đây `is_dhp(acct)` hardcoded bypass toàn bộ thuật toán khớp và đẩy toàn bộ giao dịch DHP vào sheet/nhóm riêng biệt không đối chiếu. Đã dỡ bỏ bypass, cho phép `match_chi` và `match_thu` đối chiếu trực tiếp dữ liệu ngân hàng Techcombank DHP với cả MISA Quỹ (243 chứng từ PC/PT) lẫn MISA Ngân hàng (31 chứng từ UNC/NTTK).
  - **Tích hợp nạp file MISA Quỹ qua CLI & Web Runner (`--misa-quy`)**: Bổ sung cờ `--misa-quy` vào `doi_chieu_odoo_misa.py`, cơ chế auto-detect file `*Qũy*.xlsx` trong thư mục. Cập nhật `core/runner.py` lưu file `misa_quy.xlsx` và truyền tham số `--misa-quy` vào runner tự động.
  - **Phân lập Phiếu chi/thu Quỹ tiền mặt thuần túy vào `WATCH_GROUPS`**: Nhận diện các phiếu chi/thu tiền mặt thủ quỹ (`PC...`, `PT...`, dòng `Q...`) không phát sinh giao dịch ngân hàng vào nhóm *"Phiếu chi Quỹ tiền mặt (không qua ngân hàng)"* và *"Phiếu thu Quỹ tiền mặt (không qua ngân hàng)"*, giữ nguyên dữ liệu trong báo cáo nhưng không làm loãng tab "Cần xử lý".
  - **Ghép thông minh qua `o_phieu` Odoo (Pass 3b)**: Đối soát tự động giữa số phiếu MISA đã lưu trên Odoo (như `PC35390`) với số chứng từ MISA khi khớp đúng số tiền, giúp 109/121 giao dịch Odoo DHP khớp ngay lập tức.
- **Tự động Khớp Nhiều UNC Tất toán Khế ước vay (Pass 1b) & Xóa bỏ 4 dòng "Lệch tiền" trên MSB (`tools/doi_chieu_odoo_misa.py`)**:
  - Nhận diện trường hợp 1 giao dịch trích nợ tất toán khế ước vay trên Odoo ứng với nhiều UNC thành phần trên MISA có cùng mã tham chiếu (ví dụ: `H0726299GCBB0JLF` gồm `UNC67457` 50M + `UNC67456` 15,87M = 65,87M; `H0726287DHCLCFH0` gồm `UNC65958` 66M + `UNC65957` 76,88M + `UNC65956` 58,32M = 201,2M).
  - Bổ sung **Pass 1b** gom N UNC thành 1 cụm khớp đúng số tiền giao dịch Odoo, khử hoàn toàn lỗi chiếm mã và loại bỏ 100% 4 dòng "Lệch tiền" giả trên MSB.
- **Tự động Đối chiếu Khớp 100% Lãi vay định kỳ MSB 167 Triệu đồng (`tools/doi_chieu_odoo_misa.py`)**:
  - Nhận diện chứng từ gom lãi giải ngân tháng của kế toán MISA `UNC67130` (`167,066,755 đ`) khớp chính xác từng đồng với tổng 42 món ngân hàng MSB tự động trích nợ lãi định kỳ rạng sáng ngày 26/10 (`Thu no vayTo Account 30000...`, tổng `167,066,755 đ`, chênh lệch 0 đ).
  - Ghép trực tiếp thành `1 UNC lãi tổng = 42 khoản trích lãi định kỳ (Khớp 100%)`, đưa 42 dòng ra khỏi "Cần xử lý".
- **Khớp Phí Standard Chartered & Tối ưu hóa Bảo toàn số liệu với Tiền tố `Q`**:
  - Khử lệch phí chuyển khoản Standard Chartered `UNC68204` (`90,323 đ`) với Odoo `0868896` bằng cơ chế loại bỏ số 0 ở đầu mã tham chiếu.
  - Nâng cấp `_ids` và `conservation` hỗ trợ định dạng dòng nguồn MISA Quỹ dạng chuỗi `Q<dòng>` (ví dụ `Q110`), đảm bảo Kiểm tra bảo toàn (Conservation Check) đạt chuẩn tuyệt đối **100% ĐẠT** (Odoo đủ 3.953 dòng, MISA đủ 3.728 dòng, 0 dòng trùng/thiếu).
- **Kết quả Thực tế trên Dữ liệu Tháng 10/2026**:
  - **Bảo toàn số liệu**: **100% ĐẠT** (Odoo 3.953 dòng, MISA 3.728 dòng).
  - **Chuyển tiền nội bộ (CTNB)**: **0/93 cần xem** (100% Khớp chắc chắn).
  - **Tổng Chi MSB 030**: MISA Chi = Odoo Nợ = **13.551.753.950 đ** (Chênh lệch = 0 đ).
  - **Số dòng "Cần xử lý"**: Giảm từ 284 dòng xuống còn **58 dòng** thực chất (các món hoàn tiền NCC chưa có phiếu thu, lệch ngày kế toán gõ nhầm $>1$ ngày, 3 món ngoại tệ USD và chênh lệch hải quan).
  - **Xuất trọn bộ 2 file Excel đối chiếu tháng 10 vào Downloads**:
    + `D:\Users\nv404\Downloads\DoiChieu_T10_2026.xlsx`
    + `D:\Users\nv404\Downloads\Bao_cao_so_du_ngan_hang_T10_2026.xlsx`

## [2026-11-06] - Tích hợp Quét Ổ chia sẻ IT (NAS) & Tinh gọn Quy trình Khớp HĐ theo Mã FT

- **Chuyển đổi nguồn Hóa đơn sang Ổ chia sẻ IT NAS (`\\10.10.100.17\ACC_INV\BLIEN\incoming`)**:
  - **Tự động di chuyển & Thay thế đường dẫn**: Chuyển toàn bộ đường dẫn mặc định từ thư mục cục bộ `D:\WEB_PORTAL\Hóa đơn đầu vào` sang ổ chia sẻ IT `\\10.10.100.17\ACC_INV\BLIEN\incoming`. Người dùng có thể xóa thư mục `Hóa đơn đầu vào` cục bộ để giải phóng dung lượng máy mà không ảnh hưởng tới hệ thống.
  - **Bảo toàn dữ liệu đã xuất**: Tự động chuyển kho file đã đổi tên ra trực tiếp `D:\WEB_PORTAL\Trả hóa đơn MSB-TC` (bảo toàn 298 file PDF hóa đơn tháng 9 và trọn bộ file output MSB).
  - **Cập nhật đồng bộ toàn bộ module**: Cập nhật `core/secrets_store.py` (tự động migrate khi khởi động), `core/ft_invoice_matcher.py`, `core/document_tracer.py`, `core/hr_appraisal.py`, `scripts/build_single_manifest.py`, `scripts/build_sample_manifest.py`, `views/khop_hoadon_ft.py`.
- **Thuật toán Bóc tách Đa định dạng Tên File Hóa đơn (Multi-Format Filename Parser - `core/ft_invoice_matcher.py`)**:
  - Hỗ trợ nhận diện tự động cả định dạng IT Odoo lưu trên NAS (`<MST>_<MẫuSố>_<Series>_<SốHĐ>_<Ngày>_<TênNCC>.pdf`, ví dụ `001060015555_2_C26MAA_00025883_14102026_hokinhdoanhnhahang123.pdf`) lẫn định dạng cũ (`<MST>_<Series>_<SốHĐ>.pdf`).
  - Quét và lập chỉ mục nhanh danh bạ hơn 3.000 file PDF trên ổ mạng chỉ trong **0.16 giây** qua RAM index $O(1)$, hoàn toàn không phải đọc nội dung PDF qua mạng LAN.
- **Kiểm tra Tức thì Số lượng Hóa đơn sẵn sàng trên NAS (`ft_invoice_matcher.check_invoices_availability_on_nas`)**:
  - Xây dựng hàm kiểm tra nhanh đối chiếu số lượng hóa đơn có sẵn trên NAS so với danh sách lệnh chi trên sổ phụ.
  - Trả về số lượng đã có, còn thiếu, tỷ lệ % và xuất file Excel danh sách các đơn còn thiếu để theo dõi.
- **Tinh gọn Giao diện Web Portal (`views/khop_hoadon_ft.py`)**:
  - **Bước 1**: Nạp sổ phụ MSB & Khớp nối Odoo.
  - **Bước 2 (Mới & Tinh gọn)**: Kết nối trực tiếp Ổ chia sẻ IT (NAS). Hiển thị 3 thẻ Liquid Glass Metric Cards trực quan chuẩn theme ([`core/theme.py`](file:///d:/WEB_PORTAL/doichieu_web/core/theme.py) bổ sung `metric_card` và sử dụng `rich_metric_html`): Trạng thái NAS, Số hóa đơn đã có sẵn, Số hóa đơn còn thiếu.
    + Nếu còn thiếu hóa đơn: Hiển thị banner hướng dẫn người dùng mở Odoo vào menu **Kế toán > Hoá đơn điện tử > Lượt tải hoá đơn nền** (hoặc **Tải tệp hoá đơn (MeInvoice)**) để chạy tải bổ sung.
    + Cung cấp nút bấm `💾 Tải Excel HĐ còn thiếu` và `🔄 Kiểm tra lại ổ chia sẻ`.
    + Loại bỏ hoàn toàn khối nhập Token meInvoice và các thao tác tải thủ công phức tạp ở Bước 2.
  - **Bước 3**: Khớp & Tự động đổi tên theo Mã FT (<Mã_FT>.pdf) vào `D:\WEB_PORTAL\Trả hóa đơn MSB-TC\Hóa đơn tháng X` và tự động xuất trọn bộ 3 tệp Output gửi Ngân hàng MSB (`Bảng kê MSB.xlsx`, `Hoa_don_MSB.zip`, `BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx`).
  - Chuẩn hóa tiêu đề 2 Tab: *"🚀 Quy trình Khớp HĐ theo Mã FT (Ổ IT Shared)"* và *"🔧 Công cụ meInvoice dự phòng (Nếu cần)"*.

## [2026-11-06] - Khắc phục Số liệu Chuyển tiền nội bộ (CTNB) & Tự động Lập Bảng Giải trình Chênh lệch

- **Kiểm tra dữ liệu đối chiếu 01-05/11, Tinh gọn Tab DHP & Tối ưu hóa Khớp chứng từ**:
  - **Khử bỏ Tab riêng DHP tránh loãng giao diện (`views/doi_chieu.py`)**: Loại bỏ tab `Chi tiết DHP (NH & Quỹ)` khỏi cụm tab đối chiếu phía dưới (chỉ giữ đúng 4 tab trọng tâm: *Cần xử lý, Gợi ý ghép, Chuyển nội bộ, Nhật ký chạy*). Toàn bộ dữ liệu đối chiếu 30 chứng từ Quỹ PC/PT của TK DHP (`19077100539016`) được chuyển thành expander tinh gọn nằm ngay trong khối Bảng Kiểm Soát Số Dư phía trên.
  - **Khử cảnh báo giả 13 dòng Chi thẻ Shinhan Visa (`tools/doi_chieu_odoo_misa.py`)**: Bổ sung `Diễn giải` vào `names` của MISA trong hàm `_ent`, giúp khớp diễn giải chi tiêu thẻ (`NETFLIX`, `CHEMICLOUD`, `Grab`...) với độ tương đồng `sim = 1.0`, đưa 13 dòng Shinhan Visa từ `Khớp - cần xem lại` về `Khớp 100%`.
  - **Phân tách Pass 1 khớp mã giao dịch chính xác số tiền (`tools/doi_chieu_odoo_misa.py`)**: Xử lý triệt để ca 2 UNC hải quan (`UNC68347` 509.521 đ và `UNC68421` 20.000 đ) copy nhầm cùng 1 mã `FT...`, ưu tiên ghép dòng đúng số tiền trước, tránh tình trạng chiếm mã và sinh ra 2 dòng Lệch tiền giả.
  - **Khớp chuẩn xác Chuyển tiền nội bộ `CTNB01422` (450M) qua Napas trace code (`tools/doi_chieu_odoo_misa.py`)**: Nhận diện chung mã tham chiếu liên ngân hàng `DLQ6W5UF` và độ lệch thời gian $\le 60$s, đưa tỷ lệ phiếu nội bộ cần xem từ `1/12` về **`0/12` (100% Khớp chắc chắn)**.
  - **Hiệu quả trên dữ liệu 01-05/11**: Bảo toàn số liệu (Conservation Check) giữ vững **100% ĐẠT** (Odoo 585 dòng, MISA 594 dòng, 0 dòng trùng/thiếu); Dòng Cần xử lý giảm từ 25 xuống **10 dòng thực chất** (giảm 60% công sức kiểm tra).

- **Khắc phục triệt để Lệch dương MB Chi `+270,802,804 đ` & Tự động Giải trình Lãi khế ước vay**:
  - **Bản chất phép tính `+270,802,804 đ`**: Do trước đây nhận diện nhầm tài khoản USD `3589626378501_BLIEN_MB_TT_USD` là MB VNĐ nên chứng từ bán ngoại tệ `CTNB01429` (`277,368,255 đ`) bị cộng sai vào bên Chi MISA. Sau khi trừ đi khoản trích nợ thực tế trên ngân hàng MB gồm `6,554,570 đ` (lãi khế ước `LD2625449099`) và `10,880.6 USD` (bị đọc số học thô thành 10.881 đ), tạo ra chênh lệch dương: `277,368,255 - (6,554,570 + 10,880.6) = +270,802,804 đ`.
  - **Xử lý sau nâng cấp**: Khi phân lập TK USD và khớp FX đúng chiều, `277,368,255 đ` được ghi nhận đúng vào **Thu MISA** của MB VNĐ. MISA Chi của MB VNĐ đạt chuẩn `18,372,433 đ` (khớp 100% toàn bộ 16 UNC). Chênh lệch Chi MB chỉ còn `-6,554,570 đ` (ngân hàng trừ nợ lãi vay `LD2625449099` mà MISA chưa lập phiếu).
  - **Tự động bổ sung giải trình Lãi vay**: Bổ sung điều kiện `or "lãi vay" in st.lower()` trong `core/bank_balance_report.py`, tự động đưa các khoản ngân hàng trích nợ lãi khế ước vay (`LD...`) vào Bảng giải trình chênh lệch với lý do *"Ngân hàng tự động trích nợ lãi khế ước vay, kế toán gom hạch toán UNC lãi tổng cuối tháng"* và kiến nghị xử lý theo dõi.

### 💱 Tự động Đối chiếu Giao dịch Bán Ngoại tệ (FX) & Phân lập Tài khoản USD (`tools/doi_chieu_odoo_misa.py`, `core/bank_balance_report.py`)
- **Bài toán nghiệp vụ**: Khi công ty bán ngoại tệ (ví dụ bán `10,880.60 USD` từ tài khoản MB USD `3589626378501` thu về `277,368,255 VND` vào tài khoản MB VND `951486868`), trên phần mềm MISA chứng từ được lập là Chuyển tiền nội bộ `CTNB01429` với số tiền ghi nhận bằng VND (`277.368.255 đ`) và diễn giải ghi rõ `"bán ngoại tệ 10880.6USD"`.
  - Ban đầu, thuật toán `match_ctnb` yêu cầu số tiền 2 vế Nợ và Có phải bằng nhau `(od.amt - v.amt) <= 1.0`, khiến vế Nợ ngoại tệ (`10,880.6 USD`) bị trượt khớp và rơi xuống nhóm `"Chỉ thấy 1 phía"`, còn giao dịch 10.880,6 USD trên Odoo bị sót ở tab Chi.
  - Đồng thời, hàm nhận diện tài khoản trước đây nhận diện nhầm chuỗi `BLIEN_MB_TT` trong `3589626378501_BLIEN_MB_TT_USD` và gộp số 10.880,6 USD vào vế Chi của tài khoản MB VND như tiền đồng.
- **Khắc phục**:
  - **Nâng cấp `match_ctnb` hỗ trợ nghiệp vụ Bán Ngoại tệ (FX)**: Khi vế Có (VND `277.368.255 đ`) đã khớp mã giao dịch, hệ thống tự động dò tìm vế Nợ đối ứng có cùng mã GD ngân hàng (`FX2630907763`), hoặc bóc tách số tiền USD từ diễn giải MISA (`10880.6USD`), ghép chuẩn xác 2 vế thành 1 cặp chuyển nội bộ hợp lệ với cách ghép `"Bán ngoại tệ (FX)"`.
  - Khử hoàn toàn giao dịch 10.880,6 USD khỏi danh sách Chi chưa khớp và đưa `CTNB01429` thành trạng thái **`Khớp` 100%**.
  - **Phân lập triệt để tài khoản Ngoại tệ (`_USD`) khỏi 10 tài khoản VND trọng yếu (`core/bank_balance_report.py`)**: Không để số liệu tiền USD bị cộng nhầm vào tiền VND, giúp số dư và phát sinh Chi của MB VND (`951486868-BLIEN_MB_TT`) khớp chính xác tuyệt đối **`18.372.433 đ`** (chênh lệch Chi = 0 đ, Khớp 100%).
  - Vế Thu MISA của MB VND được cộng thêm `277.368.255 đ` từ chứng từ bán ngoại tệ, giúp chênh lệch Thu trên báo cáo giảm trừ chính xác từng đồng, chỉ còn lại các món thu tiền khách hàng thông thường.

### 💰 Khắc phục Số liệu Chi MISA MSB 030 và Thu MISA Standard Chartered (`core/bank_balance_report.py`)
- **Nguyên nhân**: Trong file MISA xuất ra, các chứng từ Chuyển tiền nội bộ (`CTNB`) có cột `Số tài khoản NH = NaN` (do chứng từ chuyển tiền nội bộ quy định TK đi và TK đến ở cấp chi tiết/định khoản thay vì trên header). Thuật toán lọc theo số tài khoản ban đầu đã bỏ sót các dòng `CTNB`, khiến tài khoản `03001010124882-BLIEN_MSB_TT` chỉ tổng hợp `361.521.571 đ` (chỉ gồm UNC) thay vì đúng số hạch toán `561.521.571 đ` (thiếu lệnh chuyển đi `CTNB01428` trị giá `200.000.000 đ`). Đồng thời, tài khoản nhận `66455511566-BLIEN_STAN_TT` bị thiếu `200.000.000 đ` ở vế Thu MISA.
- **Khắc phục**:
  - Tích hợp bảng kết quả chuyển tiền nội bộ `df_nb` (đã được bóc tách và khớp chính xác 100% bởi `doi_chieu_odoo_misa.py`) vào `build_daily_balance_summary`:
    + Nhận diện `TK chuyển đi (Nợ)` tương ứng với tài khoản để cộng vào **Phát sinh Có (Chi MISA)**. Đưa tổng Chi MISA của `030-MSB` lên chính xác tuyệt đối **561.521.571 đ**.
    + Nhận diện `TK nhận (Có)` tương ứng với tài khoản để cộng vào **Phát sinh Nợ (Thu MISA)**. Đưa tổng Thu MISA của StanChart lên **200.000.000 đ**, bù trừ hoàn hảo với khoản Báo có 200 triệu ngân hàng (Khớp Thu 100%).
  - Chênh lệch Chi còn lại của MSB 030 được xác định chính xác từng đồng: `561.521.571 - 560.927.571 = +594.000 đ`, đúng bằng chứng từ `UNC68593` (Chi tiền sửa máy pha cà phê của bếp) mà MISA đã lập nhưng ngân hàng chưa trừ.

### 📋 Tự động Điền Bảng Giải trình Chênh lệch Sheet 2 Chuẩn Kế toán trưởng (`core/bank_balance_report.py` & `core/runner.py`)
- **Nguyên nhân Sheet 2 bị trống**: 
  - Do biến `matched_val = str(t.get("Phiếu MISA") or "")` khi gặp giá trị `float('nan')` trong pandas sẽ biến thành chuỗi `"nan"` (chuỗi truthy khác rỗng), khiến biểu thức điều kiện kiểm tra chưa khớp `if not bt.get("matched_ref") or bt.get("matched_ref") == "False"` đánh giá thành `False` và bỏ qua toàn bộ giao dịch chưa khớp.
- **Khắc phục**:
  - Nâng cấp `core/runner.py:load_result` nạp bổ sung 2 bảng dữ liệu đối chiếu chi tiết: `tables["chi"]` (từ sheet *"Chi - Tất cả"*) và `tables["thu"]` (từ sheet *"Thu (Có)"*).
  - Nâng cấp `build_daily_balance_summary` tự động tổng hợp đầy đủ và phân loại chính xác từng mục chênh lệch sang **Sheet 2 (Giải trình chênh lệch)**:
    + **Thu (Báo có)**: Tiền vào ngân hàng nhưng MISA chưa lập phiếu thu (5 khoản thu MSB = 186.082.280 đ, 7 khoản thu MB = 618.117.369 đ, 3 khoản thu Shinhan = 89.378.802 đ, 1 khoản NCC hoàn tiền TCB = 6.938.249 đ, 1 khoản thu khách TCB = 6.890.400 đ, 1 khoản thu HTECH = 63.000.000 đ).
    + **Chi (MISA)**: MISA đã lập UNC nhưng ngân hàng chưa trừ tiền (`UNC68593` = 594.000 đ).
    + **Chi (Báo nợ)**: Ngân hàng đã trừ tiền nhưng MISA chưa lập UNC (3 khoản thanh toán quốc tế StanChart = 173.161.384 đ, phí quản lý MB = 10.881 đ, chi TK DHP = 80.000 đ).
  - Chuẩn hóa hiển thị: Định dạng ngày giao dịch `DD/MM/YYYY`, ghi chú nguyên nhân kế toán rõ ràng và hướng dẫn xử lý cụ thể cho từng loại giao dịch.

---

## [2026-11-05] - Báo cáo Kiểm soát Số dư Ngân hàng Hàng ngày & Giải quyết Tài khoản DHP (Bách Liên)

### 🐛 Sửa lỗi TypeError: run_reconcile() got an unexpected keyword argument 'misa_quy_name' (`views/doi_chieu.py`)
- **Nguyên nhân**: Do cấu hình `fileWatcherType = "none"` trong `config.toml` (nhằm tối ưu hiệu năng và chống reload lặp), khi mã nguồn `core/runner.py` được bổ sung các tham số mới (`misa_quy_name`, `misa_quy_bytes`, `bank_files`), tiến trình Streamlit đang chạy ngầm trên máy vẫn lưu bản cache cũ của `core.runner` trong RAM `sys.modules`, khiến Streamlit gọi hàm cũ và báo lỗi `TypeError`.
- **Khắc phục**: Thêm cơ chế tự phát hiện và tự nạp lại thông minh (`co_varnames` check) tại đầu trang `views/doi_chieu.py`. Nếu chữ ký hàm chưa có tham số mới, hệ thống tự động `importlib.reload(runner)` ngay trong phiên làm việc, vừa giải quyết tức thì lỗi không tương thích, vừa không phát sinh tải CPU lặp lại trong các lượt bấm sau.

### 🏛️ Báo cáo Kiểm soát Số dư 10 Tài khoản Trọng yếu (`core/bank_balance_report.py`)
- **Quản lý danh mục 10 tài khoản trọng yếu** của CÔNG TY CỔ PHẦN BÁCH LIÊN (MSB chính, MSB thấu chi, Techcombank chính, Techcombank DHP, HTECH, ADG, MBBank, Shinhan TT, Shinhan Visa, Standard Chartered), loại bỏ ACB và các tài khoản ngoại tệ/tạm ngưng theo đúng yêu cầu điều hành.
- **Tự động bóc tách đa định dạng sao kê ngân hàng gốc**:
  - Hỗ trợ phân tích trực tiếp file sao kê Excel của MSB, Techcombank, Shinhan, MBBank, Standard Chartered.
  - Tự động khử dòng tổng cộng lặp của MSB, chuyển đổi số âm thành dương cho vế Ghi nợ của Techcombank, bóc tách chuẩn xác số dư đầu kỳ và cuối kỳ.
  - Chuyển đổi linh hoạt danh sách sao kê tải lên thành định dạng bảng Odoo XML-RPC chuẩn (`bank_statements_to_odoo_format`).
- **Xuất File Excel Báo cáo Số Dư chuẩn mực Kế toán trưởng (`export_daily_balance_excel`)**:
  - **Sheet 1 (Báo cáo số dư)**: Thiết kế chuẩn mẫu biểu công ty (`X:\2. BAO CAO\BAO CAO THANG\2026\T10.2026\01.Ngân hàng\Bảng kê số dư ngân hàng tháng 10.2026.xlsx`), cài đặt sẵn công thức Excel động (`SUM`, `=+E+H-I`, `=+F-H`, `=+G-I`), định dạng số tiền phân tách hàng nghìn, phân biệt màu sắc trực quan (Xanh lá Khớp 100%, Đỏ cảnh báo Lệch).
  - **Sheet 2 (Giải trình chênh lệch)**: Liệt kê chi tiết từng món giao dịch gây lệch số dư kèm mã GD/FT, ngày giờ, số tiền, nguyên nhân và hướng xử lý.
  - **Sheet 3 (Chi tiết DHP)**: Tổng hợp toàn bộ chứng từ phát sinh đối chiếu chéo giữa phân hệ Ngân hàng và phân hệ Quỹ.

### 💡 Giải quyết Triệt để Bài toán Tài khoản DHP (Đỗ Hoài Phương)
- **Nhận diện bản chất lưỡng tính Quỹ - Ngân hàng**: TK DHP (`19077100539016-BLIEN@DHP_TCB_TT`) phát sinh chi phí ở cả 2 phân hệ MISA: Tab Ngân hàng (UNC) và Tab Quỹ (PC); các khoản nộp tiền mặt vào TK DHP được hạch toán là Phiếu chi (PC) ở Quỹ nhưng thể hiện là Báo có (Thu) trên sao kê ngân hàng.
- **Đối chiếu chéo 2 tầng**:
  - Tự động quét và khớp các khoản chi DHP: Đối chiếu toàn bộ 123 giao dịch Chi ngân hàng (336.560.747 đ) khớp trọn vẹn với 25 UNC tab Ngân hàng (88.656.345 đ) + 97 PC tab Quỹ (247.904.402 đ), nhận diện chính xác trường hợp gộp 2:1 (`PC35339` = 12.870.000 đ cho 2 lệnh chuyển 6.435.000 đ).
  - Phát hiện 3 chứng từ hạch toán trùng cả UNC/NTTK và PC/PT trên MISA (1.218.240 đ, 2.135.000 đ, 100.000 đ) và 7 khoản thu chưa lên MISA (40.365.307 đ).

### 🚀 Nâng cấp Module Runner (`core/runner.py`)
- Mở rộng `JobResult` tích hợp kết quả báo cáo số dư: `daily_balance_df`, `daily_balance_xlsx_bytes`, `daily_balance_xlsx_name`, `daily_variances_df`, `dhp_detail_df`.
- Nâng cấp `run_reconcile` hỗ trợ đa luồng dữ liệu:
  - Cho phép tải lên cùng lúc nhiều file sao kê ngân hàng gốc (`bank_files`) bên cạnh phương thức lấy tự động từ Odoo.
  - Cho phép tải đồng thời 2 file MISA: Tab Ngân hàng (`misa_bytes`) và Tab Quỹ (`misa_quy_bytes`).
  - Tự động nạp và sinh Báo cáo số dư ngân hàng song song với kết quả đối chiếu Odoo - MISA.

### 🖥️ Nâng cấp Giao diện Web Đối chiếu (`views/doi_chieu.py`)
- **Bước 2 (Nguồn sao kê ngân hàng)**: Thêm tùy chọn *"Tôi tự tải file sao kê các Ngân hàng lên (Hỗ trợ nhiều file: MSB, TCB, Shinhan...)"* với `st.file_uploader(..., accept_multiple_files=True)`.
- **Bước 3 (Nguồn chứng từ MISA)**: Thiết kế 2 ô kéo thả trực quan:
  - Ô 1: File MISA tab Ngân hàng (*Bắt buộc*).
  - Ô 2: File MISA tab Quỹ (*Tùy chọn - DHP & Tiền mặt*).
- **Màn hình Kết quả đối chiếu**:
  - Nổi bật **Bảng Kiểm Soát Số Dư 10 Tài Khoản Trọng Yếu** ngay đầu trang với 4 Metric cards trực quan (Tổng số dư cuối kỳ, Tổng Thu, Tổng Chi, Tỷ lệ Khớp/Lệch).
  - Nút bấm chính `📥 Tải Báo cáo Số dư (Excel Kế toán trưởng)` tải trực tiếp file Excel 3 sheet chuẩn mực.
  - Expander giải trình chênh lệch phát sinh và Tab chi tiết đối chiếu chéo Quỹ - Ngân hàng cho TK DHP.

---

## [2026-11-04] - Nâng cấp Liquid Glass cho Tabs, Chuẩn hóa Tiêu đề & Tối ưu hóa UI/UX toàn diện

### 🐛 Sửa lỗi KeyError khi đối chiếu Chuyển tiền nội bộ (`tools/doi_chieu_odoo_misa.py`)
- **Nguyên nhân**: Trong hàm `match_ctnb(nb, odoo)` (bước 2b ghép cặp chuyển tiền nội bộ Nợ - Có theo số tiền), khi khoảng ngày đối chiếu (như `01/11/2026 - 03/11/2026`) có phiếu `CTNB` trên MISA nhưng Odoo chưa có lệnh Nợ hoặc Có tương ứng (`len(N) == 0` hoặc `len(C) == 0`), thao tác lọc `C[C.date.map(ok_date)]` trong pandas khiến DataFrame rỗng bị mất cấu trúc cột (trở thành `Index([])`), dẫn đến lỗi `KeyError: "None of [Index(['time', 'acct'], dtype='str')] are in the [columns]"`.
- **Khắc phục**:
  - Bổ sung kiểm tra an toàn `if not len(N) or not len(C): continue` cả trước và sau khi lọc ngày `ok_date`. Nếu thiếu 1 trong 2 vế thì bỏ qua ghép cặp an toàn, hệ thống tự động ghi nhận phiếu vào nhóm *"Chuyển nội bộ - không thấy"* hoặc *"Chuyển nội bộ - thiếu 1 phía"*.
  - Bổ sung bảo vệ `if len(cand):` trước thao tác `cand[cand.date.map(...)]` ở bước 2a.
  - Giúp chức năng Đối chiếu Odoo - MISA chạy trơn tru tuyệt đối trên mọi khoảng ngày bất kỳ (kể cả đầu tháng khi dữ liệu sao kê ngân hàng mới phát sinh lẻ tẻ hoặc lệch kỳ).

### 💎 Nâng cấp Liquid Glass cho hệ thống Tabs & Mở rộng Ultra-Wide (`core/theme.py`)
- **Dock Tabs hiệu ứng Liquid Glass**:
  - Tái thiết kế thanh danh mục tab (`[data-baseweb="tab-list"]`): chuyển từ thanh gạch chân đơn điệu sang dock kính mờ bo tròn (blur 20px, viền kính siêu mỏng, bóng đổ chiều sâu).
  - Nút tab cá nhân hóa: hover chuyển tiếp mượt mà, tab đang chọn (`aria-selected="true"`) nổi bật với viền cam thương hiệu `#FF5A1F`, nền dạ quang ấm áp và khử hoàn toàn vạch kẻ chân mặc định của Streamlit.
- **Bọc kính Liquid Glass cho nội dung Tab (`[data-baseweb="tab-panel"]`)**:
  - Toàn bộ nội dung bên trong các tab ở mọi phân hệ (`doi_chieu.py`, `tra_cuu_chung_tu.py`, `khop_hoadon_ft.py`, `home.py`) được đặt trong thẻ kính Liquid Glass (`rgba(14, 20, 36, 0.52)` kết hợp backdrop blur 16px).
  - Khắc phục triệt để tình trạng các trường nhập liệu, nút bấm và bảng dữ liệu bị chìm hoặc lẫn vào hình nền Live Wallpaper.
  - Hỗ trợ phân cấp nhẹ nhàng cho các tab lồng nhau (nested sub-tabs).
- **Mở rộng màn hình Ultra-Wide 21:9**:
  - Nâng giới hạn độ rộng container từ cố định `1160px` lên `min(1480px, 94vw)`, giúp các bảng đối chiếu nhiều cột và dashboard hiển thị thoáng đãng, tận dụng trọn vẹn màn hình 21:9 của người dùng.

### 📝 Chuẩn hóa Tiêu đề & Mô tả về Ngữ nghĩa Thông thường, Ngắn gọn
- **Rà soát và tinh giản toàn bộ tên công cụ (`core/registry.py`)**:
  - `Khớp HĐ meInvoice theo mã FT` ➔ **`Khớp hóa đơn theo mã FT`**: *"Khớp sao kê với Odoo, tải hóa đơn meInvoice và đổi tên file PDF theo mã FT."*
  - `Tra cứu 360° FT - PO - Hóa đơn` ➔ **`Tra cứu chứng từ`**: *"Tra cứu nhanh theo mã FT, mã PO, số hóa đơn, đối tác hoặc model hàng hóa."*
  - `Sao kê & Đối chiếu Odoo` ➔ **`Đối chiếu Odoo - MISA`**: *"Tải sao kê ngân hàng từ Odoo và đối chiếu chênh lệch thu chi với MISA."*
  - `Kiểm tra PO & note mua hàng` ➔ **`Kiểm tra ghi chú PO`**: *"Tra cứu ghi chú của phòng mua hàng theo danh sách mã PO."*
  - `Tách phiếu báo nợ` ➔ **`Tách phiếu báo nợ MSB`**: *"Tách file PDF giấy báo nợ thành từng trang và đặt tên theo mã đơn mua hàng."*
  - `Đẩy sao kê Shinhan lên MISA` ➔ **`Sao kê Shinhan -> MISA`**: *"Phân loại chi phí thẻ Shinhan và xuất file Excel import vào MISA."*
- **Đồng bộ tiêu đề trang & các bước hướng dẫn trên cả 7 views**:
  - Chuẩn hóa `views/home.py`, `views/tra_cuu_chung_tu.py`, `views/khop_hoadon_ft.py`, `views/doi_chieu.py`, `views/kiem_tra_po.py`, `views/tach_dmh.py`, `views/shb_to_misa.py` về văn phong kế toán giản dị, ngắn gọn, dễ hiểu.

### 🛠️ Khắc phục Lỗi UI & Tối ưu Hiệu năng
- **Sửa lỗi icon Sidebar bị mất trên công cụ Tra cứu (`core/pixel_icons.py`)**:
  - Bổ sung ánh xạ `"tra-cuu-chung-tu": "search"` vào `nav_map`, giúp icon kính lúp pixel art hiển thị đầy đủ và sắc nét trên thanh điều hướng bên trái.
- **Xóa mã FT gán cứng mặc định (`views/tra_cuu_chung_tu.py`)**:
  - Đưa `st.session_state["tracer_query"]` về chuỗi rỗng `""` khi mới mở trang, giúp ô tìm kiếm hiển thị placeholder gợi ý tự nhiên thay vì điền sẵn mã test `FT26304600730332`.
- **Chống lỗi `IndexError` khi xóa trắng ngày (`views/doi_chieu.py`)**:
  - Bổ sung cơ chế fallback an toàn khi người dùng bấm xóa trắng ô chọn ngày trong range date picker, ngăn chặn triệt để lỗi sập trang.
- **Sửa độ tương phản chữ chìm `#475569` (`views/khop_hoadon_ft.py`)**:
  - Đổi màu thẻ thông tin thư mục output sang `#CBD5E1` trên nền mờ `rgba(255,255,255,0.08)`, đảm bảo chữ luôn sáng rõ trên nền tối.
- **Tối ưu tốc độ tìm kiếm PDF hóa đơn (`core/document_tracer.py`)**:
  - Loại bỏ đường dẫn trùng lặp trong `LOCAL_INVOICE_DIRS`.
  - Triển khai bộ nhớ đệm `_get_pdf_index()` (quét 1 lần và ghi nhớ mtime trong 180s), chuyển đổi tra cứu file từ $O(N)$ quét đĩa xuống $O(1)$ trong bộ nhớ RAM (< 2ms).
- **Cập nhật danh sách Model Gemini chính thức (`core/hr_appraisal.py`)**:
  - Bổ sung `gemini-2.5-flash`, `gemini-2.0-flash`, `gemini-1.5-flash` vào đầu chuỗi fallback, đảm bảo tương thích 100% với mọi loại API Key thông thường từ Google AI Studio.
- **Bổ sung `pillow>=10.0.0` vào `requirements.txt`**:
  - Đảm bảo cài đặt phụ thuộc đầy đủ và trơn tru trên mọi môi trường.
- **Dọn dẹp import thừa (`views/home.py`)**:
  - Gỡ bỏ import `registry` không sử dụng.

### 🔍 Công cụ Tra cứu 360° FT - PO - Hóa đơn (`core/document_tracer.py` & `views/tra_cuu_chung_tu.py`)
- **Bối cảnh & Bài toán thực tế**:
  - Khi xem sao kê ngân hàng có các giao dịch hoàn tiền hoặc cấn trừ công nợ (như giao dịch `FT26304600730332` số tiền `+15.500.000 đ` với diễn giải `"STECH TRA LAI TIEN COC TRU DI PHI THUE TU DW40L262 CHO CTY BACH LIEN"`), kế toán thường phải mở nhiều tab tra cứu thủ công trên Odoo: tìm xem thuộc DMH nào, trước đây đã cọc bao nhiêu, có hóa đơn khấu trừ nào không, file PDF hóa đơn nằm ở thư mục nào trong máy tính.
  - Ngược lại, với các giao dịch báo có từ khách hàng ẩn người chuyển (như `59.985.000 đ` của MCNEX VINA), kế toán cần truy vết ngược để biết số tiền này thanh toán cho hóa đơn bán ra nào.
- **Xây dựng module lõi `core/document_tracer.py`**:
  - **Truy vết đa chiều 360° (Multi-Hop Tracing)**:
    - Tiếp nhận bất kỳ dữ liệu đầu vào nào: Mã FT ngân hàng (`FT26304600730332`), mã PO/DMH (`DMH92827`), số hóa đơn điện tử (`1C26TAA-00006711`, `3009`, `C26TYY-3009`), MST hoặc tên đối tác (`0107469877`, `STECH`, `MCNEX`), hoặc model thiết bị (`DW40L262`).
    - Tự động bóc tách mã model thiết bị từ diễn giải ngân hàng (chuyển đổi `DW40L262` -> `DW-40L262`), tìm kiếm chính xác dòng sản phẩm trên `purchase.order.line` để liên kết đến đúng PO `DMH92827`, từ đó định vị chuẩn xác đối tác pháp nhân `CÔNG TY TNHH XUẤT NHẬP KHẨU VẬT TƯ KHOA HỌC QUỐC TẾ` (ID: 8804, MST: `0107469877`).
    - Chuẩn hóa tên ngân hàng có viết tắt (`XNK` -> `XUẤT NHẬP KHẨU`, `KHQT` -> `KHOA HỌC QUỐC TẾ`...) kết hợp nạp danh bạ đệm `partner_directory.json` trong bộ nhớ, tìm thấy đối tác chỉ trong ~70ms.
  - **Tìm kiếm file PDF hóa đơn gốc 2-Pass (`find_local_invoice_pdf`)**:
    - Pass 1: Ưu tiên tìm file trong `D:\WEB_PORTAL\Hóa đơn đầu vào` khớp cả MST đối tác và số hóa đơn 8 chữ số (`0107469877_C26TYY_00003009.pdf`).
    - Pass 2: Khớp dự phòng theo số hóa đơn nếu không có MST.
  - **Thuật toán tự động tính toán bù trừ cọc & công nợ**:
    - Đối chiếu các phiếu chi trước đó (`account.payment`), phát hiện khoản đặt cọc ban đầu `27.500.000 đ` (`UNC60082`, `FT26215596555970`).
    - Khớp với hóa đơn dịch vụ thuê tủ `12.000.000 đ` (`C26TYY-3009`, chưa thuế 11.111.111 đ + 8% VAT = 12.000.000 đ).
    - Tự động lập công thức bù trừ: `27.500.000 đ (Cọc) - 12.000.000 đ (HĐ) = 15.500.000 đ (Hoàn về)`.
    - Đưa ra định khoản hạch toán gợi ý: Nợ 1121 / Có 331 và cấn trừ công nợ cọc đưa số dư về 0.
  - **Hỗ trợ toàn diện luồng Khách hàng thanh toán**:
    - Tự động định vị HĐ bán ra (`out_invoice`) và liên kết với giao dịch ngân hàng theo số tiền hoặc diễn giải.
- **Phát triển giao diện chuyên biệt `views/tra_cuu_chung_tu.py`**:
  - Giao diện tra cứu tinh giản: lược bỏ hàng quick-chip mẫu ở đầu trang theo yêu cầu người dùng, tập trung vào ô nhập liệu tra cứu trực tiếp.
  - Chuẩn hóa giao diện Dark Glass Theme:
    + Banner nhận diện luồng nghiệp vụ tích hợp `theme.banner_html` (🟢 NCC hoàn tiền, 🔵 KH thanh toán, 🟣 Chi thanh toán).
    + Khắc phục triệt để lỗi màu chữ bị chìm/trùng màu nền: Chuyển toàn bộ hộp ghi chú mua hàng (Buyer notes), thẻ bù trừ cọc (Math Card), thẻ thông tin giao dịch/đối tác (`.tracer-info-card`) sang nền kính tối Liquid Glass với chữ trắng sáng `#F8FAFC`, tiêu đề vàng ấm `#FBBF24` và mã code `#FEF08A`, đảm bảo tương phản 100% trên nền Live Wallpaper.
    + Thay thế bảng HTML cũ bằng các cặp thẻ Key-Value Glass (`.tracer-kv-row`, `.tracer-kv-label`, `.tracer-kv-value`) hiện đại, gọn gàng.
  - 4 Metric cards tổng quan: Số tiền GD, Đối tác Odoo, Đơn mua hàng (PO), Hóa đơn liên kết.
  - 5 Tabs thông tin chi tiết:
    1. *🏦 Giao dịch ngân hàng*: Mã GD, giờ VN, STK đối tác, diễn giải gốc.
    2. *🏢 Hồ sơ Đối tác*: Tên pháp nhân, mã đối tác, MST, rank, STK đã lưu Odoo.
    3. *📋 Đơn mua hàng*: Danh sách PO, ghi chú mua hàng (Buyer notes), danh sách mặt hàng & đơn giá.
    4. *📑 Hóa đơn & PDF*: Thông tin hóa đơn, chi tiết dòng dịch vụ, đường dẫn file PDF trên máy tính và nút `⬇️ Tải PDF meInvoice` để xem ngay lập tức.
    5. *💳 Chứng từ thanh toán*: Lịch sử các chứng từ thanh toán / UNC / NTTK liên quan của đối tác.
- **Đăng ký công cụ vào menu chính (`core/registry.py`)**:
  - Thêm `Tool(id="tra_cuu_chung_tu", title="Tra cứu 360° FT - PO - Hóa đơn", icon="🔍", accent="#0EA5E9", ...)`.

---

## [2026-11-02] - Tự động hóa Đánh giá nhân sự tháng (HR Appraisal) trên Odoo tích hợp Gemini AI Copilot

### 🤖 Tự động hóa Đánh giá nhân sự hàng tháng (HR Appraisal - Odoo Mẫu số 97)
- **Bối cảnh & Bài toán nghiệp vụ**:
  - Hàng tháng, nhân viên kế toán thanh toán phải lập bản tự đánh giá nhân sự trên Odoo (`https://erp.vietmro.com/web#action=1513&model=hr.appraisal`), chọn biểu mẫu quy định `Mẫu số 97 (Mẫu đánh giá tháng Phòng Kế Toán - Thanh toán)` và tự gõ trả lời 10 câu hỏi thuộc 3 phần (Công việc & KPI, Văn hóa công ty, Bình chọn đồng nghiệp).
  - Thao tác thủ công mất nhiều thời gian, phải nhớ lại hoặc đếm tay số lượng chứng từ, đơn gấp, giờ công đã xử lý trong tháng.
- **Xây dựng module lõi `core/hr_appraisal.py`**:
  - **Tự động trích xuất số liệu nghiệp vụ thực tế trong tháng (`get_monthly_metrics`)**:
    - Quét tự động thư mục phiếu báo nợ `D:\Phiếu Báo Nợ` theo cấu trúc ngày `DD.MM.YY` trong tháng được chọn (ví dụ tháng 10/2026: 20 ngày công, 1.747 lượt PO/chứng từ, 1.709 mã DMH duy nhất, bình quân 87,3 đơn/ngày, tổng tiền thanh toán hơn 11,2 tỷ đồng).
    - Kết nối Odoo XML-RPC truy vấn giờ công Timesheet đã ghi nhận trên dự án `PJ2728` (`account.analytic.line`) và số lượng đơn gấp (`TASK_GAP`).
    - Thống kê số lượng hóa đơn meInvoice MSB bóc tách và khớp theo mã FT trong tháng.
  - **Trợ lý AI Copilot soạn nháp tự đánh giá (`generate_appraisal_answers`)**:
    - Tích hợp trực tiếp Google Gemini API sử dụng danh sách model thế hệ mới: `gemini-3.1-flash-lite`, `gemini-3.5-flash-lite`, `gemini-3.8-flash` với cơ chế **Multi-Model Auto-Fallback** linh hoạt khi có sự cố nghẽn mạng/high demand.
    - Áp dụng kỹ thuật **Few-shot Prompting**: Nạp văn phong chuẩn mực kế toán từ phiếu lịch sử `DG1980` (ID: 2574) của nhân viên Lê Quốc An (`NV404`) kết hợp số liệu tháng thật để sinh câu trả lời chuẩn xác, gãy gọn, chuyên nghiệp cho cả 10 câu hỏi.
    - **Smart Fallback Engine**: Trong trường hợp không có mạng hoặc chưa nạp API Key, hệ thống tự động sinh bản nháp hoàn chỉnh dựa trên khung phiếu mẫu `DG1980` đã ráp sẵn số liệu thực tế, đảm bảo 100% lúc nào cũng hoạt động trơn tru.
  - **Lắp ráp HTML Table chuẩn Odoo (`render_appraisal_feedback_html`)**:
    - Tự động sinh cấu trúc HTML 2 cột (Câu hỏi / Phản hồi của nhân viên) hoàn toàn tương thích với cấu trúc của `hr.appraisal.template` 97 và trường `employee_feedback` của Odoo.
  - **Đồng bộ 1-click lên Odoo XML-RPC (`sync_appraisal_to_odoo`)**:
    - Tự động tìm kiếm hoặc tạo mới bản ghi `hr.appraisal` cho nhân viên (`employee_id`: 2920, `feedback_template_id`: 97, `manager_ids`: [142]).
    - Hỗ trợ lưu dạng bản nháp để người dùng kiểm tra lại hoặc tùy chọn công bố ngay cho Quản lý duyệt (`employee_feedback_published = True`).
    - Trả về đường link trực tiếp mở phiếu trên Odoo: `https://erp.vietmro.com/web#id=...&model=hr.appraisal&view_type=form`.
  - **Chuẩn hóa nhận diện kỳ đánh giá theo ngày tạo (`get_appraisal_month_year`)**:
    - Khắc phục việc Odoo đặt deadline `date_close = 2026-10-29` khiến phiếu `DG1980` (tạo ngày 29/09/2026 cho **tháng 9**) bị nhận nhầm sang tháng 10.
    - Hệ thống áp dụng quy ước chuẩn: phiếu tạo từ ngày 15 đến cuối tháng $M$ đánh giá cho tháng $M$ (29/09 -> Tháng 9), phiếu tạo từ ngày 1 đến ngày 14 tháng $M+1$ đánh giá cho tháng $M$ (đầu tháng làm đánh giá tháng trước).
    - Giúp Tháng 9 hiển thị đúng `DG1980`, còn Tháng 10 nhận diện chính xác là **chưa có phiếu**, sẵn sàng tạo mới phiếu riêng biệt mà không bao giờ ghi đè vào phiếu tháng 9.
- **Bảo mật Gemini API Key bằng Windows DPAPI (`core/secrets_store.py`)**:
  - Bổ sung `load_gemini_key()`, `save_gemini_key()`, `forget_gemini_key()` sử dụng mã hóa Windows DPAPI lưu tại `APPDATA/odoo_doichieu/gemini_key.dat`, tuyệt đối không lưu plain-text hay commit lên Git.
- **Tích hợp giao diện trực tiếp trên Dashboard (`views/home.py`)**:
  - Bổ sung khu vực chuyên biệt: **"📋 Đánh giá & Báo cáo KPI tháng (HR Appraisal)"** ngay dưới mục Chốt KPI ngày.
  - Bộ chọn tháng/năm linh hoạt (tự động gợi ý tháng vừa qua nếu đang ở đầu tháng).
  - 4 Metric cards trực quan tổng quan tháng (Số ngày làm việc, Số PO/DMH, Tổng tiền chi, Giờ công Odoo).
  - Nút bấm `⚡ AI Gemini Phân tích & Soạn nháp`.
  - 4 Tabs xem trước & biên tập câu trả lời trực tiếp:
    - *Tab 1: Phần 1 - Đánh giá công việc (6 câu)*.
    - *Tab 2: Phần 2 - Văn hóa công ty (2 câu)*.
    - *Tab 3: Phần 3 - Bình chọn đồng nghiệp (tặng sao ⭐)*.
    - *Tab 4: Tùy chọn ghi chú bổ sung cho AI & Quản lý Gemini API Key*.
  - **Tính năng AI tinh chỉnh / viết lại linh hoạt từng phần hoặc từng câu riêng lẻ**:
    - Xây dựng 2 hàm mới `refine_single_question` và `refine_section` trong `core/hr_appraisal.py`.
    - Cho phép bấm `⚡ AI Soạn lại Phần [1/2/3]` trên đầu mỗi Tab kèm yêu cầu gợi ý cho AI.
    - Bổ sung expander `✨ Yêu cầu AI viết lại riêng mục này` dưới từng câu hỏi trong cả 10 câu: người dùng gõ yêu cầu cụ thể (ví dụ: *"Nhấn mạnh 11,2 tỷ tiền chi"*, *"Rút gọn còn 3 ý"*...) và bấm `Viết lại`, AI chỉ viết lại đúng câu đó trong 1-2 giây mà giữ nguyên toàn bộ các câu còn lại.
  - **Hiển thị đầy đủ nội dung câu hỏi chi tiết (`FULL_QUESTIONS` & `render_question_box_html`)**:
    - Hiển thị thẻ card câu hỏi chuyên nghiệp với viền cam thương hiệu `#FF5A1F` ngay phía trên mỗi ô trả lời.
    - Liệt kê đầy đủ toàn bộ câu hỏi lớn và tất cả các câu hỏi con chi tiết (như Câu 1.1; Câu 2.1 - 2.6 về thẩm quyền duyệt, kiểm tra hợp đồng, rà soát thanh toán thừa, deadline 11h40 & 17h, cân đối dòng tiền; Câu 3.1 & 3.2; Câu 4.1; Câu 5.1 - 5.4...), giúp người dùng nắm bắt 100% ngữ cảnh và đối chiếu chính xác giữa câu hỏi và câu trả lời.
  - **Khắc phục triệt để lỗi Web tự động reload mỗi vài phút**:
    - **Nguyên nhân 1**: Streamlit mặc định kích hoạt bộ theo dõi tệp `watchdog`, tự động trigger reload toàn bộ trang web mỗi khi phát hiện tệp tin đệm / log / tệp quét trong thư mục dự án thay đổi.
    - **Nguyên nhân 2**: Tồn tại tiến trình ngầm zombie cùng lắng nghe hoặc cạnh tranh kết nối websocket trên cổng 8501 làm đứt kết nối liên tục.
    - **Xử lý**: Thiết lập cấu hình cố định `fileWatcherType = "none"` trong `doichieu_web/.streamlit/config.toml`, loại bỏ hoàn toàn việc reload ngoài ý muốn; giải phóng các tiến trình zombie.
  - **Khắc phục lỗi "AI viết lại chưa hoạt động" (Đồng bộ Widget State Streamlit)**:
    - **Nguyên nhân**: Trong cơ chế hoạt động của Streamlit, các widget nhập liệu (`st.text_area`) khi gắn thuộc tính `key` sẽ ưu tiên tuyệt đối dữ liệu trong `st.session_state[widget_key]`. Việc chỉ cập nhật dictionary dữ liệu ngầm mà không đồng bộ vào `st.session_state[f"edit_q..._{eval_key}"]` khiến giao diện hiển thị lại văn bản cũ trước khi AI sinh xong.
    - **Xử lý**: Xây dựng 2 hàm đồng bộ `set_single_answer` và `set_form_answers`, trực tiếp cập nhật widget key của Streamlit trước khi gọi `st.rerun()`. Bổ sung thông báo `st.toast` xác nhận cập nhật tức thì trên màn hình.
  - **Tự động bóc tách & nạp câu trả lời từ phiếu có sẵn trên Odoo (`extract_answers_from_feedback_html`)**:
    - Xây dựng hàm phân tích HTML `extract_answers_from_feedback_html` trong `core/hr_appraisal.py`, tự động bóc tách 10 câu trả lời từ bảng HTML 2 cột trong trường `employee_feedback` của Odoo.
    - Khi người dùng chọn tháng đã có phiếu trên Odoo (ví dụ tháng 9 có phiếu `DG1980`), hệ thống tự động điền các câu trả lời thực tế đã nộp thay vì dùng bản nháp fallback.
    - Bổ sung nút bấm `🔄 Nạp từ Odoo` cạnh nút AI để người dùng có thể khôi phục lại câu trả lời gốc trên Odoo bất kỳ lúc nào.
  - Thanh hành động lưu Odoo: checkbox gửi duyệt ngay, nút `💾 Tạo / Cập nhật đánh giá lên Odoo` và nút link mở trực tiếp phiếu trên Odoo.

---

## [2026-11-02] - Tự động đối chiếu Khế ước vay MB/MSB, Phân lập TK DHP & Cơ chế Truy vết ngược Hóa đơn bán ra Odoo

### 🔍 Nhận diện Kế toán gõ nhầm mã FT (`UNC67211`) & Tối ưu hóa so khớp Đối tác 2 chiều (`entity_sim`)
- **Tình huống thực tế phát hiện (`UNC67211` vs `FT26299038995009` / `FT26299009460684`)**:
  - Khi thanh toán phí giải ngân `19.800 đ` ngày 26/10/2026 trên MBBank, kế toán tạo liên tiếp `UNC67210` (trả phí cho VKTech) và `UNC67211` (trả phí cho Phú Thịnh).
  - Do copy-paste diễn giải, kế toán đã điền nhầm mã `FT26299038995009` (của VKTech) vào diễn giải `UNC67211` (Phú Thịnh).
  - Thực tế ngân hàng có 2 lệnh chuyển riêng biệt cùng số tiền `19.800 đ`: `FT26299038995009` chuyển cho VKTech và `FT26299009460684` chuyển cho Phú Thịnh.
  - Ban đầu, tool ưu tiên ghép mã `FT26299038995009` cho `UNC67210`, khiến `UNC67211` bị đẩy sang nhóm "Hạch toán thừa MISA (vẫn đúng)", còn dòng Odoo `FT26299009460684` bị đẩy vào tab "Cần xử lý" (Odoo có – MISA không có).
- **Giải pháp & Nâng cấp thuật toán (`tools/doi_chieu_odoo_misa.py`)**:
  - **Tối ưu hóa Entity Similarity 2 chiều (`entity_sim`)**: Bổ sung `name_sim(no, nm, "contain")` cho phép đo lường độ bao hàm tên đối tác viết tắt trên sao kê ngân hàng (`CTY TNHH MTV SX VA KD PHU THINH`) nằm trong tên pháp nhân đầy đủ của MISA (`CÔNG TY TNHH MỘT THÀNH VIÊN SẢN XUẤT VÀ KINH DOANH PHÚ THỊNH`), đạt độ tương đồng 100%.
  - **Tự động bắt cặp thông minh theo số tiền và đối tác**: Khi mã FT trên MISA bị trùng/đã dùng bởi phiếu khác, hệ thống tự động tìm kiếm trong các giao dịch cùng ngày và cùng số tiền (`19.800 đ`), nhận diện đối tác Phú Thịnh và ghép chuẩn `UNC67211` với `FT26299009460684`.
  - **Ghi chú cảnh báo minh bạch cho kế toán**: Cập nhật ghi chú trên báo cáo đối chiếu: `"Diễn giải MISA ghi mã FT26299038995009; thực tế ngân hàng là mã FT26299009460684 (ghép theo số tiền và đối tác)"`.
  - **Hiệu quả**: Loại bỏ dứt điểm cảnh báo giả của `FT26299009460684` trong tab Cần xử lý, giảm dòng cần xử lý từ 25 xuống còn **24 dòng**, bảo toàn số liệu giữ vững **100% ĐẠT**.

### 🏦 Tự động đối chiếu Khế ước vay MB/MSB & Phân lập các khoản chi TK DHP (tab Quỹ MISA)
- **Phân lập các khoản chi TK DHP (`19077100539016-BLIEN@DHP_TCB_TT`)**:
  - **Bản chất nghiệp vụ**: Các khoản chi của tài khoản DHP được hạch toán ở phân hệ Quỹ (tiền mặt / quỹ 111x) trên MISA, không nằm trong file xuất tab Ngân hàng (112x). Do đó, khi đối chiếu sao kê ngân hàng với MISA tab Ngân hàng, các dòng này không có UNC đối ứng và gây nhiễu danh sách Cần xử lý.
  - **Nhận diện và phân luồng tự động (`tools/doi_chieu_odoo_misa.py`)**:
    - Thêm hàm `is_dhp(label)` nhận diện tài khoản DHP qua từ khóa `DHP` hoặc số tài khoản `19077100539016`.
    - Tự động xếp toàn bộ các dòng chi của TK DHP vào nhóm `"Chi TK DHP (hạch toán tab Quỹ MISA)"`, trạng thái `"Chi TK DHP (tab Quỹ MISA)"`, cách ghép `"TK DHP hạch toán Quỹ MISA"`.
    - Đưa nhóm này vào `WATCH_GROUPS` ("Dòng theo dõi"), loại bỏ 100% cảnh báo giả khỏi danh sách `Cần xử lý`.
  - **Tách riêng giao diện & xuất file Excel (`views/doi_chieu.py`, `core/runner.py`)**:
    - Thêm Tab chuyên biệt **"Chi TK DHP (n)"** trên giao diện Web Streamlit với banner giải thích nghiệp vụ rõ ràng, hỗ trợ hiển thị cả bảng trực quan và data grid.
    - Xuất sheet riêng `"Chi TK DHP (tab Quỹ)"` trong file Excel kết quả đối chiếu.
    - Cập nhật `core/runner.py` đọc và trả về `tables["dhp"]` độc lập.
- **Khảo sát & Tự động hóa Đối chiếu Khế ước Vay MBBank (`LD...`) vs MSB (`30000...`)**:
  - **Khảo sát cơ chế ngân hàng & cách hạch toán kế toán**:
    - **MBBank**: Sử dụng tiền tố khế ước nhận nợ `LD...` (vd: `LD2612758586`). Tiền gốc: `THANH TOAN GOC LD...` / `Thu goc khe uoc LD...`. Tiền lãi: `Thu lai khe uoc LD...` (trừ tự động hàng loạt ngày 25-28, 13:00-14:00, hơn 80 giao dịch lẻ).
    - **MSB**: Sử dụng STK vay tiền tố `30000xxxxxx` hoặc thấu chi `80003385052`. Trừ lãi tự động vào 19:00-19:15 ngày 25 (`Thu no vayTo Account 30000xxxxxx`).
    - **MISA/Odoo**: Trả gốc hạch toán `Nợ 34111 / Có 1121` (UNC khớp 1:1 hoặc 1:N tách đuôi `-01, -02...`). Trả lãi hạch toán `Nợ 635 / Có 1121` + `Nợ 335 / Có 1121`, kế toán gom hàng chục món lãi lẻ thành **1 UNC tổng duy nhất** cuối tháng (MB: `UNC67141: 156.836.584đ`, MSB: `UNC67130: 167.066.755đ`).
  - **Nâng cấp thuật toán đối chiếu vay (`tools/doi_chieu_odoo_misa.py`)**:
    - Nâng cấp regex `loan_re = r"\b(LD\d{9,}|30000\d{6})\b"` bóc tách chính xác mã khế ước MB và STK vay MSB trong cả diễn giải và mã giao dịch.
    - Xử lý đối chiếu 1:N cho các khế ước tất toán gốc có nhiều UNC con tách theo PO của MISA.
    - Nhận diện và gom các khoản trừ lãi định kỳ tự động lẻ vào nhóm `"Lãi vay ngân hàng (trích nợ tự động định kỳ)"` và UNC gom tháng vào nhóm `"Chi phí lãi vay gom tháng (đối chiếu tổng)"` thuộc `WATCH_GROUPS`.
  - **Hiệu quả thực tế**:
    - Số dòng cần xử lý (`n_need`) giảm mạnh từ **136 dòng xuống chỉ còn 25 dòng** (giảm **81.6%** khối lượng rà soát thủ công).
    - Bảo toàn số liệu (Conservation Check) đạt **100% ĐẠT** (Odoo 1.000 dòng, MISA 840 dòng, 0 dòng trùng/thiếu).

### 🎯 Cơ chế Truy vết ngược Hóa đơn bán ra Odoo (Reverse Invoice Tracing) cho giao dịch ẩn tên người chuyển
- **Giải quyết bài toán giao dịch NAPAS 24/7 bị ẩn người chuyển**:
  - Nhiều giao dịch báo có từ các ngân hàng (như Shinhan Bank, Techcombank, VPBank...) qua hệ thống NAPAS 24/7 bị cắt hoặc không trả về tên và số tài khoản người chuyển (`beneficiary_acct_name = False`, `beneficiary_acct_no = False`), điển hình là khoản `59.985.000đ` với diễn giải `BACH LIEN/ FINGER COTS, VALVE, / PAYMENT 09.2026-CONG TY TRA`.
  - Triển khai thuật toán **Truy vết ngược Hóa đơn bán ra Odoo** (`match_unpaid_invoices`) tại Lớp 1B trong `core/partner_classifier.py`:
    1. **Khớp số hóa đơn trong diễn giải**: Bắt các mẫu diễn giải `HD xxxx`, `HDO xxxx`, `Inv xxxx`, `HD so xxxx`... Xử lý cả thanh toán 100% hoặc thanh toán 1 phần (`[1 Phần HĐ]`).
    2. **Khớp chính xác số tiền với Hóa đơn bán ra**: Đối chiếu số tiền giao dịch ngân hàng với `amount_total` của 7.186 hóa đơn bán ra Odoo (`account.move` loại `out_invoice`, trạng thái chưa thanh toán). Nếu có nhiều hóa đơn trùng số tiền: tự động so khớp tiếp token tên khách hàng trong diễn giải, hoặc kỳ tháng thanh toán (`PAYMENT 09.2026`), hoặc nhóm cùng khách hàng, hoặc trả về danh sách ứng viên ưu tiên (`[100% HĐ - Đa ứng viên]`).
    3. **Khớp số nợ còn lại sau đợt 1**: Đối chiếu số tiền với nợ tồn `amount_residual` khi khách hàng thanh toán đợt 2 / tất toán nợ cũ.
- **Tạo tệp chỉ mục bộ nhớ đệm `tools/invoice_directory.json`**:
  - Chỉ mục nhanh 7.186 hóa đơn bán ra chưa thanh toán theo 3 chỉ mục: `by_no` (số HĐ), `by_total` (tổng tiền), `by_residual` (nợ còn lại). Dung lượng 1.5 MB, thời gian nạp bộ nhớ chỉ 20ms.
  - Tích hợp hàm `update_invoice_directory(conn, cfg)` tự động cập nhật tệp này từ Odoo XML-RPC khi có phiên làm việc mới (bỏ qua nếu tệp mới hơn 6 giờ).
- **Đồng bộ hiển thị thông minh trên Bảng sao kê Excel (`odoo_lay_giaodich.py`) & Báo cáo Đối chiếu (`doi_chieu_odoo_misa.py`)**:
  - Tự động điền tên khách hàng được truy vết `[Mã_KH] Tên KH (Truy vết từ HĐ ...)` vào cột **"Người thụ hưởng / chuyển"** và **"Người hưởng/chuyển (Odoo)"** khi dữ liệu gốc từ ngân hàng bị trống/False.
  - Cung cấp bằng chứng minh bạch trong cột **"Căn cứ nhận diện"**: ví dụ `[100% HĐ] Khớp chính xác số tiền với HĐ 1C26TAA-00006711 (59,985,000đ) - [KH0100] CÔNG TY TNHH MCNEX VINA`.
  - Cập nhật gợi ý định khoản chi tiết trong tab Cần xử lý / Gợi ý (`build_todo`): `💡 Khách hàng thanh toán: [100% HĐ] ... -> Lập phiếu thu Nợ 112 / Có 131`.
  - Cập nhật `sys.path` trong `tools/odoo_lay_giaodich.py` bảo đảm import `core.*` thông suốt khi chạy từ mọi thư mục.
  - Kiểm tra bảo toàn số liệu (Conservation Check) đạt 100% ĐẠT (500 dòng Odoo, 486 dòng MISA, 0 đồng lệch).

### ⚡ Tối ưu hóa hiệu năng & Độ mượt giao diện Web (Phase 1)
- **Loại bỏ `importlib.reload(...)` trong `app.py` và `views/shb_to_misa.py`**:
  - Xóa bỏ việc reload cưỡng chế `theme` và `shinhan_misa` trên mỗi lượt rerun của Streamlit, giữ nguyên cache bộ nhớ và giảm tải CPU máy client.
- **Session Caching cho meInvoice API (`views/khop_hoadon_ft.py`)**:
  - Lưu cache phiên làm việc `_meinv_session_cache` trong `st.session_state` (gồm `user_info`, `subscriber_id`, `organization_id`, `tax_code`).
  - Triệt tiêu hoàn toàn yêu cầu mạng HTTP GET lặp đi lặp lại tới máy chủ meInvoice mỗi khi bấm nút, gõ chữ hay chuyển tab, giảm độ trễ 0.5s - 2s trên mỗi tương tác.
  - Tự động hủy cache khi người dùng chủ động Đổi Token hoặc Quên Token.
- **In-memory mtime cache cho Phiếu báo nợ (`core/timesheet_kpi.py`)**:
  - Thêm cơ chế kiểm tra thời gian sửa đổi file `st_mtime` cho `_load_disk_cache()` và `_save_disk_cache()`.
  - Không đọc lại và parse 448 KB file `pbn_cache.json` từ đĩa nếu tệp không có thay đổi mtime, tăng tốc tải trang Dashboard đáng kể.
- **Vector hóa tìm kiếm giao dịch ngân hàng (`views/doi_chieu.py`)**:
  - Thay thế phương thức duyệt từng dòng $O(N \times M)$ `apply(..., axis=1)` bằng tìm kiếm vector hóa `str.contains(kw, regex=False, na=False)` trên các cột nghiệp vụ trọng điểm (`Mã giao dịch`, `Diễn giải`, `Người thụ hưởng`, `Đối tác`, `Phiếu MISA`, `Mã FT`, `Luồng thu`...).
  - Tăng tốc độ lọc hàng ngàn giao dịch ngân hàng tức thì, loại bỏ hiện tượng đơ UI khi gõ từ khóa tìm kiếm.
- **Bỏ theo dõi file video dung lượng lớn trên Git (`wallpaper/klee.mp4`)**:
  - Thực hiện `git rm --cached` cho tệp `wallpaper/klee.mp4` (18.7 MB) để tuân thủ `.gitignore`, giữ cho repository GitHub nhẹ, sạch và đồng bộ nhanh hơn, đồng thời bảo toàn file vật lý trên máy người dùng.

### 🧹 Dọn dẹp mã nguồn thừa & Quy hoạch thư mục lưu trữ `legacy/` (Phase 2)
- **Quy hoạch các công cụ dòng lệnh cũ vào `legacy/`**:
  - Di chuyển các script CLI độc lập không còn sử dụng:
    - `tools/khop_hoadon_theo_ft.py` -> `legacy/khop_hoadon_theo_ft.py`
    - `tools/lay_sao_ke_odoo.py` -> `legacy/lay_sao_ke_odoo.py`
    - `tools/tai_hoadon_meinvoice.py` -> `legacy/tai_hoadon_meinvoice.py`
    - `views/tai_hoadon_meinvoice.py` -> `legacy/tai_hoadon_meinvoice_view.py`
  - Tạo tệp `legacy/README.md` giải thích chi tiết mục đích lưu trữ và lịch sử của từng tệp script.
- **Xóa các file batch CLI thừa trong thư mục web**:
  - Xóa `chay_khop_hoadon_ft.bat`, `chay_lay_sao_ke_odoo.bat`, `chay_tai_hoadon_meinvoice.bat` để tránh gây nhầm lẫn cho người dùng cuối (mọi tác vụ đã chạy trực tiếp qua `chay_web.bat`).
- **Thư mục `tools/` tinh gọn**:
  - Thư mục `tools/` chỉ còn lưu giữ các công cụ lõi đang hoạt động phục vụ backend web (`doi_chieu_odoo_misa.py`, `odoo_lay_giaodich.py`, `guid_taikhoan.json`, `partner_directory.json`, `share.py`, `cloudflared.exe`).

## [2026-10-31] - Đối chiếu tự động 100% từ Odoo & Tự động nhận diện 2 luồng Thu (NCC hoàn tiền vs Khách hàng thanh toán)

### 💡 Thuật toán tự động nhận diện 2 luồng Thu tiền: NCC hoàn tiền vs Khách hàng thanh toán (`core/partner_classifier.py`, `tools/partner_directory.json`, `tools/odoo_lay_giaodich.py`, `tools/doi_chieu_odoo_misa.py`, `views/doi_chieu.py`)
- **Giải quyết bài toán phân luồng tiền vào của kế toán**:
  - Tiền báo có ngân hàng thực tế gồm 2 luồng nghiệp vụ khác nhau: **Khách hàng thanh toán** (cần định khoản Có 131) và **NCC hoàn tiền** (cần định khoản Có 331/1388 hoặc giảm chi phí mua hàng).
  - Trước đây hệ thống gom chung tất cả vào dòng Thu/Có, kế toán phải tự lọc thủ công từng dòng để tìm các khoản hoàn tiền từ NCC.
- **Xây dựng module lõi `core/partner_classifier.py` với Thuật toán nhận diện 5 lớp**:
  - *Lớp 0*: Lọc trước các khoản Chuyển tiền nội bộ (CTNB) và Lãi tiền gửi ngân hàng định kỳ để không bị nhầm lẫn vào luồng đối tác.
  - *Lớp 1 (100% tin cậy)*: Đối chiếu số tài khoản ngân hàng của người chuyển (`beneficiary_acct_no`) với kho 7.052 STK ngân hàng đối tác trên Odoo (`res.partner.bank`). Nếu STK thuộc NCC -> NCC hoàn tiền; nếu thuộc KH -> Khách hàng thanh toán.
  - *Lớp 2*: Đối chiếu mã đối tác Odoo (`matched_partner_id`) hoặc MISA (`Đối tượng MISA`), phân loại theo `supplier_rank` và `customer_rank`.
  - *Lớp 3*: Bóc tách mã Đơn Mua Hàng (`DMH\d+`, `PO\d+`) và các từ khóa hoàn tiền trong Diễn giải (`hoàn trả`, `hoàn tiền`, `back lại`, `trả lại tiền thừa`, `hủy đơn`, `thiếu hàng`, `đặt cọc`...).
  - *Lớp 4*: Khớp Mã số thuế (VAT) trong diễn giải và chuẩn hóa tên pháp nhân (`beneficiary_acct_name`).
  - *Lớp 5*: Xử lý đối tác 2 chiều (vừa là KH vừa là NCC) thông qua ngữ cảnh từ khóa hoàn tiền và đơn mua hàng.
- **Khởi tạo danh bạ đối tác siêu tốc `tools/partner_directory.json`**:
  - Nạp toàn bộ 6.886 STK và 16.437 đối tác Odoo vào tệp JSON đệm; tốc độ đọc bộ nhớ chỉ mất 36 mili-giây.
- **Tích hợp vào Báo cáo đối chiếu Excel và Giao diện Web**:
  - Bổ sung 2 cột `Luồng thu` và `Căn cứ nhận diện` trong sheet `Thu (Có)` của file Excel đối chiếu và sheet `Giao dịch` trích xuất Odoo.
  - Tự động phát hiện các khoản NCC hoàn tiền chưa hạch toán MISA, đưa vào nhóm `NCC hoàn tiền chưa có phiếu thu` và ưu tiên hiển thị trong tab **Cần xử lý** kèm gợi ý định khoản chi tiết: `💡 NCC hoàn tiền: Hạch toán Nợ 112 / Có 331 (hoặc giảm chi phí/1388) - Đối tác: [Tên NCC]`.
  - Giữ vững Kiểm tra bảo toàn số liệu (Conservation Check) đạt 100% ĐẠT.

### 🚀 Tính năng mới & Tự động hóa quy trình đối chiếu (`core/runner.py`, `views/doi_chieu.py`)
- **Lấy dữ liệu chứng từ MISA trực tiếp từ Odoo**:
  - Không cần phải vào phần mềm MISA để xuất file Excel `Thu__chi_tien.xlsx` thủ công rồi tải lên web nữa.
  - Tận dụng dữ liệu hạch toán MISA đã đồng bộ hoàn chỉnh lên Odoo model `account.payment` (BAWithDraw - UNC, BADeposit - NTTK) với độ phủ 100% chứng từ thu/chi.
  - Tự động trích xuất các phiếu thu/chi đã posted từ Odoo qua XML-RPC theo đúng khoảng ngày được chọn chỉ trong vài giây.
  - Vẫn giữ nguyên tùy chọn "Tôi tự tải file MISA lên (Thu__chi_tien.xlsx)" khi người dùng muốn đối chiếu thủ công với file Excel bên ngoài.
- **Quy trình đối chiếu tự động 100% (Full Cloud/API)**:
  - Khi người dùng chọn cả Sao kê ngân hàng và Chứng từ MISA đều "Lấy tự động từ Odoo", nút bấm kích hoạt: `⚡ Bắt đầu đối chiếu tự động (100% từ Odoo)`.
  - Chỉ cần chọn khoảng ngày và bấm nút, hệ thống tự động tải cả 2 nguồn từ Odoo và thực hiện đối chiếu trọn gói.

### ⚙️ Cải tiến lõi & Tự động ghép chuyển tiền nội bộ (`tools/doi_chieu_odoo_misa.py`, `tools/guid_taikhoan.json`)
- **Tích hợp danh mục 40 tài khoản ngân hàng chuẩn hóa (`tools/guid_taikhoan.json`)**:
  - Trích xuất toàn bộ 40 mã tài khoản công ty (`mi_company_bank_account_id` -> tên sổ ngân hàng Odoo) từ `res.partner.bank` và lịch sử MISA.
  - Nạp sẵn vào hàm `learn_guid_map`, giải quyết triệt để 100% tình trạng `(chưa rõ TK)` khi đọc dữ liệu từ `account.payment`.
- **Tự động ghép chuyển tiền nội bộ từ sao kê Odoo (`match_ctnb`)**:
  - Tự động nhận diện và ghép các cặp giao dịch Nợ - Có nội bộ trên sao kê Odoo (chuyển tiền giữa các tài khoản ngân hàng của công ty) khi chứng từ MISA chưa sync phiếu CTNB.
  - Ghép tự động 144 cặp giao dịch nội bộ (tương đương 48,1 tỷ đồng), đưa vào tab "Chuyển nội bộ" và loại bỏ 288 dòng khỏi bảng "Cần xử lý".
  - Bảo toàn 100% số liệu (Conservation Check: ĐẠT, Odoo và MISA mỗi dòng xuất hiện đúng 1 lần).

### 🛠️ Sửa lỗi & Nâng cấp công cụ Đẩy code GitHub (`day_len_github.bat`)
- **Khắc phục lỗi file script `day_len_github.bat` không chạy hoặc tắt ngay**:
  - Sửa lỗi mã hóa ký tự và định dạng xuống dòng CRLF trên Windows (`cmd.exe` bị lỗi seek byte offset khi gặp ký tự UTF-8 và khối lệnh lồng nhau `(...)`).
  - Tái cấu trúc script dùng nhãn `goto` thay vì khối lệnh `( ... )`, khắc phục hoàn toàn lỗi cú pháp dấu đóng ngoặc `)` và lỗi `Không was unexpected at this time`.
  - Tự động kiểm tra Git trong máy, hiển thị danh sách các file thay đổi, cho phép nhấn Enter để dùng commit message mặc định theo ngày hoặc tự nhập nội dung tùy chỉnh.
  - Tạo sẵn file `day_len_github.bat` và `chay_web.bat` ở cả thư mục gốc `D:\WEB_PORTAL\` lẫn `D:\WEB_PORTAL\doichieu_web\` để người dùng click đúp ở bất kỳ đâu cũng hoạt động ngay.

## [2026-10-30] - Đóng gói bộ hồ sơ Output gửi Ngân hàng MSB, phân loại theo tháng & cơ chế Skip trùng lặp

### 📦 Đóng gói trọn bộ hồ sơ đầu ra (Output Package) cho Ngân hàng MSB & Đối chiếu nội bộ (`core/excel_styler.py`, `core/ft_invoice_matcher.py`, `scripts/build_single_manifest.py`, `views/khop_hoadon_ft.py`)
- **Xuất file Bảng kê hóa đơn gửi MSB chuẩn 1:1 theo template ngân hàng**:
  - Viết mới hàm `export_msb_bank_statement_excel` trong `core/excel_styler.py`: Tái hiện chính xác 100% mẫu bảng kê từ `D:\WEB_PORTAL\Hóa đơn đầu vào\Bảng kê hóa đơn T09.26 - MSB.xlsx`.
  - Sheet `Đã có HĐ`, tiêu đề tại dòng 8, màu nền vàng `#FFFF00` in đậm, các cột từ B đến F: MST, Số HĐ, Ngày HĐ, Số Tiền hóa đơn, Ngày Thanh toán, Số tiền Thanh toán, Số FT.
  - Gom các hóa đơn cùng mã FT (ví dụ FT thanh toán nhiều hóa đơn như `FT26252TZCL4`) thành 1 dòng duy nhất, nối chuỗi số hóa đơn, ngày hóa đơn, tính tổng tiền hóa đơn và tiền thanh toán, áp dụng công thức Excel tự động tính chênh lệch `=D{r}-F{r}`.
  - Dòng tổng cộng tự động tính tổng tiền hóa đơn và tổng tiền thanh toán với định dạng số phân cách hàng nghìn.
- **Tự động nén toàn bộ hóa đơn PDF thành 1 file .zip duy nhất để đính kèm email**:
  - Hàm `create_monthly_invoices_zip` trong `core/ft_invoice_matcher.py`: Nén toàn bộ file PDF trong thư mục tháng (ví dụ: `Hóa đơn tháng 9`) thành `Hoa_don_T09.26_MSB.zip` với cấu trúc file phẳng ở thư mục gốc archive, thuận tiện để ngân hàng giải nén và kiểm tra.
- **Rút gọn ký hiệu Phân loại trong Bảng kê đối chiếu nội bộ**:
  - Script `scripts/build_single_manifest.py`: Rút gọn chuỗi phân loại dài dòng thành các mã ký hiệu súc tích: `1:1`, `1:N`, `N:1`, `Nội bộ`, `Chưa có` trên cả 3 sheets (Gộp, Chi tiết theo hóa đơn, Đối chiếu theo mã FT).
- **Hệ thống hóa thư mục đầu ra chuyên biệt `D:\WEB_PORTAL\Hóa đơn đầu vào\Trả hóa đơn MSB-TC\output`**:
  - Hàm `export_complete_output_package`: Tự động sinh trọn bộ 3 tệp hồ sơ đầu ra trực tiếp vào thư mục `D:\WEB_PORTAL\Hóa đơn đầu vào\Trả hóa đơn MSB-TC\output`.
  - Loại bỏ hoàn toàn việc lưu bản sao phân tán: Tinh chỉnh `scripts/build_single_manifest.py` và `core/ft_invoice_matcher.py` để file `BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx` chỉ lưu duy nhất tại thư mục `output`, không tự sinh ra thư mục gốc `WEB_PORTAL` hay thư mục `Trả hóa đơn MSB-TC`.
  - Cập nhật hàm `get_existing_output_pdfs` và `scan_output_folder_pdfs` tự động bỏ qua thư mục `output` để không làm sai lệch số đếm file PDF hóa đơn.
- **Tích hợp giao diện trực quan tại Bước 3 (`views/khop_hoadon_ft.py`)**:
  - Tự động đóng gói và xuất trọn bộ hồ sơ ngay khi chạy Bước 3 ("Bắt đầu đổi tên").
  - Bổ sung nút bấm độc lập "📦 Đóng gói trọn bộ hồ sơ Output" cho phép tái tạo bộ 3 file bất kỳ lúc nào mà không cần quét lại.
  - Hiển thị bảng điều khiển 4 nút bấm tiện lợi: tải Bảng kê MSB Excel, tải File ZIP hóa đơn, tải Bảng kê Đối chiếu nội bộ, và nút mở trực tiếp thư mục `output` bằng Windows Explorer.
  - Tự động nhận diện và hiển thị bộ hồ sơ đầu ra đã có sẵn trên ổ đĩa ngay khi người dùng truy cập trang mà không cần thao tác lại.

### 🗂️ Phân loại hóa đơn theo tháng & Lọc trùng lặp tăng tốc (`core/ft_invoice_matcher.py`, `views/khop_hoadon_ft.py`)
- **Tự động phân loại vào thư mục con theo tháng (`Hóa đơn tháng X`)**:
  - Bổ sung hàm `extract_month_subfolder(date_str)`: Nhận diện chính xác tháng 100% từ `Ngày GD` (ngày giao dịch trên sao kê ngân hàng), tuyệt đối không dùng `Ngày HĐ` để đảm bảo hóa đơn nằm đúng kỳ thanh toán đối chiếu với sổ phụ ngân hàng và phiếu báo nợ. Hỗ trợ đa định dạng (`YYYY-MM-DD`, `DD/MM/YYYY`, `datetime`, `Timestamp`).
  - Toàn bộ file PDF xuất ra khi khớp mã FT tại Bước 3 được tự động phân bổ vào các thư mục con bên trong `Trả hóa đơn MSB-TC` (ví dụ: `Hóa đơn tháng 9`, `Hóa đơn tháng 10`...).
  - Tự động gom và di chuyển an toàn toàn bộ 298 file PDF hiện có ở thư mục gốc vào đúng thư mục `Hóa đơn tháng 9`.
- **Cơ chế lọc bỏ qua đơn đã có sẵn (Incremental Skip Existing)**:
  - Khi người dùng thực hiện quét và xuất lại Bước 3, hệ thống tự động kiểm tra sự tồn tại của file đích tại thư mục tháng (`ideal_path`).
  - Nếu file đã tồn tại và dung lượng > 0: **Tự động bỏ qua (Skip)**, không thực hiện sao chép/di chuyển hay đọc lại nội dung PDF, giảm thời gian xử lý xuống còn vài mili-giây.
  - **Chỉ bổ sung các đơn chưa có**: Chỉ lọc ra các mã FT/hóa đơn thực sự còn thiếu để quét và bóc tách từ kho meInvoice đầu vào.
  - Hỗ trợ linh hoạt cả 2 chế độ: Sao chép (Copy) an toàn giữ nguyên kho gốc và Di chuyển (Cut).
  - Tự động xóa cache `_pdf_cache` sau khi xử lý để các hàm phân tích tình trạng (`analyze_transaction_status`) cập nhật số liệu tức thì.
- **Tối ưu trải nghiệm giao diện Bước 3 (`views/khop_hoadon_ft.py`)**:
  - Hiển thị thông báo tiến độ trực quan với ngôn ngữ kế toán giản dị, rõ ràng: số file bổ sung mới, số file đã có sẵn được bỏ qua, số file đã phân loại vào thư mục tháng.
  - Hiển thị nhãn các thư mục tháng đã tạo và liên kết mở thư mục kết quả.
  - Phân tách 4 bảng chi tiết trong Expanders:
    1. Giao dịch chưa có / thiếu hóa đơn cần bổ sung.
    2. Danh sách file PDF mới bổ sung trong đợt này.
    3. Danh sách file đã có sẵn (tự động bỏ qua).
    4. Danh sách file đã phân loại vào thư mục tháng.
- **Hợp nhất Báo cáo Master & Cập nhật Hyperlink (`scripts/build_single_manifest.py`)**:
  - Cập nhật công thức Hyperlink mở file PDF trong `BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx` trỏ chính xác vào thư mục tháng tương ứng (`Hóa đơn tháng 9/<Mã_FT>.pdf`).
  - Đồng bộ thuật ngữ đơn giản ("Phân loại", "Ghi chú", "Tình trạng"), không dùng các từ kỹ thuật phức tạp.

---

## [2026-10-29] - Dọn dẹp dự án, chuẩn hóa tài liệu & tối ưu đối chiếu

### 🧹 Dọn dẹp & Tinh gọn cấu trúc (Cleanup)
- **Xóa file rác phân tích tạm thời**: Đã xóa `D:\WEB_PORTAL\patch_manifest.py` (script patch tạm thời của AI) và `doichieu_web\tools\doi_chieu_odoo_misa.py.bak` (bản backup thừa).
- **Quy hoạch sơ đồ & tài liệu**: Chuyển file `mermaid-diagram.svg` vào `docs/diagrams/workflow_khop_ft.svg` chuẩn mực.
- **Phân loại script phụ trợ**: Thêm `scripts/README.md` giải thích mục đích của các script tạo file mẫu (`build_sample_manifest.py`, `build_single_manifest.py`).
- **Ghi chú tính năng cũ/đã gộp**: Gắn nhãn `DEPRECATED / MERGED` ở đầu `views/tai_hoadon_meinvoice.py` để làm rõ lý do trang này không nằm trong menu chính (đã tích hợp vào `views/khop_hoadon_ft.py` Tab 2).
- **Cải tiến `.gitignore`**: Bổ sung tự động bỏ qua `*.bak`, `*.tmp`, `~*`, `~$*.xlsx`.
- **Nâng cấp `day_len_github.bat`**: Tự động kiểm tra `git status`, nhắc nhập commit message, tự động `git add .`, `git commit` và `git push origin main` an toàn chỉ với 1 cú click.

### ⚙️ Cải tiến lõi & Thuật toán
- **`tools/doi_chieu_odoo_misa.py`**:
  - **Tự động gom lãi vay giải ngân ngân hàng (MSB Loan Interest Pooling)**:
    - Bổ sung bước `a3c` trong `match_chi`: tự động gom các khoản trừ nợ lãi tự động micro-debit ngày 25-26 hàng tháng (`Thu no vayTo Account`, `Thu lai khe uoc`) với chứng từ UNC tổng trên MISA (`Chi lãi giải ngân tháng MM.YYYY` / payee BANK7...).
    - Khớp hoàn hảo 42 giao dịch MSB ngày 26/10/2026 (`167,066,755` VND với `UNC67130`) và 43 giao dịch MSB ngày 26/09/2026 (`179,314,995` VND với `UNC64360`).
    - Giảm ngay 87 dòng trong "Cần xử lý", bảo toàn số liệu 100% (Conservation Check: PASS).
  - Bổ sung quy tắc khử trùng lặp giao dịch STAN (STAN deduplication) theo mã tham chiếu `Q\d{7}` kết hợp tên nhà cung cấp (`payee`).
  - Hỗ trợ thêm các nhóm hạch toán đặc thù: Lệch ngày hạch toán (cần sửa ngày MISA), Bù trừ nội bộ (CTNB), Chi lương qua phân hệ Lương MISA.
  - Tăng ngưỡng sai số làm tròn số tiền (`ROUND_TOL` = 1,000 VND).
  - Tự động cấu hình `sys.stdout/stderr` UTF-8 trên Windows tránh lỗi UnicodeEncodeError.

### ⚡ Tối ưu hóa hiệu năng (Performance Optimization - Nhóm 1 & Nhóm 2)
- **Tối ưu hóa tốc độ đối chiếu Odoo - MISA (`tools/doi_chieu_odoo_misa.py`)**:
  - **Tăng tốc tạo gợi ý ghép gấp 27 lần**: Thay thế thuật toán lồng $O(|B| \times |\text{dirc}|)$ bằng cấu trúc **Inverted Index theo token đối tác** và tiền lọc date/amount, giảm thời gian `build_suggestions` từ **41.25 giây xuống chỉ còn 1.52 giây**.
  - **Tối ưu hóa vòng lặp ghép Chuyển tiền nội bộ (`match_ctnb`)**: Trích xuất trước danh sách tuples `(idx, time, acct)` trước vòng lặp lồng, loại bỏ chi phí tạo hàng vạn đối tượng Pandas Series.
  - **Tối ưu hóa bộ lọc `_eval_pair`**: Kiểm tra trước chênh lệch số tiền và ngày trước khi tính độ tương đồng chuỗi `entity_sim`.
  - **Tổng thời gian đối chiếu**: Giảm từ **~94 giây xuống chỉ còn ~25-30 giây** (nhanh hơn gấp 3-4 lần).
- **Tối ưu Live Wallpaper & Tốc độ tải trang Streamlit (`core/theme.py`)**:
  - Chuyển Live Wallpaper từ chuỗi Base64 11MB sang phục vụ tĩnh HTTP streaming qua `enableStaticServing` (`/app/static/{wp}`), giải phóng 11MB payload dữ liệu trên mỗi lượt click tương tác web.
  - Video phát mượt mà hơn nhờ tận dụng bộ giải mã phần cứng (hardware accelerated video decoding) của trình duyệt và cơ chế disk caching.
  - Cache nội dung file `fonts.css` trong RAM thay vì đọc lại từ ổ cứng ở mỗi lần render trang.
- **Gỡ bỏ tải lại mã nguồn lặp (`importlib.reload`)**:
  - Gỡ bỏ các dòng `importlib.reload(...)` trên `app.py`, `views/home.py`, `views/khop_hoadon_ft.py`, `views/tai_hoadon_meinvoice.py`. Python tái sử dụng bytecode đã biên dịch, loại bỏ hoàn toàn độ trễ khi click nút hoặc đổi tab.
- **Khắc phục nghẽn I/O ổ đĩa khi tách PDF (`core/tach_dmh.py`)**:
  - Sửa lỗi quét thư mục $O(N^2)$ trong hàm `save_to_dir`: chỉ quét danh sách file PDF hiện có 1 lần duy nhất trước vòng lặp, thay vì quét lại toàn bộ ổ đĩa ở mỗi trang PDF.
- **Cache mtime thư mục xuất hóa đơn (`core/ft_invoice_matcher.py`)**:
  - Bổ sung hàm `get_existing_output_pdfs` sử dụng `os.scandir` kết hợp bộ nhớ đệm `mtime` thư mục, loại bỏ việc `os.walk` đĩa liên tục trên giao diện Khớp FT.
- **Tăng tốc độ đọc file Excel ngân hàng lớn (`core/ft_invoice_matcher.py`, `core/shinhan_misa.py`)**:
  - Nâng cấp `parse_statement` và `parse_shinhan_excel` sử dụng `openpyxl.load_workbook(..., data_only=True, read_only=True)` và `iter_rows(values_only=True)` dạng streaming, tăng tốc độ đọc từ 3-5 lần và giảm 70% RAM tiêu thụ.
- **Tối ưu đọc Excel đối chiếu Odoo - MISA (`tools/doi_chieu_odoo_misa.py`, `core/runner.py`)**:
  - Giới hạn `pd.read_excel(..., nrows=40)` trong `_header_row` để tìm header nhanh tức thì thay vì đọc toàn bộ file.
  - Tái sử dụng đối tượng `pd.ExcelFile` trong `read_odoo` và `core/runner.py` để tránh giải nén file ZIP Excel lặp đi lặp lại.
- **Đồng bộ Pixel Art Icon (`core/pixel_icons.py`)**:
  - Ánh xạ chính xác key `"khop-hoa-don-ft": "khop_hoadon_ft"` trong `get_css_sidebar_overrides()` giúp icon pixel art hiển thị sắc nét trên thanh điều hướng.

### 🗂️ Nâng cấp Tách Phiếu Báo Nợ & Quản lý Bộ nhớ (Session State)
- **Cải tiến tự động mở và làm nổi thư mục Explorer (`core/tach_dmh.py`)**:
  - Áp dụng kỹ thuật giải tỏa Foreground Lock của Windows bằng COM `Shell.Application` kết hợp mô phỏng phím ALT (`SendKeys('%')`), giúp cửa sổ Explorer sau khi tách file tự động bật nổi lên màn hình (foreground pop-up) ngay lập tức, không còn bị ẩn sau trình duyệt.
- **Tối ưu trải nghiệm màn hình Tách Phiếu Báo Nợ (`views/tach_dmh.py`)**:
  - Gỡ bỏ hộp thoại Modal Pop-up (`@st.dialog`) gây phiền toái; hiển thị kết quả trực tiếp và mở thư mục tự động.
  - Loại bỏ checkbox riêng lẻ `td_open_auto`, tích hợp thành tính năng mặc định khi người dùng tick "Lưu bản sao vào thư mục máy tính".
- **Bổ sung tính năng giải phóng RAM / Làm mới phiên làm việc (Session State RAM Cleanup)**:
  - Bổ sung các nút bấm "🧹 Làm mới phiên (Xóa RAM)" trên:
    - `views/khop_hoadon_ft.py`: Giải phóng toàn bộ DataFrame mapping và cache quét hóa đơn meInvoice.
    - `views/doi_chieu.py`: Giải phóng dữ liệu hàng nghìn giao dịch sao kê Odoo và kết quả đối chiếu MISA.
    - `views/tach_dmh.py`: Giải phóng mảng bytes nén ZIP và bảng lịch sử trang đã tách.

### 🎨 Tinh chỉnh Hiển thị Live Wallpaper & Độ tương phản giao diện (`core/theme.py`)
- **Hỗ trợ tối ưu hình nền chuẩn Ultra-Wide 21:9 & Tùy chỉnh độ tối viền nền (Vignette Darkness Control)**:
  - Loại bỏ các chế độ crop/ambient phức tạp, chuyển sang cơ chế hiển thị toàn màn hình native tràn viền chuẩn tỷ lệ Ultra-Wide 21:9 (3440x1440 / 2560x1080), khớp khít 100% khung nhìn, không bị cắt xén hay méo hình.
  - Bổ sung tính năng **Tùy chỉnh độ tối viền nền (`sidebar_darkness_control`)** ngay trên thanh Sidebar với thanh trượt trực quan từ **0% đến 100%**:
    - `0%`: Nền hoàn toàn trong suốt, sáng rõ 100% chi tiết gốc của hình nền.
    - `15%` *(Mặc định)*: Viền tối nhẹ nhàng, êm dịu mắt, tôn lên độ sâu của màn hình.
    - `50% - 100%`: Tăng độ tối viền (vignette) theo nhu cầu khi cần tập trung cao độ vào số liệu bảng tính.
  - Tự động lưu lựa chọn của người dùng trong `st.session_state` và cập nhật trực tiếp hiệu ứng chuyển màu mềm mại (`transition: background 0.3s ease`).
- **Hỗ trợ đa định dạng Live Wallpaper**:
  - Cập nhật hàm `find_live_wallpaper()` và `inject()` tự động nhận diện cả video động (`.mp4`, `.webm`, `.mov`, `.mkv`) và hình nền tĩnh 1080p (`.png`, `.jpg`, `.jpeg`, `.webp`, `.gif`), tự động xuất thẻ media phù hợp.
- **Giảm độ tối lớp phủ đen trong suốt (Dark Overlay Optimization)**:
  - Tinh chỉnh gradient lớp phủ `.live-wallpaper-overlay` từ mức quá tối `42% - 88%` (`rgba(11, 15, 25, 0.42) ... rgba(11, 15, 25, 0.88)`) xuống mức trong trẻo, gần như trong suốt `0% - 16%` (`rgba(11, 15, 25, 0.0) ... rgba(11, 15, 25, 0.16)`).
  - Giúp hình nền giữ trọn vẹn màu sắc rực rỡ, độ sáng và chi tiết ban đầu mà không bị ám đen u tối.
  - Bổ sung `text-shadow: 0 2px 8px rgba(0,0,0,0.5)` cho các tiêu đề (h1-h4) để đảm bảo chữ trắng luôn nổi bật, sắc nét trên mọi nền ảnh sáng.
  - Tích hợp `importlib.reload(theme)` vào `app.py` và khởi động lại tiến trình Streamlit server để cập nhật giao diện trực tiếp trên trình duyệt.
- **Tăng độ trong suốt cho các thẻ Liquid Glass**:
  - Tinh chỉnh độ đục nền của các thẻ card (`[class*="st-key-card_"]`), thanh sidebar và metric từ `0.65 - 0.78` xuống `0.55 - 0.72` kết hợp `backdrop-filter: blur(20px)`, giúp nền wallpaper hiển thị lung linh xuyên qua lớp kính mờ nhưng vẫn đảm bảo chữ trắng và các badge tương phản cao, dễ đọc 100%.

### 🤖 Chuẩn hóa tài liệu cho AI Agents
- Tạo `AGENTS.md` và `PROJECT_STRUCTURE.md` hỗ trợ đa nền tảng chatbox (ChatGPT, Claude, Cursor, Copilot, Gemini...) để bất kỳ Agent nào tham gia dự án cũng nắm bắt kiến trúc và quy ước trong 30 giây.

---

## [2026-10-28] - Nâng cấp module Khớp hóa đơn FT & Báo cáo Master Excel

### 🚀 Nâng cấp nghiệp vụ Khớp hóa đơn FT (`views/khop_hoadon_ft.py`, `core/ft_invoice_matcher.py`)
- Bổ sung hàm `analyze_transaction_status(...)` trong `core/ft_invoice_matcher.py` để phân loại trạng thái ở cấp độ từng lệnh chi ngân hàng:
  1. **Đã hoàn tất (100% hóa đơn)**: Đã bóc tách, có hóa đơn meInvoice và đã đổi tên PDF thành công.
  2. **Chưa đủ / Thiếu 1 phần**: Giao dịch nhiều đợt thanh toán, thiếu hóa đơn gối đầu các tháng khác.
  3. **Chưa có file / Cần bổ sung**: PO chưa tạo hóa đơn mua hàng (Vendor Bill) trên Odoo, hoặc hóa đơn xuất tháng khác.
  4. **Chuyển khoản / Tạm ứng nội bộ**: Miễn trừ (không yêu cầu hóa đơn).
- Hiển thị 5 thẻ tiến độ trực quan (Metrics Cards) ngay trên giao diện Streamlit.
- Thêm nút tải bảng kê Excel các giao dịch cần bổ sung hóa đơn (`DANH_SACH_GIAO_DICH_CAN_BO_SUNG_HOA_DON.xlsx`) định dạng layout kế toán chuyên nghiệp.

### 📄 Module định dạng Excel chuẩn (`core/excel_styler.py`)
- Tạo mới module `excel_styler.py` sử dụng thư viện `openpyxl`.
- Cung cấp hàm `export_formatted_missing_excel(...)` hỗ trợ: bảng màu chuẩn nhận diện (Navy, Teal), viền ô kế toán, tự động chỉnh độ rộng cột, định dạng tiền tệ `#,##0 "VND"`, tô màu Badge theo mức độ ưu tiên.

---

## [2026-10-27] - Tích hợp quản lý thông tin tải hóa đơn meInvoice
- Hoàn thiện tính năng tải hàng loạt hóa đơn từ MISA meInvoice qua Web Token (không cần mua gói Open API).
- Hỗ trợ tải trực tiếp về thư mục máy tính và đóng gói file ZIP tải qua trình duyệt.
- Tự động lưu Token và thư mục mặc định an toàn bằng Windows DPAPI (`core/secrets_store.py`).

---

## [2026-10-26] - Khởi tạo dự án & Đẩy lên GitHub lần đầu (Initial Commit)
- Xây dựng cổng thông tin nội bộ trên nền tảng **Streamlit**:
  - `views/home.py`: Trung tâm điều hành, theo dõi thanh toán hàng ngày, tự động chốt KPI & gửi timesheet lên Odoo.
  - `views/doi_chieu.py`: Trích xuất sao kê tất cả ngân hàng từ Odoo và đối chiếu chênh lệch với phần mềm MISA.
  - `views/kiem_tra_po.py`: Tra cứu thông tin PO và ghi chú của đội mua hàng trên Odoo.
  - `views/tach_dmh.py`: Tách file PDF giấy báo nợ ngân hàng MSB theo mã đơn mua hàng (DMH).
  - `views/shb_to_misa.py`: Phân tích sao kê thẻ tín dụng Shinhan, bóc tách tài khoản 6422 và xuất file import MISA.
- Tạo kho lưu trữ Git và đẩy lên GitHub: `https://github.com/TrallaleroTrallalaTheShark/ACC-toolbox.git`.
