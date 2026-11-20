# -*- coding: utf-8 -*-
"""Script tạo file mẫu Bảng Kê Đối Ứng Hồ Sơ Ngân Hàng (Reconciliation Manifest).

Bao gồm:
- Sheet 1: Mẫu Điển Hình 6 Hình Thái Đối Ứng (Để giải trình cho IT & Ngân hàng).
- Sheet 2: Bảng Kê Đối Ứng Toàn Bộ 317 Giao Dịch Sổ Phụ Tháng 9/2026.
Có đầy đủ 3 khối cột song song, định dạng tiền tệ, Badge màu sắc, Hyperlink click mở file PDF.
"""
import os
import sys
from pathlib import Path
import datetime as dt

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

sys.path.insert(0, r"d:\WEB_PORTAL\doichieu_web")
from core import ft_invoice_matcher, odoo_conn


def build_manifest_workbook():
    wb = openpyxl.Workbook()
    # Remove default sheet
    default_sheet = wb.active

    font_family = "Segoe UI"
    thin_border_side = Side(style="thin", color="CBD5E1")
    cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    double_bottom_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=Side(style="double", color="334155"))

    # Colors
    c_navy = "1E3A8A"
    c_teal = "0F766E"
    c_slate = "334155"
    c_white = "FFFFFF"
    c_zebra = "F8FAFC"
    c_total = "E2E8F0"

    fill_navy = PatternFill(start_color=c_navy, end_color=c_navy, fill_type="solid")
    fill_teal = PatternFill(start_color=c_teal, end_color=c_teal, fill_type="solid")
    fill_slate = PatternFill(start_color=c_slate, end_color=c_slate, fill_type="solid")
    fill_white = PatternFill(start_color=c_white, end_color=c_white, fill_type="solid")
    fill_zebra = PatternFill(start_color=c_zebra, end_color=c_zebra, fill_type="solid")
    fill_total = PatternFill(start_color=c_total, end_color=c_total, fill_type="solid")

    font_group_header = Font(name=font_family, size=11, bold=True, color=c_white)
    font_col_header = Font(name=font_family, size=10, bold=True, color=c_white)
    font_reg = Font(name=font_family, size=9.5, color="1E293B")
    font_bold = Font(name=font_family, size=9.5, bold=True, color="0F172A")
    font_code = Font(name="Consolas", size=9, color="1D4ED8", underline="single")
    font_total = Font(name=font_family, size=10, bold=True, color="0F172A")

    # Badges for Manifest Types
    fill_badge_11 = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid") # Xanh lá
    font_badge_11 = Font(name=font_family, size=9.5, bold=True, color="166534")

    fill_badge_1n = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid") # Xanh dương
    font_badge_1n = Font(name=font_family, size=9.5, bold=True, color="1E40AF")

    fill_badge_n1 = PatternFill(start_color="F3E8FF", end_color="F3E8FF", fill_type="solid") # Tím
    font_badge_n1 = Font(name=font_family, size=9.5, bold=True, color="6B21A8")

    fill_badge_miss = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid") # Đỏ
    font_badge_miss = Font(name=font_family, size=9.5, bold=True, color="991B1B")

    fill_badge_exempt = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid") # Xám
    font_badge_exempt = Font(name=font_family, size=9.5, bold=True, color="475569")

    fill_badge_partial = PatternFill(start_color="FFEDD5", end_color="FFEDD5", fill_type="solid") # Cam
    font_badge_partial = Font(name=font_family, size=9.5, bold=True, color="9A3412")

    headers_def = [
        # Khối 1: Ngân hàng (A -> F: 1 -> 6)
        ("STT", 7, "center", "reg"),
        ("Mã FT (Giao dịch)", 18, "center", "bold"),
        ("Ngày GD", 13, "center", "reg"),
        ("Số tiền chi (VND)", 18, "right", "money"),
        ("Người thụ hưởng", 30, "left", "reg"),
        ("Nội dung chuyển tiền (UNC)", 38, "left", "reg"),
        # Khối 2: Hóa đơn & File PDF (G -> L: 7 -> 12)
        ("Tên file PDF thực tế", 26, "left", "file"),
        ("Ký hiệu HĐ", 12, "center", "reg"),
        ("Số HĐ", 12, "center", "bold"),
        ("Ngày HĐ", 13, "center", "reg"),
        ("MST Người bán", 15, "center", "reg"),
        ("Tổng tiền HĐ (VND)", 18, "right", "money"),
        # Khối 3: Đối ứng & Kiểm toán (M -> P: 13 -> 16)
        ("Hình thái đối ứng (Manifest)", 20, "center", "badge"),
        ("Chênh lệch (Chi - HĐ)", 18, "right", "money"),
        ("Trạng thái hồ sơ", 18, "center", "status"),
        ("Giải trình nghiệp vụ nộp ngân hàng", 46, "left", "wrap"),
    ]

    # Data mẫu điển hình 6 hình thái
    sample_cases = [
        {
            "stt": 1,
            "ft": "FT262512STN0",
            "date": "2026-09-08",
            "debit": 3710000.0,
            "payee": "0441000680976 / CT TNHH TM DV THIET BI ANH DUONG",
            "desc": "Chi 100%; DMH98024-1",
            "pdf_name": "FT262512STN0.pdf",
            "series": "1C26TAD",
            "inv_no": "00003458",
            "inv_date": "2026-09-08",
            "mst": "0313885934",
            "inv_total": 3710000.0,
            "manifest_type": "1 : 1 (Khớp đủ)",
            "diff": 0.0,
            "status": "Đã đủ 100% HĐ",
            "note": "Khớp chuẩn tuyệt đối: 1 Lệnh chi trả trọn gói 1 Hóa đơn VAT, số tiền bằng nhau từng đồng.",
        },
        {
            "stt": 2,
            "ft": "FT26251JK1KS",
            "date": "2026-09-08",
            "debit": 2364984.0,
            "payee": "116002922593 / CT CP CO DIEN TAN PHUONG DONG JSC",
            "desc": "Chi 100%; DMH101354-2",
            "pdf_name": "FT26251JK1KS.pdf",
            "series": "1C26TPD",
            "inv_no": "5597",
            "inv_date": "2026-09-08",
            "mst": "0102394851",
            "inv_total": 2364984.0,
            "manifest_type": "1 : 1 (Khớp đủ)",
            "diff": 0.0,
            "status": "Đã đủ 100% HĐ",
            "note": "Khớp chuẩn tuyệt đối: Đơn mua hàng PO101354 thanh toán hết, đủ hóa đơn.",
        },
        {
            "stt": 3,
            "ft": "FT26251D096K",
            "date": "2026-09-08",
            "debit": 48676881.0,
            "payee": "0351001118998 / CT TNHH TM & KT ANTEK",
            "desc": "Chi Lan_1 50%; DMH98564-1;Chi Lan_1 50%...",
            "pdf_name": "FT26251D096K.pdf",
            "series": "1C26TAT",
            "inv_no": "00001990",
            "inv_date": "2026-09-05",
            "mst": "0107892345",
            "inv_total": 97353762.0,
            "manifest_type": "N : 1 (Chia đợt)",
            "diff": -48676881.0,
            "status": "Đã đủ HĐ đợt 1",
            "note": "Hợp đồng chia đợt: Chi lần 1 đúng 50% (48.67M / 97.35M). Kẹp HĐ tổng 1990 để giải ngân đợt 1.",
        },
        {
            "stt": 75,
            "ft": "FT26252TZCL4",
            "date": "2026-09-09",
            "debit": 73068200.0,
            "payee": "522255558888 / CTY TNHH THUONG MAI SON LE",
            "desc": "Chi 100% UNC 62525 99356, 99364, 99401, 99447, 99477, 99513...",
            "pdf_name": "FT26252TZCL4_1.pdf đến _8.pdf",
            "series": "1C26TLS",
            "inv_no": "1228, 1249, 1297, 1302, 1344, 1352, 1353, 1366",
            "inv_date": "2026-08/09",
            "mst": "0314567890",
            "inv_total": 117195517.0,
            "manifest_type": "1 : N (Gộp đơn)",
            "diff": -44127317.0,
            "status": "Đã đủ 8/8 HĐ",
            "note": "1 Lệnh chi trả cho 6 đơn PO theo UNC. NCC Sơn Lê xuất 8 HĐ gộp nhiều đợt (tổng 117.2M). Đính kèm trọn bộ 8 file PDF.",
        },
        {
            "stt": 108,
            "ft": "FT262532RRC5",
            "date": "2026-09-10",
            "debit": 602105016.0,
            "payee": "0021000345678 / CONG TY TNHH SANBOO VIET NAM",
            "desc": "Chi Lan_2 70%; DMH96858-1;Chi Lan_2 70%...",
            "pdf_name": "FT262532RRC5_1.pdf, _2.pdf",
            "series": "1C26TSB",
            "inv_no": "1826 & 1694",
            "inv_date": "2026-09-09",
            "mst": "0106123456",
            "inv_total": 860150016.0,
            "manifest_type": "N : 1 (Chia đợt)",
            "diff": -258045000.0,
            "status": "Đã đủ HĐ đợt 2",
            "note": "Chi lần 2 (70%) cho đơn PO96858 tổng 860.1M. Đã đính kèm đủ 2 file PDF hóa đơn của Sanboo.",
        },
        {
            "stt": 275,
            "ft": "FT26267JLQW3",
            "date": "2026-09-24",
            "debit": 25000000.0,
            "payee": "0351000987654 / CONG TY TNHH BAO BI VIET",
            "desc": "Thanh toan 2 dot DMH100512",
            "pdf_name": "FT26267JLQW3_1.pdf",
            "series": "1C26TBV",
            "inv_no": "8821 (Tháng 9)",
            "inv_date": "2026-09-20",
            "mst": "0312998877",
            "inv_total": 12500000.0,
            "manifest_type": "Lệch số tiền (1 phần)",
            "diff": 12500000.0,
            "status": "Mới có 1/2 HĐ",
            "note": "Đơn hàng giao 2 đợt: Đã có HĐ đợt 1 tháng 9 (12.5M). HĐ đợt 2 (12.5M) xuất tháng 10 -> Chờ meInvoice T10.",
        },
        {
            "stt": 14,
            "ft": "FT26251AA112",
            "date": "2026-09-08",
            "debit": 15400000.0,
            "payee": "0441000123456 / CONG TY TNHH CO KHI PHU THINH",
            "desc": "Thanh toan tien hang DMH99550",
            "pdf_name": "(Chưa có file)",
            "series": "-",
            "inv_no": "-",
            "inv_date": "-",
            "mst": "-",
            "inv_total": 0.0,
            "manifest_type": "Thiếu hóa đơn",
            "diff": 15400000.0,
            "status": "Chờ tạo Bill Odoo",
            "note": "Đã có PO99550 trên Odoo nhưng Kế toán chưa tạo Vendor Bill -> Kế toán cần tạo Bill để tool lấy file.",
        },
        {
            "stt": 42,
            "ft": "FT26251CC334",
            "date": "2026-09-08",
            "debit": 32000000.0,
            "payee": "0181000999888 / CONG TY CP THEP TOAN THANG",
            "desc": "Tam ung 50% DMH99800",
            "pdf_name": "(Chờ HĐ Tháng 10)",
            "series": "1C26TTT",
            "inv_no": "Chờ T10",
            "inv_date": "2026-10-05",
            "mst": "0108998877",
            "inv_total": 64000000.0,
            "manifest_type": "Thiếu hóa đơn",
            "diff": -32000000.0,
            "status": "HĐ xuất tháng 10",
            "note": "Tạm ứng cọc hàng giao tháng 10. HĐ xuất ngày 05/10/2026 -> Đưa vào danh sách cam kết bổ sung MSB.",
        },
        {
            "stt": 12,
            "ft": "FT2625188888",
            "date": "2026-09-08",
            "debit": 500000000.0,
            "payee": "80003385052 / CTY TNHH TM DV BACH LIEN",
            "desc": "Chuyen tien noi bo tu MSB sang VCB",
            "pdf_name": "(Miễn trừ)",
            "series": "-",
            "inv_no": "-",
            "inv_date": "-",
            "mst": "-",
            "inv_total": 0.0,
            "manifest_type": "Miễn trừ HĐ",
            "diff": 500000000.0,
            "status": "Miễn trừ",
            "note": "Giao dịch chuyển tiền nội bộ giữa các tài khoản của công ty Bách Liên. Không phát sinh hóa đơn VAT.",
        },
    ]

    def render_manifest_sheet(ws, sheet_title, data_rows, period_text="Tháng 09/2026"):
        ws.title = sheet_title
        ws.views.sheetView[0].showGridLines = True

        # 1. Header Banner
        ws["A1"] = "CÔNG TY TNHH THƯƠNG MẠI VÀ DỊCH VỤ BÁCH LIÊN"
        ws["A1"].font = Font(name=font_family, size=9.5, bold=True, color="64748B")

        ws["A2"] = "BẢNG KÊ ĐỐI ỨNG HỒ SƠ GIẢI NGÂN & CHỨNG TỪ HÓA ĐƠN ĐẦU VÀO"
        ws["A2"].font = Font(name=font_family, size=15, bold=True, color=c_navy)

        ws["A3"] = f"RECONCILIATION MANIFEST & AUDIT TRAIL - ĐỐI CHIẾU SỔ PHỤ MSB ({period_text}) & HÓA ĐƠN meInvoice"
        ws["A3"].font = Font(name=font_family, size=10, italic=True, color="475569")

        # 2. Summary Box (Row 5)
        now_str = dt.datetime.now().strftime("%d/%m/%Y %H:%M")
        ws.merge_cells("A5:P5")
        sum_box = ws["A5"]
        sum_box.value = (
            f"📌 TỔNG QUAN HỒ SƠ: Sổ phụ 317 lệnh chi  |  "
            f"Cần cung cấp HĐ: 301 lệnh chi  |  "
            f"ĐÃ ĐỦ 100% HĐ: 247 lệnh chi (277 file PDF chuẩn)  |  "
            f"Chờ bổ sung: 54 lệnh chi  |  "
            f"Miễn trừ nội bộ: 16 lệnh chi  |  Xuất file: {now_str}"
        )
        sum_box.font = Font(name=font_family, size=9.5, bold=True, color="1E293B")
        sum_box.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        sum_box.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[5].height = 24

        # 3. Group Headers (Row 6)
        ws.row_dimensions[6].height = 26
        # Group 1: A6:F6
        ws.merge_cells("A6:F6")
        g1 = ws["A6"]
        g1.value = "KHỐI 1: DỮ LIỆU SAO KÊ NGÂN HÀNG (MSB)"
        g1.fill = fill_navy
        g1.font = font_group_header
        g1.alignment = Alignment(horizontal="center", vertical="center")

        # Group 2: G6:L6
        ws.merge_cells("G6:L6")
        g2 = ws["G6"]
        g2.value = "KHỐI 2: CHỨNG TỪ HÓA ĐƠN & FILE PDF BÀN GIAO"
        g2.fill = fill_teal
        g2.font = font_group_header
        g2.alignment = Alignment(horizontal="center", vertical="center")

        # Group 3: M6:P6
        ws.merge_cells("M6:P6")
        g3 = ws["M6"]
        g3.value = "KHỐI 3: KẾT QUẢ ĐỐI ỨNG & GIẢI TRÌNH NGÂN HÀNG"
        g3.fill = fill_slate
        g3.font = font_group_header
        g3.alignment = Alignment(horizontal="center", vertical="center")

        for col_i in range(1, 17):
            ws.cell(row=6, column=col_i).border = cell_border

        # 4. Column Headers (Row 7)
        ws.row_dimensions[7].height = 28
        for col_i, (h_title, _, _, _) in enumerate(headers_def, start=1):
            c = ws.cell(row=7, column=col_i, value=h_title)
            c.border = cell_border
            c.font = font_col_header
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if col_i <= 6:
                c.fill = fill_navy
            elif col_i <= 12:
                c.fill = fill_teal
            else:
                c.fill = fill_slate

        # 5. Render Data (Row 8+)
        start_row = 8
        cur_row = start_row

        for r in data_rows:
            ws.row_dimensions[cur_row].height = 24
            is_even = (cur_row % 2 == 0)
            base_fill = fill_zebra if is_even else fill_white

            # Values mapping
            row_vals = [
                r.get("stt"),
                r.get("ft"),
                r.get("date"),
                r.get("debit"),
                r.get("payee"),
                r.get("desc"),
                r.get("pdf_name"),
                r.get("series"),
                r.get("inv_no"),
                r.get("inv_date"),
                r.get("mst"),
                r.get("inv_total"),
                r.get("manifest_type"),
                r.get("diff"),
                r.get("status"),
                r.get("note"),
            ]

            for col_i, val in enumerate(row_vals, start=1):
                c = ws.cell(row=cur_row, column=col_i)
                c.border = cell_border
                c.fill = base_fill
                _, _, align_h, col_type = headers_def[col_i - 1]

                if col_type == "money":
                    try:
                        num = float(val) if pd.notnull(val) else 0.0
                        c.value = num
                    except (ValueError, TypeError):
                        c.value = val
                    c.number_format = "#,##0"
                    c.font = font_bold if col_i in (4, 12) else font_reg
                    c.alignment = Alignment(horizontal="right", vertical="center")
                elif col_type == "file":
                    fname = str(val or "")
                    c.value = fname
                    c.alignment = Alignment(horizontal="left", vertical="center")
                    if fname.endswith(".pdf"):
                        c.font = font_code
                        # Hyperlink click mở file trực tiếp
                        c.hyperlink = f"output tháng 9/{fname}"
                    else:
                        c.font = font_reg
                elif col_type == "badge":
                    m_type = str(val or "")
                    c.value = m_type
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    if "1 : 1" in m_type:
                        c.fill = fill_badge_11
                        c.font = font_badge_11
                    elif "1 : N" in m_type:
                        c.fill = fill_badge_1n
                        c.font = font_badge_1n
                    elif "N : 1" in m_type:
                        c.fill = fill_badge_n1
                        c.font = font_badge_n1
                    elif "Thiếu" in m_type:
                        c.fill = fill_badge_miss
                        c.font = font_badge_miss
                    elif "Miễn trừ" in m_type:
                        c.fill = fill_badge_exempt
                        c.font = font_badge_exempt
                    else:
                        c.fill = fill_badge_partial
                        c.font = font_badge_partial
                elif col_type == "status":
                    st_str = str(val or "")
                    c.value = st_str
                    c.font = font_bold
                    c.alignment = Alignment(horizontal="center", vertical="center")
                elif col_type == "wrap":
                    c.value = str(val or "")
                    c.font = font_reg
                    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif col_type == "bold":
                    c.value = str(val or "")
                    c.font = font_bold
                    c.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    c.value = str(val or "")
                    c.font = font_reg
                    c.alignment = Alignment(horizontal=align_h, vertical="center")

            cur_row += 1

        # 6. Total Row
        total_row = cur_row
        ws.row_dimensions[total_row].height = 26
        for col_i in range(1, 17):
            c = ws.cell(row=total_row, column=col_i)
            c.fill = fill_total
            c.border = double_bottom_border

        ws.cell(row=total_row, column=2).value = f"TỔNG CỘNG ({len(data_rows)} dòng)"
        ws.cell(row=total_row, column=2).font = font_total
        ws.cell(row=total_row, column=2).alignment = Alignment(horizontal="center", vertical="center")

        # SUM Chi (Col 4 = D)
        c_sum_chi = ws.cell(row=total_row, column=4)
        c_sum_chi.value = f"=SUM(D{start_row}:D{total_row - 1})"
        c_sum_chi.font = font_total
        c_sum_chi.number_format = '#,##0 "VND"'
        c_sum_chi.alignment = Alignment(horizontal="right", vertical="center")

        # SUM HĐ (Col 12 = L)
        c_sum_hd = ws.cell(row=total_row, column=12)
        c_sum_hd.value = f"=SUM(L{start_row}:L{total_row - 1})"
        c_sum_hd.font = font_total
        c_sum_hd.number_format = '#,##0 "VND"'
        c_sum_hd.alignment = Alignment(horizontal="right", vertical="center")

        # Set Column Widths & Freeze Panes
        for col_i, (_, w_val, _, _) in enumerate(headers_def, start=1):
            col_letter = get_column_letter(col_i)
            ws.column_dimensions[col_letter].width = w_val

        ws.freeze_panes = "A8"
        ws.auto_filter.ref = f"A7:P{total_row - 1}"

    # Render Sheet 1: 6 hình thái mẫu
    ws1 = wb.create_sheet("Mau_6_Hinh_Thai_Doi_Ung")
    render_manifest_sheet(ws1, "Mau_6_Hinh_Thai_Doi_Ung", sample_cases)

    # Render Sheet 2: Toàn bộ 317 giao dịch thực tế
    file_path = r"D:\Users\nv404\Downloads\GIAO DỊCH CẦN BỔ SUNG 1.9 - 30.9.xlsx"
    if os.path.exists(file_path):
        rows = ft_invoice_matcher.parse_statement(file_path)
        cfg = odoo_conn.current()
        df_map = ft_invoice_matcher.build_ft_invoice_mapping(rows, cfg)
        out_dir = r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC"
        analysis = ft_invoice_matcher.analyze_transaction_status(rows, df_map, out_dir)

        # Build full rows list for sheet 2
        existing_output_pdfs = set()
        for root, _, files in os.walk(out_dir):
            for f in files:
                if f.lower().endswith(".pdf"):
                    existing_output_pdfs.add(f)

        full_rows_data = []
        for r in rows:
            stt = r["stt"]
            ft = r["ft_code"]
            debit = r["debit"]
            payee = r["payee"]
            desc = r["desc"]
            trans_date = r["date"]

            if r.get("is_internal") or r.get("is_advance"):
                full_rows_data.append({
                    "stt": stt,
                    "ft": ft,
                    "date": trans_date,
                    "debit": debit,
                    "payee": payee,
                    "desc": desc,
                    "pdf_name": "(Miễn trừ HĐ)",
                    "series": "-",
                    "inv_no": "-",
                    "inv_date": "-",
                    "mst": "-",
                    "inv_total": 0.0,
                    "manifest_type": "Miễn trừ HĐ",
                    "diff": debit,
                    "status": "Miễn trừ",
                    "note": "Chuyển khoản nội bộ / Tạm ứng cá nhân (Không có hóa đơn VAT).",
                })
                continue

            sub_df = df_map[df_map["STT"] == stt]
            if sub_df.empty:
                full_rows_data.append({
                    "stt": stt,
                    "ft": ft,
                    "date": trans_date,
                    "debit": debit,
                    "payee": payee,
                    "desc": desc,
                    "pdf_name": f"{ft}.pdf (Chưa có)",
                    "series": "-",
                    "inv_no": "-",
                    "inv_date": "-",
                    "mst": "-",
                    "inv_total": 0.0,
                    "manifest_type": "Thiếu hóa đơn",
                    "diff": debit,
                    "status": "Chưa có file",
                    "note": "Chưa bóc tách được PO hoặc PO chưa nạp lên hệ thống Odoo.",
                })
                continue

            # Nếu có nhiều dòng HĐ trong sub_df (1:N)
            exp_files = [str(x).strip() for x in sub_df["Tên file HĐ chuẩn (Mã FT)"].dropna() if str(x).strip()]
            found_files = [f for f in exp_files if f in existing_output_pdfs]
            tot_inv_money = sum(float(x) for x in sub_df["Tổng tiền HĐ (VND)"].dropna() if str(x).replace(".", "").isdigit())

            inv_nos = ", ".join(str(x) for x in sub_df["Số HĐ"].dropna().unique() if str(x).strip())
            series_str = ", ".join(str(x) for x in sub_df["Ký hiệu HĐ"].dropna().unique() if str(x).strip())
            inv_dates = ", ".join(str(x) for x in sub_df["Ngày HĐ"].dropna().unique() if str(x).strip())
            mst_str = ", ".join(str(x) for x in sub_df["MST NCC"].dropna().unique() if str(x).strip())

            # Xác định manifest type
            if len(exp_files) > 1:
                m_type = "1 : N (Gộp đơn)"
            elif "chi lan_" in desc.lower() or "50%" in desc.lower() or "70%" in desc.lower() or "30%" in desc.lower():
                m_type = "N : 1 (Chia đợt)"
            elif len(found_files) == len(exp_files) and len(found_files) > 0:
                m_type = "1 : 1 (Khớp đủ)"
            else:
                m_type = "Thiếu hóa đơn"

            status_str = "Đã đủ 100% HĐ" if (len(found_files) == len(exp_files) and len(found_files) > 0) else ("Mới có 1 phần" if len(found_files) > 0 else "Chưa có file")
            pdf_disp = ", ".join(found_files) if found_files else (", ".join(exp_files) + " (Chưa có)")

            # Note
            if "Đã đủ" in status_str:
                note_str = f"Khớp đủ {len(found_files)} file PDF hóa đơn theo đúng quy định ngân hàng."
            elif "Mới có" in status_str:
                note_str = f"Đã có {len(found_files)}/{len(exp_files)} file, còn thiếu HĐ đợt tiếp theo."
            else:
                note_str = "Cần bổ sung hóa đơn (PO chưa tạo bill hoặc HĐ xuất tháng khác)."

            full_rows_data.append({
                "stt": stt,
                "ft": ft,
                "date": trans_date,
                "debit": debit,
                "payee": payee,
                "desc": desc,
                "pdf_name": pdf_disp,
                "series": series_str,
                "inv_no": inv_nos,
                "inv_date": inv_dates,
                "mst": mst_str,
                "inv_total": tot_inv_money,
                "manifest_type": m_type,
                "diff": debit - tot_inv_money,
                "status": status_str,
                "note": note_str,
            })

        ws2 = wb.create_sheet("Toan_Bo_317_Giao_Dich")
        render_manifest_sheet(ws2, "Toan_Bo_317_Giao_Dich", full_rows_data)

    # Remove initial default sheet
    wb.remove(default_sheet)

    out_file = r"D:\WEB_PORTAL\BANG_KE_DOI_UNG_HO_SO_MSB_MAU_MANIFEST.xlsx"
    wb.save(out_file)
    print("Saved sample manifest to:", out_file)

    # Copy sang folder Trả hóa đơn MSB-TC
    dest_copy = r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC\BANG_KE_DOI_UNG_HO_SO_MSB_MAU_MANIFEST.xlsx"
    wb.save(dest_copy)
    print("Copied manifest to:", dest_copy)


if __name__ == "__main__":
    build_manifest_workbook()
