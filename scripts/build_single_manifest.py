# -*- coding: utf-8 -*-
"""Script tạo file gộp duy nhất: BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx

Gộp 2 file cũ thành 1 file duy nhất với từ ngữ đơn giản, gần gũi, chuẩn kế toán:
- Sheet 1: Mau_Phan_Loai (Các trường hợp mẫu phân loại đối chiếu)
- Sheet 2: Tong_Hop_317_Giao_Dich (Tổng hợp theo 317 lệnh chi ngân hàng)
- Sheet 3: Chi_Tiet_Tung_Hoa_Don (Chi tiết từng tờ hóa đơn và mã đơn mua hàng)
"""
import os
import sys
import re
import datetime as dt
from pathlib import Path
from typing import List, Dict, Any, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
import pandas as pd

sys.path.insert(0, r"d:\WEB_PORTAL\doichieu_web")
from core import ft_invoice_matcher, odoo_conn, excel_styler


def generate_single_merged_manifest(
    output_dir: str = r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC\output",
    rows: Optional[List[Dict[str, Any]]] = None,
    df_mapping: Optional[pd.DataFrame] = None,
    base_folder: Optional[str] = None,
) -> str:
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    now_str = dt.datetime.now().strftime("%d/%m/%Y %H:%M")

    font_family = "Segoe UI"
    thin_border_side = Side(style="thin", color="CBD5E1")
    cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    double_bottom_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=Side(style="double", color="334155"))

    # Bảng màu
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

    # Badges cho cột Phân loại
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
        # Khối 1: Ngân hàng
        ("STT", 7, "center", "reg"),
        ("Mã giao dịch (Mã FT)", 18, "center", "bold"),
        ("Ngày chuyển tiền", 14, "center", "reg"),
        ("Số tiền chi (VND)", 18, "right", "money"),
        ("Người nhận tiền", 30, "left", "reg"),
        ("Nội dung chuyển khoản", 38, "left", "reg"),
        # Khối 2: Hóa đơn
        ("Tên file PDF hóa đơn", 26, "left", "file"),
        ("Ký hiệu HĐ", 12, "center", "reg"),
        ("Số HĐ", 12, "center", "bold"),
        ("Ngày HĐ", 13, "center", "reg"),
        ("MST người bán", 15, "center", "reg"),
        ("Tiền hóa đơn (VND)", 18, "right", "money"),
        # Khối 3: Đối chiếu
        ("Phân loại", 12, "center", "badge"),
        ("Chênh lệch tiền (Chi - HĐ)", 18, "right", "money"),
        ("Tình trạng", 18, "center", "status"),
        ("Ghi chú / Giải thích", 46, "left", "wrap"),
    ]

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
            "manifest_type": "1:1",
            "diff": 0.0,
            "status": "Đã đủ hóa đơn",
            "note": "Khớp đủ 100%: 1 lần chuyển tiền trả trọn gói cho 1 hóa đơn, số tiền khớp từng đồng.",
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
            "manifest_type": "1:1",
            "diff": 0.0,
            "status": "Đã đủ hóa đơn",
            "note": "Khớp đủ 100%: Đơn mua hàng PO101354 thanh toán hết, đã có đủ file PDF hóa đơn.",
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
            "manifest_type": "1:N",
            "diff": -44127317.0,
            "status": "Đã đủ 8/8 hóa đơn",
            "note": "1 lần chuyển tiền trả cho 6 đơn hàng theo UNC. Nhà cung cấp Sơn Lê xuất 8 hóa đơn gộp nhiều đợt (tổng 117.2 triệu). Đính kèm đủ trọn bộ 8 file PDF.",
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
            "manifest_type": "N:1",
            "diff": -48676881.0,
            "status": "Đã đủ HĐ đợt 1",
            "note": "Chi đợt 1 đúng 50% giá trị hợp đồng (48.67M / 97.35M). Kẹp file hóa đơn tổng 1990 để ngân hàng giải ngân đợt 1.",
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
            "manifest_type": "N:1",
            "diff": -258045000.0,
            "status": "Đã đủ HĐ đợt 2",
            "note": "Chi lần 2 (70%) cho đơn hàng PO96858 tổng 860.1M. Đã đính kèm đủ 2 file PDF hóa đơn của Sanboo.",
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
            "manifest_type": "1:N",
            "diff": 12500000.0,
            "status": "Mới có 1/2 HĐ",
            "note": "Đơn hàng giao 2 đợt: Đã có HĐ đợt 1 tháng 9 (12.5M). Còn thiếu HĐ đợt 2 (12.5M) xuất tháng 10.",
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
            "manifest_type": "Chưa có",
            "diff": 15400000.0,
            "status": "Chờ tạo bill trên Odoo",
            "note": "Đã có đơn mua hàng trên Odoo nhưng kế toán chưa tạo Bill -> Cần kế toán tạo Bill để tool lấy hóa đơn.",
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
            "manifest_type": "Chưa có",
            "diff": -32000000.0,
            "status": "HĐ xuất tháng 10",
            "note": "Tạm ứng tiền cọc hàng giao tháng 10. Hóa đơn xuất ngày 05/10/2026 -> Đưa vào danh sách cam kết bổ sung sau.",
        },
        {
            "stt": 12,
            "ft": "FT2625188888",
            "date": "2026-09-08",
            "debit": 500000000.0,
            "payee": "80003385052 / CTY TNHH TM DV BACH LIEN",
            "desc": "Chuyen tien noi bo tu MSB sang VCB",
            "pdf_name": "(Không cần HĐ)",
            "series": "-",
            "inv_no": "-",
            "inv_date": "-",
            "mst": "-",
            "inv_total": 0.0,
            "manifest_type": "Nội bộ",
            "diff": 500000000.0,
            "status": "Miễn trừ",
            "note": "Chuyển tiền nội bộ giữa các tài khoản của công ty Bách Liên. Không phát sinh hóa đơn mua hàng.",
        },
    ]

    def render_manifest_sheet(ws, sheet_title, data_rows, period_text="Tháng 09/2026", summary_text=None, ft_to_sheet3_start=None):
        ws.title = sheet_title
        ws.views.sheetView[0].showGridLines = True

        # 1. Header Banner
        ws["A1"] = "CÔNG TY TNHH THƯƠNG MẠI VÀ DỊCH VỤ BÁCH LIÊN"
        ws["A1"].font = Font(name=font_family, size=9.5, bold=True, color="64748B")

        ws["A2"] = "BẢNG KÊ ĐỐI CHIẾU HÓA ĐƠN VÀ SỔ PHỤ NGÂN HÀNG MSB"
        ws["A2"].font = Font(name=font_family, size=15, bold=True, color=c_navy)

        ws["A3"] = f"Kỳ thanh toán: {period_text} (Đối chiếu tự động giữa Sổ phụ MSB - Hệ thống Odoo - Hóa đơn meInvoice)"
        ws["A3"].font = Font(name=font_family, size=10, italic=True, color="475569")

        # 2. Summary Box (Row 5)
        now_str = dt.datetime.now().strftime("%d/%m/%Y %H:%M")
        ws.merge_cells("A5:P5")
        sum_box = ws["A5"]
        if summary_text:
            sum_box.value = summary_text
        else:
            sum_box.value = (
                f"📌 TỔNG QUAN: Tổng {len(data_rows)} dòng đối chiếu  |  "
                f"Thời điểm lập: {now_str}"
            )
        sum_box.font = Font(name=font_family, size=9.5, bold=True, color="1E293B")
        sum_box.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        sum_box.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[5].height = 24

        # 3. Group Headers (Row 6)
        ws.row_dimensions[6].height = 26
        ws.merge_cells("A6:F6")
        g1 = ws["A6"]
        g1.value = "1. GIAO DỊCH NGÂN HÀNG (SỔ PHỤ MSB)"
        g1.fill = fill_navy
        g1.font = font_group_header
        g1.alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells("G6:L6")
        g2 = ws["G6"]
        g2.value = "2. HÓA ĐƠN & FILE PDF KÈM THEO"
        g2.fill = fill_teal
        g2.font = font_group_header
        g2.alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells("M6:P6")
        g3 = ws["M6"]
        g3.value = "3. KẾT QUẢ ĐỐI CHIẾU & GIẢI THÍCH"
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

        # 5. Render Data
        start_row = 8
        cur_row = start_row

        for r in data_rows:
            ws.row_dimensions[cur_row].height = 24
            is_even = (cur_row % 2 == 0)
            base_fill = fill_zebra if is_even else fill_white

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
                    raw_files = [f.strip() for f in fname.split(",") if f.strip()]
                    valid_pdfs = [
                        f for f in raw_files
                        if f.lower().endswith(".pdf")
                        and "(chưa có)" not in f.lower()
                        and "(không cần" not in f.lower()
                    ]
                    sub_m = ft_invoice_matcher.extract_month_subfolder(r.get("date", ""))
                    if not sub_m:
                        sub_m = "Hóa đơn tháng 10" if "2026-10" in str(r.get("date", "")) else "Hóa đơn tháng 9"
                    rel_prefix = "../" if os.path.basename(os.path.normpath(output_dir)).lower() == "output" else ""

                    if len(valid_pdfs) == 1:
                        c.font = font_code
                        c.hyperlink = f"{rel_prefix}{sub_m}/{valid_pdfs[0]}"
                    elif len(valid_pdfs) > 1:
                        s3_row = (
                            ft_to_sheet3_start.get(r.get("stt"))
                            or ft_to_sheet3_start.get(r.get("ft"))
                            if ft_to_sheet3_start
                            else None
                        )
                        if s3_row:
                            c.value = f"🔗 {len(valid_pdfs)} file HĐ (Xem chi tiết Sheet 3)"
                            c.font = Font(name="Consolas", size=9, bold=True, color="2563EB", underline="single")
                            c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'Chi_Tiet_Tung_Hoa_Don'!A{s3_row}")
                        else:
                            c.font = font_code
                            c.hyperlink = f"{rel_prefix}{sub_m}/{valid_pdfs[0]}"
                    else:
                        c.font = font_reg
                elif col_type == "badge":
                    m_type = str(val or "")
                    c.value = m_type
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    if m_type == "1:1" or "1:1" in m_type or "1 Lệnh chi - 1 Hóa đơn" in m_type:
                        c.fill = fill_badge_11
                        c.font = font_badge_11
                    elif m_type == "1:N" or "1:N" in m_type or "Nhiều Hóa đơn" in m_type:
                        c.fill = fill_badge_1n
                        c.font = font_badge_1n
                    elif m_type == "N:1" or "N:1" in m_type or "Nhiều Lệnh chi" in m_type:
                        c.fill = fill_badge_n1
                        c.font = font_badge_n1
                    elif "Chưa có" in m_type:
                        c.fill = fill_badge_miss
                        c.font = font_badge_miss
                    elif "Nội bộ" in m_type or "Không cần" in m_type:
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

        # Total Row
        total_row = cur_row
        ws.row_dimensions[total_row].height = 26
        for col_i in range(1, 17):
            c = ws.cell(row=total_row, column=col_i)
            c.fill = fill_total
            c.border = double_bottom_border

        ws.cell(row=total_row, column=2).value = f"TỔNG CỘNG ({len(data_rows)} dòng)"
        ws.cell(row=total_row, column=2).font = font_total
        ws.cell(row=total_row, column=2).alignment = Alignment(horizontal="center", vertical="center")

        c_sum_chi = ws.cell(row=total_row, column=4)
        c_sum_chi.value = f"=SUM(D{start_row}:D{total_row - 1})"
        c_sum_chi.font = font_total
        c_sum_chi.number_format = '#,##0 "VND"'
        c_sum_chi.alignment = Alignment(horizontal="right", vertical="center")

        c_sum_hd = ws.cell(row=total_row, column=12)
        c_sum_hd.value = f"=SUM(L{start_row}:L{total_row - 1})"
        c_sum_hd.font = font_total
        c_sum_hd.number_format = '#,##0 "VND"'
        c_sum_hd.alignment = Alignment(horizontal="right", vertical="center")

        for col_i, (_, w_val, _, _) in enumerate(headers_def, start=1):
            col_letter = get_column_letter(col_i)
            ws.column_dimensions[col_letter].width = w_val

        ws.freeze_panes = "A8"
        ws.auto_filter.ref = f"A7:P{total_row - 1}"

    # Render Sheet 1: Mẫu phân loại đối chiếu
    ws1 = wb.create_sheet("Mau_Phan_Loai")
    render_manifest_sheet(ws1, "Mau_Phan_Loai", sample_cases, summary_text="📌 MẪU PHÂN LOẠI CÁC TRƯỜNG HỢP ĐỐI CHIẾU HỒ SƠ HÓA ĐƠN VỚI SỔ PHỤ NGÂN HÀNG MSB")

    # Thu thập dữ liệu thực tế: Ưu tiên dữ liệu truyền từ Web Portal, nếu không có mới đọc file mẫu
    actual_rows = rows
    df_map = df_mapping
    out_dir = base_folder or os.path.dirname(output_dir) or r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC"

    if actual_rows is None or df_map is None:
        file_path = r"D:\Users\nv404\Downloads\GIAO DỊCH CẦN BỔ SUNG 1.9 - 30.9.xlsx"
        if os.path.exists(file_path):
            actual_rows = ft_invoice_matcher.parse_statement(file_path)
            cfg = odoo_conn.current()
            df_map = ft_invoice_matcher.build_ft_invoice_mapping(actual_rows, cfg)

    if actual_rows and df_map is not None:
        p_code, m_folder, m_int, y_int = ft_invoice_matcher.detect_period_code(actual_rows)
        period_text = f"Tháng {m_int:02d}/{y_int}"

        existing_output_pdfs = ft_invoice_matcher.get_existing_output_pdfs(out_dir)
        analysis = ft_invoice_matcher.analyze_transaction_status(actual_rows, df_map, out_dir)
        summary = analysis["summary"]

        summary_text = (
            f"📌 TỔNG QUAN: Tổng {summary['total_tx']} lệnh chi trên sổ phụ  |  "
            f"Cần hóa đơn: {summary['required_tx']} lệnh chi  |  "
            f"ĐÃ ĐỦ 100% HÓA ĐƠN: {summary['completed_tx']} lệnh chi ({summary['completed_files']} file PDF)  |  "
            f"Chờ bổ sung: {summary['need_attention_tx']} lệnh chi  |  "
            f"Miễn trừ (Nội bộ / Lãi vay): {summary['internal_tx']} lệnh chi  |  Thời điểm lập: {now_str}"
        )

        # Render Sheet 2: Tổng hợp theo từng lệnh chi ngân hàng
        full_rows_data = []
        for r in actual_rows:
            stt = r["stt"]
            ft = r["ft_code"]
            debit = r["debit"]
            payee = r["payee"]
            desc = r["desc"]
            trans_date = r["date"]

            if r.get("is_internal") or r.get("is_advance") or r.get("is_interest"):
                note_str = "Chuyển tiền nội bộ giữa các tài khoản Bách Liên (Không cần hóa đơn VAT)." if r.get("is_internal") else (
                    "Thu nợ lãi vay / Phí ngân hàng (Miễn trừ hóa đơn VAT mua hàng)." if r.get("is_interest") else
                    "Tạm ứng nội bộ / Chi khác (Không có hóa đơn VAT)."
                )
                full_rows_data.append({
                    "stt": stt,
                    "ft": ft,
                    "date": trans_date,
                    "debit": debit,
                    "payee": payee,
                    "desc": desc,
                    "pdf_name": "(Không cần HĐ)",
                    "series": "-",
                    "inv_no": "-",
                    "inv_date": "-",
                    "mst": "-",
                    "inv_total": 0.0,
                    "manifest_type": "Nội bộ",
                    "diff": debit,
                    "status": "Miễn trừ",
                    "note": note_str,
                })
                continue

            sub_df = df_map[df_map["STT"] == stt]
            actual_ft_pdfs = ft_invoice_matcher.find_ft_pdfs_on_disk(ft, existing_output_pdfs)
            sub_m_row = ft_invoice_matcher.extract_month_subfolder(trans_date) or m_folder
            month_pdf_dir_row = os.path.join(out_dir, sub_m_row)

            def _extract_meta_from_disk(pdf_names):
                s_l, n_l, d_l, m_l = [], [], [], []
                tot = 0.0
                for pf in pdf_names:
                    meta = ft_invoice_matcher.extract_pdf_invoice_meta(os.path.join(month_pdf_dir_row, pf))
                    if meta.get("series"):
                        s_l.append(meta["series"])
                    if meta.get("inv_no"):
                        n_l.append(meta["inv_no"])
                    if meta.get("inv_date"):
                        d_l.append(meta["inv_date"])
                    if meta.get("mst"):
                        m_l.append(meta["mst"])
                    tot += float(meta.get("inv_total") or 0.0)
                return (
                    ", ".join(dict.fromkeys(s_l)) or "-",
                    ", ".join(dict.fromkeys(n_l)) or "-",
                    ", ".join(dict.fromkeys(d_l)) or "-",
                    ", ".join(dict.fromkeys(m_l)) or "-",
                    tot,
                )

            if sub_df.empty:
                if actual_ft_pdfs:
                    s_pdf, n_pdf, d_pdf, m_pdf, tot_pdf = _extract_meta_from_disk(actual_ft_pdfs)
                    full_rows_data.append({
                        "stt": stt,
                        "ft": ft,
                        "date": trans_date,
                        "debit": debit,
                        "payee": payee,
                        "desc": desc,
                        "pdf_name": ", ".join(actual_ft_pdfs),
                        "series": s_pdf,
                        "inv_no": n_pdf,
                        "inv_date": d_pdf,
                        "mst": m_pdf,
                        "inv_total": tot_pdf,
                        "manifest_type": "1:1" if len(actual_ft_pdfs) == 1 else "1:N",
                        "diff": debit - tot_pdf if tot_pdf > 0 else 0.0,
                        "status": "Đã đủ PDF (Thủ công)",
                        "note": f"Đã tự bổ sung file PDF thủ công ({', '.join(actual_ft_pdfs)}). Chưa tìm thấy PO tương ứng trên Odoo.",
                    })
                else:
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
                        "manifest_type": "Chưa có",
                        "diff": debit,
                        "status": "Chưa có file",
                        "note": "Chưa bóc tách được đơn mua hàng hoặc đơn hàng chưa nạp lên hệ thống Odoo.",
                    })
                continue

            exp_files = [str(x).strip() for x in sub_df["Tên file HĐ chuẩn (Mã FT)"].dropna() if str(x).strip()]
            found_files = [f for f in exp_files if f in existing_output_pdfs]
            tot_inv_money = 0.0
            for x in sub_df["Tổng tiền HĐ (VND)"].dropna():
                try:
                    tot_inv_money += float(x)
                except (ValueError, TypeError):
                    pass

            inv_nos = ", ".join(str(x) for x in sub_df["Số HĐ"].dropna().unique() if str(x).strip())
            series_str = ", ".join(str(x) for x in sub_df["Ký hiệu HĐ"].dropna().unique() if str(x).strip())
            inv_dates = ", ".join(str(x) for x in sub_df["Ngày HĐ"].dropna().unique() if str(x).strip())
            mst_str = ", ".join(str(x) for x in sub_df["MST NCC"].dropna().unique() if str(x).strip())

            has_no_bill = any("chưa tạo hóa đơn" in str(s).lower() for s in sub_df["Trạng thái đối chiếu"])

            if has_no_bill:
                if actual_ft_pdfs:
                    s_pdf, n_pdf, d_pdf, m_pdf, tot_pdf = _extract_meta_from_disk(actual_ft_pdfs)
                    series_str = s_pdf
                    inv_nos = n_pdf
                    inv_dates = d_pdf
                    mst_str = m_pdf
                    tot_inv_money = tot_pdf
                    m_type = "1:1" if len(actual_ft_pdfs) == 1 else "1:N"
                    status_str = "Đã đủ PDF (Thủ công)"
                    note_str = f"Đã tự bổ sung file PDF thủ công ({', '.join(actual_ft_pdfs)}). Lưu ý tạo thêm Vendor Bill trên Odoo để đồng bộ kế toán."
                    pdf_disp = ", ".join(actual_ft_pdfs)
                else:
                    m_type = "Chưa có"
                    status_str = "Chưa có Bill Odoo"
                    note_str = "Đã có PO trên Odoo nhưng chưa tạo Hóa đơn mua hàng (Vendor Bill). Cần tạo Bill để lấy số HĐ."
                    pdf_disp = ", ".join(exp_files) + " (Chưa có)"
            elif len(exp_files) > 1:
                # Trích xuất chi tiết từng hóa đơn/DMH thành phần còn thiếu
                missing_sub = []
                for _, r_sub in sub_df.iterrows():
                    f_sub = str(r_sub.get("Tên file HĐ chuẩn (Mã FT)") or "").strip()
                    if f_sub not in existing_output_pdfs:
                        d_sub = str(r_sub.get("Mã DMH") or "").strip()
                        ser_sub = str(r_sub.get("Ký hiệu HĐ") or "").strip()
                        no_sub = str(r_sub.get("Số HĐ") or "").strip()
                        ncc_sub = str(r_sub.get("Tên nhà cung cấp") or "").strip()
                        amt_sub = r_sub.get("Tổng tiền HĐ (VND)")
                        try:
                            amt_s = float(amt_sub) if pd.notnull(amt_sub) else 0.0
                        except (ValueError, TypeError):
                            amt_s = 0.0
                        clean_ncc = re.sub(r"^\[NCC\d+\]\s*", "", ncc_sub).strip()[:24]
                        inv_label = f"HĐ {ser_sub}-{no_sub}" if (ser_sub and no_sub) else (ser_sub or no_sub or "HĐ")
                        item_parts = [p for p in [d_sub, inv_label, clean_ncc] if p]
                        if amt_s > 0:
                            item_parts.append(f"{amt_s:,.0f} đ")
                        item_text = " - ".join(item_parts)
                        if f_sub:
                            item_text += f" [{f_sub}]"
                        missing_sub.append(item_text)

                missing_details_note = " | ".join(missing_sub) if missing_sub else "còn thiếu hóa đơn thành phần còn lại"

                if len(found_files) == len(exp_files) and len(found_files) > 0:
                    m_type = "1:N"
                    status_str = f"Đã đủ {len(found_files)}/{len(exp_files)} HĐ"
                    note_str = f"Lệnh chi gộp {len(found_files)} HĐ. Đã đủ trọn bộ {len(found_files)} file PDF (Click ô 'Tên file' để chuyển sang Sheet 3 xem & mở riêng từng file)."
                    pdf_disp = ", ".join(found_files)
                elif len(found_files) > 0:
                    m_type = "Thiếu 1 phần"
                    status_str = f"Mới có {len(found_files)}/{len(exp_files)} HĐ"
                    note_str = f"Đã có {len(found_files)}/{len(exp_files)} file PDF. CÒN THIẾU: {missing_details_note}. (Click ô 'Tên file' để chuyển sang Sheet 3 xem chi tiết)."
                    pdf_disp = ", ".join(found_files)
                elif f"{ft}.pdf" in existing_output_pdfs:
                    m_type = "1:N"
                    status_str = "Đã đủ PDF (Thủ công)"
                    note_str = f"Đã tự bổ sung file PDF gộp ({ft}.pdf)."
                    pdf_disp = f"{ft}.pdf"
                else:
                    m_type = "Chưa có"
                    status_str = "Chưa có file"
                    note_str = f"Lệnh chi gộp {len(exp_files)} HĐ chưa có file nào. Chi tiết: {missing_details_note}. (Click ô 'Tên file' để xem chi tiết Sheet 3)."
                    pdf_disp = ", ".join(exp_files) + " (Chưa có)"
            elif "chi lan_" in desc.lower() or "50%" in desc.lower() or "70%" in desc.lower() or "30%" in desc.lower():
                if len(found_files) == len(exp_files) and len(found_files) > 0:
                    m_type = "N:1"
                    status_str = "Đã đủ hóa đơn"
                    note_str = "Thanh toán theo đợt hợp đồng (N:1). Đã kẹp hóa đơn tổng theo đợt thanh toán."
                    pdf_disp = ", ".join(found_files)
                elif actual_ft_pdfs:
                    m_type = "N:1"
                    status_str = "Đã đủ PDF (Thủ công)"
                    note_str = f"Thanh toán theo đợt (N:1). Đã tự bổ sung file PDF thủ công ({', '.join(actual_ft_pdfs)})."
                    pdf_disp = ", ".join(actual_ft_pdfs)
                else:
                    m_type = "Chưa có"
                    status_str = "Chưa có file"
                    note_str = "Thanh toán theo đợt hợp đồng (N:1) nhưng chưa có file PDF hóa đơn."
                    pdf_disp = ", ".join(exp_files) + " (Chưa có)"
            elif len(found_files) == len(exp_files) and len(found_files) > 0:
                m_type = "1:1"
                status_str = "Đã đủ hóa đơn"
                note_str = f"Khớp đủ 100%: 1 lần chuyển tiền trả cho 1 hóa đơn ({inv_nos}), số tiền khớp đúng."
                pdf_disp = ", ".join(found_files)
            elif actual_ft_pdfs:
                if not inv_nos:
                    s_pdf, n_pdf, d_pdf, m_pdf, tot_pdf = _extract_meta_from_disk(actual_ft_pdfs)
                    series_str, inv_nos, inv_dates, mst_str = s_pdf, n_pdf, d_pdf, m_pdf
                    if tot_pdf > 0:
                        tot_inv_money = tot_pdf
                m_type = "1:1" if len(actual_ft_pdfs) == 1 else "1:N"
                status_str = "Đã đủ PDF (Thủ công)"
                note_str = f"Đã tự bổ sung file PDF thủ công ({', '.join(actual_ft_pdfs)})."
                pdf_disp = ", ".join(actual_ft_pdfs)
            else:
                m_type = "Chưa có"
                status_str = "Chưa có file"
                note_str = "Cần bổ sung hóa đơn (PO chưa tạo bill trên Odoo hoặc hóa đơn xuất tháng khác)."
                pdf_disp = ", ".join(exp_files) + " (Chưa có)"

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

        # Xây dựng bảng tra cứu ánh xạ STT / Mã FT sang dòng đầu tiên trong Sheet 3
        # Dòng dữ liệu Sheet 3 bắt đầu từ dòng 8 (dòng 7 là header)
        ft_to_sheet3_start = {}
        for i_df, (_, row_item) in enumerate(df_map.iterrows()):
            s_val = row_item.get("STT")
            f_val = str(row_item.get("Mã FT") or "").strip()
            r3_num = 8 + i_df
            if s_val not in ft_to_sheet3_start:
                ft_to_sheet3_start[s_val] = r3_num
            if f_val and f_val not in ft_to_sheet3_start:
                ft_to_sheet3_start[f_val] = r3_num

        # Xây dựng bảng tra cứu ánh xạ STT sang dòng trong Sheet 2 (bắt đầu từ dòng 8)
        stt_to_sheet2_row = {
            r["stt"]: 8 + i_r for i_r, r in enumerate(full_rows_data)
        }

        sheet2_name = f"Tong_Hop_{len(actual_rows)}_Giao_Dich"
        ws2 = wb.create_sheet(sheet2_name)
        render_manifest_sheet(
            ws2,
            sheet2_name,
            full_rows_data,
            period_text=period_text,
            summary_text=summary_text,
            ft_to_sheet3_start=ft_to_sheet3_start,
        )

        # Render Sheet 3: Chi tiết từng hóa đơn & đơn mua hàng Odoo (File Master cũ)
        ws3 = wb.create_sheet("Chi_Tiet_Tung_Hoa_Don")
        ws3.views.sheetView[0].showGridLines = True

        ws3["A1"] = "CÔNG TY TNHH THƯƠNG MẠI VÀ DỊCH VỤ BÁCH LIÊN"
        ws3["A1"].font = Font(name=font_family, size=9.5, bold=True, color="64748B")

        ws3["A2"] = "CHI TIẾT TỪNG HÓA ĐƠN & ĐƠN MUA HÀNG THEO MÃ FT"
        ws3["A2"].font = Font(name=font_family, size=15, bold=True, color=c_teal)

        ws3["A3"] = f"Bảng kê chi tiết phân rã từng tờ hóa đơn, ký hiệu, ngày tháng và mã đơn hàng (PO/DMH) trên Odoo - Kỳ {period_text}"
        ws3["A3"].font = Font(name=font_family, size=10, italic=True, color="475569")

        ws3.merge_cells("A5:O5")
        sum_box3 = ws3["A5"]
        sum_box3.value = f"📋 TỔNG SỐ BẢN GHI CHI TIẾT: {len(df_map):,} dòng hóa đơn / đơn mua hàng  |  Thời điểm lập: {now_str}"
        sum_box3.font = Font(name=font_family, size=9.5, bold=True, color="1E293B")
        sum_box3.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        sum_box3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws3.row_dimensions[5].height = 24

        master_cols = [
            ("STT", 7, "center"),
            ("Mã giao dịch (Mã FT)", 18, "center"),
            ("Ngày chuyển tiền", 14, "center"),
            ("Số tiền chi (VND)", 18, "right"),
            ("Người nhận tiền", 32, "left"),
            ("Phân loại", 16, "center"),
            ("Mã đơn hàng (DMH)", 16, "center"),
            ("Nhà cung cấp (Odoo)", 30, "left"),
            ("MST", 14, "center"),
            ("Ký hiệu HĐ", 12, "center"),
            ("Số HĐ", 12, "center"),
            ("Ngày HĐ", 13, "center"),
            ("Tiền hóa đơn (VND)", 18, "right"),
            ("Trạng thái đối chiếu", 30, "left"),
            ("Tên file PDF hóa đơn", 26, "left"),
        ]

        ws3.row_dimensions[7].height = 28
        header_fill_teal = PatternFill(start_color=c_teal, end_color=c_teal, fill_type="solid")
        for c_idx, (col_name, _, align_h) in enumerate(master_cols, start=1):
            cell = ws3.cell(row=7, column=c_idx, value=col_name)
            cell.fill = header_fill_teal
            cell.font = font_col_header
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = cell_border

        cur_r3 = 8
        for _, row in df_map.iterrows():
            ws3.row_dimensions[cur_r3].height = 22
            is_even = (cur_r3 % 2 == 0)
            r_fill = fill_zebra if is_even else fill_white

            vals3 = [
                row.get("STT"),
                row.get("Mã FT"),
                row.get("Ngày GD"),
                row.get("Số tiền chi (VND)"),
                row.get("Người hưởng"),
                row.get("Loại giao dịch"),
                row.get("Mã DMH"),
                row.get("Tên nhà cung cấp"),
                row.get("MST NCC"),
                row.get("Ký hiệu HĐ"),
                row.get("Số HĐ"),
                row.get("Ngày HĐ"),
                row.get("Tổng tiền HĐ (VND)"),
                row.get("Trạng thái đối chiếu"),
                row.get("Tên file HĐ chuẩn (Mã FT)"),
            ]

            target_fname = str(row.get("Tên file HĐ chuẩn (Mã FT)") or "").strip()
            is_file_on_disk = bool(target_fname and target_fname in existing_output_pdfs)
            orig_status = str(row.get("Trạng thái đối chiếu") or "")

            for c_idx, v in enumerate(vals3, start=1):
                c = ws3.cell(row=cur_r3, column=c_idx)
                c.fill = r_fill
                c.border = cell_border
                _, _, a_h = master_cols[c_idx - 1]

                if c_idx in (4, 13): # Tiền
                    try:
                        num = float(v) if pd.notnull(v) else 0.0
                        c.value = num
                    except (ValueError, TypeError):
                        c.value = v
                    c.number_format = "#,##0"
                    c.font = font_bold
                    c.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 1: # STT -> Hyperlink quay lại Sheet 2
                    s_val = int(v) if pd.notnull(v) and str(v).isdigit() else v
                    c.value = s_val
                    c.alignment = Alignment(horizontal="center", vertical="center")
                    if s_val in stt_to_sheet2_row:
                        s2_r = stt_to_sheet2_row[s_val]
                        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{sheet2_name}'!A{s2_r}")
                        c.font = Font(name=font_family, size=9.5, bold=True, color="2563EB", underline="single")
                    else:
                        c.font = font_reg
                elif c_idx == 14: # Trạng thái đối chiếu
                    if is_file_on_disk:
                        c.value = f"{orig_status} (Đã có PDF)" if "Đã có PDF" not in orig_status else orig_status
                        c.font = font_reg
                    else:
                        c.value = f"{orig_status} (⚠️ Thiếu file PDF)"
                        c.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
                        c.font = Font(name=font_family, size=9.5, bold=True, color="991B1B")
                    c.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx == 15: # File PDF
                    if is_file_on_disk:
                        c.value = target_fname
                        c.font = font_code
                        sub_m = ft_invoice_matcher.extract_month_subfolder(row.get("Ngày GD", ""))
                        if not sub_m:
                            sub_m = m_folder
                        rel_prefix = "../" if os.path.basename(os.path.normpath(output_dir)).lower() == "output" else ""
                        c.hyperlink = f"{rel_prefix}{sub_m}/{target_fname}"
                    else:
                        c.value = f"{target_fname} (Chưa có file)" if target_fname else "(Chưa có file)"
                        c.font = Font(name="Consolas", size=9, bold=True, color="DC2626")
                    c.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx in (2, 7, 11):
                    c.value = str(v or "")
                    c.font = font_bold
                    c.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    c.value = str(v or "")
                    c.font = font_reg
                    c.alignment = Alignment(horizontal=a_h, vertical="center")

            cur_r3 += 1

        # Total Row Sheet 3
        tot_r3 = cur_r3
        ws3.row_dimensions[tot_r3].height = 26
        for c_idx in range(1, len(master_cols) + 1):
            c = ws3.cell(row=tot_r3, column=c_idx)
            c.fill = fill_total
            c.border = double_bottom_border

        ws3.cell(row=tot_r3, column=2).value = f"TỔNG CỘNG ({len(df_map)} dòng)"
        ws3.cell(row=tot_r3, column=2).font = font_total
        ws3.cell(row=tot_r3, column=2).alignment = Alignment(horizontal="center", vertical="center")

        sum_c4 = ws3.cell(row=tot_r3, column=4)
        sum_c4.value = f"=SUM(D8:D{tot_r3 - 1})"
        sum_c4.font = font_total
        sum_c4.number_format = '#,##0 "VND"'
        sum_c4.alignment = Alignment(horizontal="right", vertical="center")

        sum_c13 = ws3.cell(row=tot_r3, column=13)
        sum_c13.value = f"=SUM(M8:M{tot_r3 - 1})"
        sum_c13.font = font_total
        sum_c13.number_format = '#,##0 "VND"'
        sum_c13.alignment = Alignment(horizontal="right", vertical="center")

        for c_idx, (_, w_v, _) in enumerate(master_cols, start=1):
            col_letter = get_column_letter(c_idx)
            ws3.column_dimensions[col_letter].width = w_v

        ws3.freeze_panes = "A8"
        ws3.auto_filter.ref = f"A7:O{tot_r3 - 1}"

    # Xóa default sheet
    wb.remove(default_sheet)

    # Lưu duy nhất vào thư mục output chuyên dụng (tự lưu file dự phòng nếu file gốc đang mở trên Excel)
    os.makedirs(output_dir, exist_ok=True)
    out_pkg_path = os.path.join(output_dir, "BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx")
    actual_saved_path = excel_styler.safe_save_workbook(wb, out_pkg_path)
    print(f"Successfully saved merged manifest to output: {actual_saved_path}")

    return actual_saved_path


if __name__ == "__main__":
    generate_single_merged_manifest()
