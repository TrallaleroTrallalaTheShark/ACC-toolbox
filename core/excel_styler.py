# -*- coding: utf-8 -*-
"""Module định dạng và xuất file Excel chuyên nghiệp với openpyxl."""
import datetime as dt
import os
from io import BytesIO
from typing import Any, Dict, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

def safe_save_workbook(wb, output_path: str) -> str:
    """Lưu Workbook an toàn, tự động chuyển sang file dự phòng có timestamp nếu file gốc đang bị khóa (PermissionError)."""
    import datetime as dt
    import os

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    try:
        wb.save(output_path)
        return output_path
    except PermissionError:
        stem, ext = os.path.splitext(output_path)
        ts = dt.datetime.now().strftime("%H%M%S")
        fallback_path = f"{stem}_capnhat_{ts}{ext}"
        wb.save(fallback_path)
        return fallback_path


def export_msb_bank_statement_excel(
    rows: List[Dict[str, Any]],
    df_mapping: pd.DataFrame,
    existing_pdfs: Optional[set] = None,
    output_path: Optional[str] = None,
    only_with_pdfs: bool = True,
    month_pdf_dir: Optional[str] = None,
    return_meta: bool = False,
):
    """Xuất file Excel 'Bảng kê hóa đơn TMM.YY - MSB.xlsx' theo đúng chuẩn template ngân hàng MSB.
    
    Cấu trúc template:
    - Sheet name: 'Đã có HĐ'
    - Dòng 1-7: Để trống theo mẫu
    - Dòng 8 (Header):
        A8: 'MST'
        B8: 'Số HĐ' (Font bold, nền vàng #FFFF00, viền ô)
        C8: 'Ngày HĐ' (Font bold, nền vàng #FFFF00, viền ô)
        D8: 'Số Tiền hóa đơn' (Font bold, nền vàng #FFFF00, viền ô)
        E8: 'Ngày Thanh toán' (Font bold, nền vàng #FFFF00, viền ô)
        F8: 'Số tiền Thanh toán' (Font bold, nền vàng #FFFF00, viền ô)
        G8: None
        H8: 'x' (Công thức chênh lệch =D{r}-F{r})
        I8: 'Số FT' (Mã FT hoặc số giao dịch)
    - Dòng 9 trở đi: Dữ liệu gom theo từng lệnh chi ngân hàng có hóa đơn tương ứng.
    """
    import os
    import re
    import datetime as dt

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Đã có HĐ"
    ws.views.sheetView[0].showGridLines = True

    font_tnr = "Times New Roman"
    font_header_bold = Font(name=font_tnr, size=11, bold=True, color="000000")
    font_header_reg = Font(name=font_tnr, size=11, bold=False, color="000000")
    font_data = Font(name=font_tnr, size=11, bold=False, color="000000")
    font_data_bold = Font(name=font_tnr, size=11, bold=True, color="000000")
    fill_yellow = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
    
    border_thin = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000"),
    )
    border_total = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="double", color="000000"),
    )

    # 1. Độ rộng cột chuẩn theo mẫu template MSB
    col_widths = {
        "A": 18,
        "B": 26,
        "C": 22,
        "D": 18,
        "E": 17,
        "F": 19,
        "G": 6,
        "H": 14,
        "I": 26,
    }
    for col_l, w in col_widths.items():
        ws.column_dimensions[col_l].width = w

    # 2. Header Row 8
    ws.row_dimensions[8].height = 24
    c_a8 = ws.cell(row=8, column=1, value="MST")
    c_a8.font = font_header_reg
    c_a8.alignment = Alignment(horizontal="center", vertical="center")

    headers_yellow = [
        (2, "Số HĐ"),
        (3, "Ngày HĐ"),
        (4, "Số Tiền hóa đơn"),
        (5, "Ngày Thanh toán"),
        (6, "Số tiền Thanh toán"),
    ]
    for c_idx, h_text in headers_yellow:
        cell = ws.cell(row=8, column=c_idx, value=h_text)
        cell.font = font_header_bold
        cell.fill = fill_yellow
        cell.border = border_thin
        cell.alignment = Alignment(horizontal="center", vertical="center")

    c_h8 = ws.cell(row=8, column=8, value="x")
    c_h8.font = font_header_reg
    c_h8.alignment = Alignment(horizontal="center", vertical="center")
    
    c_i8 = ws.cell(row=8, column=9, value="Số FT")
    c_i8.font = font_header_reg
    c_i8.alignment = Alignment(horizontal="center", vertical="center")

    # 3. Điền dữ liệu từ dòng 9
    start_row = 9
    cur_row = start_row

    for r in rows:
        if r.get("is_internal") or r.get("is_advance") or r.get("is_interest"):
            continue
        ft = str(r.get("ft_code") or "").strip()
        if not ft:
            continue

        # Tìm danh sách PDF thực tế theo mã FT (nếu có)
        ft_pdfs = []
        if existing_pdfs is not None:
            ft_pdfs = sorted([f for f in existing_pdfs if f == f"{ft}.pdf" or f.startswith(f"{ft}_")])

        # Tìm các dòng HĐ trong df_mapping
        sub = df_mapping[df_mapping["Mã FT"] == ft] if "Mã FT" in df_mapping.columns else df_mapping[df_mapping["Mã giao dịch (Mã FT)"] == ft]

        # Lọc các dòng có thông tin HĐ hợp lệ từ Odoo
        inv_col = "Số HĐ"
        sub_inv = sub[sub[inv_col].notna() & (sub[inv_col].astype(str).str.strip() != "") & (sub[inv_col].astype(str).str.strip() != "-")] if not sub.empty else sub

        # Nếu chỉ lấy đơn đã có file PDF sẵn sàng
        if only_with_pdfs and existing_pdfs is not None and not ft_pdfs:
            continue

        if sub_inv.empty:
            # Nếu chưa có Bill trên Odoo nhưng người dùng đã bổ sung file PDF thủ công -> bóc tách từ PDF
            if not ft_pdfs:
                continue
            from core import ft_invoice_matcher
            msts_l, inv_items, date_items = [], [], []
            tot_inv_amt = 0.0
            for pf in ft_pdfs:
                if month_pdf_dir:
                    meta = ft_invoice_matcher.extract_pdf_invoice_meta(os.path.join(month_pdf_dir, pf))
                    if meta.get("mst"):
                        msts_l.append(meta["mst"])
                    s_str = meta.get("series", "")
                    n_str = meta.get("inv_no", "")
                    if s_str and n_str:
                        inv_items.append(f"{s_str}-{n_str}")
                    elif s_str or n_str:
                        inv_items.append(s_str or n_str)
                    if meta.get("inv_date"):
                        date_items.append(meta["inv_date"])
                    tot_inv_amt += float(meta.get("inv_total") or 0.0)
            msts = ", ".join(dict.fromkeys(msts_l))
            inv_display = ", ".join(dict.fromkeys(inv_items))
            date_display = ", ".join(dict.fromkeys(date_items))
            if tot_inv_amt == 0.0:
                tot_inv_amt = float(r.get("debit") or 0.0)
        else:
            # Bóc tách thông tin HĐ từ Odoo
            mst_col = "MST NCC" if "MST NCC" in sub_inv.columns else "MST"
            msts = ", ".join(dict.fromkeys(str(x).strip() for x in sub_inv[mst_col].dropna() if str(x).strip()))

            ser_col = "Ký hiệu HĐ"
            inv_items = []
            date_items = []
            tot_inv_amt = 0.0

            for _, r_inv in sub_inv.iterrows():
                ser = str(r_inv.get(ser_col) or "").strip()
                # Bổ sung tiền tố 1C nếu series dạng C26...
                if ser.startswith("C") and len(ser) == 6:
                    ser = f"1{ser}"
                no = str(r_inv.get(inv_col) or "").strip().lstrip("0")
                inv_str = f"{ser}-{no}" if (ser and no) else (ser or no)
                if inv_str:
                    inv_items.append(inv_str)

                d_val = r_inv.get("Ngày HĐ")
                if pd.notna(d_val):
                    if isinstance(d_val, (dt.date, dt.datetime)):
                        date_items.append(d_val.strftime("%d/%m/%Y"))
                    else:
                        d_s = str(d_val).split(" ")[0]
                        if len(d_s) == 10 and d_s[4] == "-" and d_s[7] == "-":
                            parts = d_s.split("-")
                            date_items.append(f"{parts[2]}/{parts[1]}/{parts[0]}")
                        else:
                            date_items.append(d_s)

                amt_col = "Tổng tiền HĐ (VND)" if "Tổng tiền HĐ (VND)" in r_inv else "Tiền hóa đơn (VND)"
                try:
                    amt = float(r_inv.get(amt_col) or 0)
                    tot_inv_amt += amt
                except (ValueError, TypeError):
                    pass

            inv_display = ", ".join(dict.fromkeys(inv_items))
            date_display = ", ".join(dict.fromkeys(date_items))

        # Ngày thanh toán và số tiền thanh toán từ sao kê
        pay_date_val = r.get("date")
        if isinstance(pay_date_val, (dt.date, dt.datetime)):
            pay_date_dt = pay_date_val
        else:
            try:
                pay_date_dt = pd.to_datetime(str(pay_date_val).split(" ")[0], dayfirst=True)
            except Exception:
                pay_date_dt = str(pay_date_val)

        pay_amount = float(r.get("debit") or 0.0)

        # Ghi vào worksheet
        ws.row_dimensions[cur_row].height = 20

        # Col A: MST
        c_a = ws.cell(row=cur_row, column=1, value=msts)
        c_a.font = font_data
        c_a.alignment = Alignment(horizontal="center", vertical="center")

        # Col B: Số HĐ
        c_b = ws.cell(row=cur_row, column=2, value=inv_display)
        c_b.font = font_data
        c_b.border = border_thin
        c_b.alignment = Alignment(horizontal="right" if len(inv_items) <= 1 else "left", vertical="center")

        # Col C: Ngày HĐ
        c_c = ws.cell(row=cur_row, column=3, value=date_display)
        c_c.font = font_data
        c_c.border = border_thin
        c_c.alignment = Alignment(horizontal="right", vertical="center")

        # Col D: Số tiền hóa đơn
        c_d = ws.cell(row=cur_row, column=4, value=tot_inv_amt)
        c_d.font = font_data
        c_d.number_format = '#,##0'
        c_d.border = border_thin
        c_d.alignment = Alignment(horizontal="right", vertical="center")

        # Col E: Ngày thanh toán
        c_e = ws.cell(row=cur_row, column=5, value=pay_date_dt)
        c_e.font = font_data
        if isinstance(pay_date_dt, (dt.date, dt.datetime)):
            c_e.number_format = 'dd/mm/yyyy'
        c_e.border = border_thin
        c_e.alignment = Alignment(horizontal="center", vertical="center")

        # Col F: Số tiền thanh toán
        c_f = ws.cell(row=cur_row, column=6, value=pay_amount)
        c_f.font = font_data
        c_f.number_format = '#,##0'
        c_f.border = border_thin
        c_f.alignment = Alignment(horizontal="right", vertical="center")

        # Col H: Công thức chênh lệch =D{r}-F{r}
        c_h = ws.cell(row=cur_row, column=8, value=f"=D{cur_row}-F{cur_row}")
        c_h.font = font_data
        c_h.number_format = '#,##0'
        c_h.alignment = Alignment(horizontal="right", vertical="center")

        # Col I: Số FT
        c_i = ws.cell(row=cur_row, column=9, value=ft)
        c_i.font = font_data
        c_i.alignment = Alignment(horizontal="center", vertical="center")

        cur_row += 1

    # Dòng Tổng Cộng
    total_row = cur_row
    ws.row_dimensions[total_row].height = 24
    
    for c_idx in range(1, 10):
        cell = ws.cell(row=total_row, column=c_idx)
        cell.font = font_data_bold
        if c_idx in (2, 3, 4, 5, 6):
            cell.border = border_total

    ws.cell(row=total_row, column=2, value="TỔNG CỘNG").alignment = Alignment(horizontal="center", vertical="center")
    
    sum_d = ws.cell(row=total_row, column=4, value=f"=SUM(D{start_row}:D{total_row - 1})")
    sum_d.number_format = '#,##0'
    sum_d.alignment = Alignment(horizontal="right", vertical="center")

    sum_f = ws.cell(row=total_row, column=6, value=f"=SUM(F{start_row}:F{total_row - 1})")
    sum_f.number_format = '#,##0'
    sum_f.alignment = Alignment(horizontal="right", vertical="center")

    sum_h = ws.cell(row=total_row, column=8, value=f"=SUM(H{start_row}:H{total_row - 1})")
    sum_h.number_format = '#,##0'
    sum_h.alignment = Alignment(horizontal="right", vertical="center")

    saved_path = None
    if output_path:
        saved_path = safe_save_workbook(wb, output_path)

    buf = BytesIO()
    wb.save(buf)
    raw_bytes = buf.getvalue()
    if return_meta:
        return {"bytes": raw_bytes, "saved_path": saved_path}
    return raw_bytes
