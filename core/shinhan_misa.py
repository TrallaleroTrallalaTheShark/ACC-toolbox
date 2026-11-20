# -*- coding: utf-8 -*-
"""Xử lý sao kê ngân hàng Shinhan (thẻ Debit VS) và tạo file Excel nhập khẩu MISA."""
import datetime as dt
import io
import re
from typing import Any, Dict, List, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# Từ khóa nhận diện danh mục Khoản mục chi phí MISA
WEBSITE_KEYWORDS = [
    "OPENAI", "CHATGPT", "CLAUDE", "ANTHROPIC", "FIGMA", "CLOUDFLARE", "GITHUB",
    "CHEMICLOUD", "MSFT", "MICROSOFT", "YOUTUBE", "IQIYI", "NETFLIX", "ZING",
    "ADWS", "SMART OPTOMETR", "GOOGLE", "WORKSPACE", "CANVA", "MIDJOURNEY",
    "CURSOR", "V0.DEV", "NOTION", "SLACK", "ZOOM", "ATLASSIAN", "JIRA", "NAMECHEAP", "GODADDY"
]

CONGTAC_KEYWORDS = [
    "GRAB", "GREEN SM", "OP *GREEN SM", "TAXI", "UBER", "TRIP.COM", "SOFITEL",
    "HOTEL", "MERCURE", "HANOI OPERA", "BBQ", "HANMAEUM", "CHACAHANGSON",
    "PAYOO", "CAFE", "RESTAURANT", "LOUVRE", "SUMUP", "AIRBNB", "VIETNAM AIRLINES",
    "VIETJET", "BAMBOO", "COMME AU VIETN", "LES OFFICIERS", "MONET GIVERNY",
    "MUSEE CLAUDE MONET", "LOUVRETICKET"
]

DMH_KEYWORDS = [
    "DIGI KEY", "DKC*", "MOUSER", "TCP GLOBAL", "INTERLINK", "KVASER", "ELEMENT14", "UMS*SHOP"
]

# Mẫu định dạng xuất khẩu MISA (kế thừa từ mẫu UNC66447 của công ty, bổ sung Khoản mục chi phí cho TK 6422)
MISA_CUSTOM_HEADERS = [
    "Hiển thị trên sổ",
    "Số chứng từ (*)",
    "Ngày hạch toán (*)",
    "Ngày chứng từ (*)",
    "Tài khoản chi",
    "Tài khoản nhận",
    "Mã đối tượng",
    "Nội dung thanh toán",
    "Diễn giải nội dung thanh toán",
    "Nhân viên",
    "Diễn giải",
    "TK Nợ (*)",
    "TK Có (*)",
    "Số tiền",
    "Mã đối tượng (Chi tiết)",
    "Đơn vị",
    "Khoản mục chi phí",
    "Đơn mua hàng",
    "Trường mở rộng chi tiết 8",
    "Trường mở rộng chi tiết 9",
    "Trường mở rộng chi tiết 10"
]

# Mẫu 20 cột gốc DMH (Y hệt mẫu UNC66447 của công ty)
MISA_EXACT_20_HEADERS = [
    "Hiển thị trên sổ",
    "Số chứng từ (*)",
    "Ngày hạch toán (*)",
    "Ngày chứng từ (*)",
    "Tài khoản chi",
    "Tài khoản nhận",
    "Mã đối tượng",
    "Nội dung thanh toán",
    "Diễn giải nội dung thanh toán",
    "Nhân viên",
    "Diễn giải",
    "TK Nợ (*)",
    "TK Có (*)",
    "Số tiền",
    "Mã đối tượng (Chi tiết)",
    "Đơn vị",
    "Đơn mua hàng",
    "Trường mở rộng chi tiết 8",
    "Trường mở rộng chi tiết 9",
    "Trường mở rộng chi tiết 10"
]


def parse_amount(val: Any) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace(",", "").replace(" ", "").strip()
    if not s or s == "-":
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_date(val: Any) -> dt.date:
    if isinstance(val, dt.datetime):
        return val.date()
    if isinstance(val, dt.date):
        return val
    s = str(val).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return dt.date.today()


def parse_shinhan_excel(file_bytes: bytes) -> List[Dict[str, Any]]:
    """Đọc file Excel sao kê Shinhan Bank, trích xuất danh sách giao dịch với chế độ read_only tối ưu."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return []

    # Tìm hàng tiêu đề
    h_idx = -1
    col_map = {}
    for idx, r in enumerate(rows[:10]):
        r_str = [str(c or "").strip().lower() for c in r]
        if any("ngày" in c or "date" in c for c in r_str) and any("ghi nợ" in c or "debit" in c for c in r_str):
            h_idx = idx
            for c_i, name in enumerate(r_str):
                if "ngày" in name or "date" in name:
                    col_map["date"] = c_i
                elif "ghi nợ" in name or "debit" in name:
                    col_map["debit"] = c_i
                elif "ghi có" in name or "credit" in name:
                    col_map["credit"] = c_i
                elif "ghi chú" in name or "notes" in name or "diễn giải" in name:
                    col_map["notes"] = c_i
                elif "loại" in name or "type" in name:
                    col_map["ttype"] = c_i
                elif "tham chiếu" in name or "ref" in name:
                    col_map["ref"] = c_i
            break

    if h_idx == -1:
        # Nếu không thấy tiêu đề rõ ràng, fallback theo vị trí cột thường gặp
        col_map = {"date": 0, "ttype": 1, "debit": 2, "credit": 3, "ref": 5, "notes": 6}
        h_idx = 0

    records = []
    for r in rows[h_idx + 1:]:
        if not any(r):
            continue
        date_raw = r[col_map.get("date", 0)] if col_map.get("date") is not None else None
        if date_raw is None or str(date_raw).strip() == "":
            continue

        d = parse_date(date_raw)
        debit = parse_amount(r[col_map.get("debit", 2)]) if col_map.get("debit") is not None else 0.0
        credit = parse_amount(r[col_map.get("credit", 3)]) if col_map.get("credit") is not None else 0.0
        notes = str(r[col_map.get("notes", 6)] or "").strip() if col_map.get("notes") is not None else ""
        ttype = str(r[col_map.get("ttype", 1)] or "").strip() if col_map.get("ttype") is not None else ""
        ref = str(r[col_map.get("ref", 5)] or "").strip() if col_map.get("ref") is not None else ""

        cat, kmcp, reason = classify_transaction(notes, ttype, debit, credit)

        records.append({
            "date": d,
            "debit": debit,
            "credit": credit,
            "notes": notes,
            "ttype": ttype,
            "ref": ref,
            "category": cat,
            "kmcp": kmcp,
            "reason": reason,
            "selected": (cat == "6422"),  # Mặc định chỉ tick chọn những dòng chi phí 6422
        })

    return records


def classify_transaction(notes: str, ttype: str, debit: float, credit: float) -> Tuple[str, str, str]:
    """Phân loại giao dịch vào: 6422 (16-WEBSITE / 31-CPCONGTAC), DMH, Nội bộ, Lãi/Khác."""
    n_up = notes.upper()

    # Khoản thu (Credit)
    if debit <= 0 and credit > 0:
        if "CHUYEN KHOAN NOI BO" in n_up or "CHUYỂN KHOẢN NỘI BỘ" in n_up:
            return "NOI_BO", "", "Chuyển tiền nội bộ (Có)"
        if "INTEREST" in n_up or "LÃI" in n_up:
            return "LAI", "", "Thu lãi tiền gửi"
        return "THU_KHAC", "", "Thu tiền khác"

    # Khoản chi (Debit)
    if debit > 0:
        if "CHUYEN KHOAN NOI BO" in n_up or "CHUYỂN KHOẢN NỘI BỘ" in n_up:
            return "NOI_BO", "", "Chuyển tiền nội bộ (Nợ)"
        if "OPERATION LOAN" in n_up:
            return "VAY_NH", "", "Khế ước vay/nợ ngân hàng"
        if "SMS FEE" in n_up:
            return "6422", "31-CPCONGTAC", "Phí SMS ngân hàng"

        # Kiểm tra nhóm nhà cung cấp linh kiện / DMH
        for k in DMH_KEYWORDS:
            if k in n_up:
                return "DMH", "DMH (331)", f"Khớp NCC linh kiện: {k}"

        # Kiểm tra nhóm 16-WEBSITE
        for k in WEBSITE_KEYWORDS:
            if k in n_up:
                return "6422", "16-WEBSITE", f"Khớp dịch vụ công nghệ/web: {k}"

        # Kiểm tra nhóm 31-CPCONGTAC
        for k in CONGTAC_KEYWORDS:
            if k in n_up:
                return "6422", "31-CPCONGTAC", f"Khớp công tác/di chuyển: {k}"

        # Mặc định cho các khoản quẹt thẻ còn lại
        if "PURCHASE" in n_up or "(**98)" in n_up:
            return "6422", "31-CPCONGTAC", "Thẻ purchase mặc định 31-CPCONGTAC"

    return "KHAC", "", "Giao dịch khác"


def parse_start_unc(unc_input: str) -> Tuple[str, int, int]:
    """Tách tiền tố và số từ chuỗi nhập vào (ví dụ 'UNC64638' -> ('UNC', 64638, 5))."""
    s = unc_input.strip()
    match = re.search(r"([A-Za-z]*)(\d+)", s)
    if match:
        prefix = match.group(1).upper() or "UNC"
        num = int(match.group(2))
        digits = len(match.group(2))
        return prefix, num, digits
    return "UNC", 1, 5


COL_WIDTHS_MAP = {
    "Hiển thị trên sổ": 14,
    "Số chứng từ (*)": 15,
    "Ngày hạch toán (*)": 16,
    "Ngày chứng từ (*)": 16,
    "Tài khoản chi": 28,
    "Tài khoản nhận": 25,
    "Mã đối tượng": 14,
    "Nội dung thanh toán": 18,
    "Diễn giải nội dung thanh toán": 35,
    "Nhân viên": 12,
    "Diễn giải": 32,
    "TK Nợ (*)": 10,
    "TK Có (*)": 10,
    "Số tiền": 16,
    "Mã đối tượng (Chi tiết)": 20,
    "Đơn vị": 10,
    "Khoản mục chi phí": 20,
    "Đơn mua hàng": 16,
    "Trường mở rộng chi tiết 8": 35,
    "Trường mở rộng chi tiết 9": 22,
    "Trường mở rộng chi tiết 10": 22,
}


def generate_misa_excel(items: List[Dict[str, Any]],
                        start_unc: str,
                        sort_ascending: bool = True,
                        use_custom_kmcp: bool = True,
                        tk_chi_default: str = "700001747484-BLIEN_SHIN_VS",
                        ma_dt_default: str = "BANK6",
                        don_vi_default: str = "ACC") -> bytes:
    """Tạo file Excel định dạng chuẩn MISA (kế thừa mẫu UNC66447 của công ty)."""
    # Sắp xếp danh sách
    if sort_ascending:
        items_sorted = sorted(items, key=lambda x: (x.get("date") or dt.date.today()))
    else:
        items_sorted = list(items)

    headers = MISA_CUSTOM_HEADERS if use_custom_kmcp else MISA_EXACT_20_HEADERS

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "UNC_MISA"

    # Định dạng Font & Viền theo mẫu chuẩn Roboto 9pt
    header_font = Font(name="Roboto", size=9, bold=True, color="000000")
    header_fill = PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid")
    data_font = Font(name="Roboto", size=9, bold=False, color="000000")

    thin_side = Side(style="thin", color="D1D5DB")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Ghi hàng tiêu đề
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = cell_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        col_name = headers[col_idx - 1]
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = COL_WIDTHS_MAP.get(col_name, 18)

    prefix, start_num, digits = parse_start_unc(start_unc)

    # Ghi dữ liệu từng dòng
    for row_idx_offset, it in enumerate(items_sorted):
        # Ngày
        d_val = it.get("date")
        if isinstance(d_val, str):
            d_val = parse_date(d_val)
        elif not isinstance(d_val, (dt.date, dt.datetime)):
            d_val = dt.date.today()
        # Chuyển thành datetime để Excel hiển thị đúng chuẩn như file mẫu của công ty
        d_cell = dt.datetime(d_val.year, d_val.month, d_val.day)

        # Cấp số UNC tăng tiến liên tục cho từng dòng trong danh sách xuất
        unc_code = f"{prefix}{str(start_num + row_idx_offset).zfill(digits)}"
        amount_val = int(round(float(it.get("amount") or it.get("debit") or 0)))
        tk_chi = str(it.get("tk_chi") or tk_chi_default).strip()
        tk_nhan = str(it.get("tk_nhan") or "").strip() or None
        ma_dt = str(it.get("ma_dt") or ma_dt_default).strip()
        noi_dung_tt = str(it.get("noi_dung_tt") or it.get("notes") or "").strip()

        # Nhân viên: Cho phép nhập mã (ví dụ NV033) hoặc để trống (None)
        nhan_vien_val = str(it.get("nhan_vien") or "").strip() or None

        dien_giai = str(it.get("dien_giai") or noi_dung_tt).strip()

        tk_no_raw = str(it.get("tk_no") or ("331" if it.get("category") == "DMH" else "6422")).strip()
        tk_no = int(tk_no_raw) if tk_no_raw.isdigit() else tk_no_raw

        tk_co_raw = str(it.get("tk_co") or "1121").strip()
        tk_co = int(tk_co_raw) if tk_co_raw.isdigit() else tk_co_raw

        ma_dt_ct = str(it.get("ma_dt_ct") or ma_dt).strip()
        don_vi = str(it.get("don_vi") or ("PUR" if str(tk_no) == "331" else don_vi_default)).strip()

        kmcp_val = str(it.get("kmcp") or "").strip()
        # Nếu là TK 331 (DMH) thì không bắt buộc KMCP, nhưng nếu là 6422 thì điền KMCP
        if str(tk_no) == "331":
            kmcp_final = None
        else:
            kmcp_final = kmcp_val if kmcp_val and kmcp_val not in ("DMH (331)", "Bỏ qua") else "31-CPCONGTAC"

        dmh_val = str(it.get("dmh") or "").strip() or None
        mr8_val = str(it.get("mr8") or "").strip() or None

        if use_custom_kmcp:
            # 21 cột (có thêm Khoản mục chi phí tại cột 17)
            row_data = [
                1,              # 1: Hiển thị trên sổ
                unc_code,       # 2: Số chứng từ (*)
                d_cell,         # 3: Ngày hạch toán (*)
                d_cell,         # 4: Ngày chứng từ (*)
                tk_chi,         # 5: Tài khoản chi
                tk_nhan,        # 6: Tài khoản nhận
                ma_dt,          # 7: Mã đối tượng
                43,             # 8: Nội dung thanh toán (mã số 43)
                noi_dung_tt,    # 9: Diễn giải nội dung thanh toán
                nhan_vien_val,  # 10: Nhân viên
                dien_giai,      # 11: Diễn giải
                tk_no,          # 12: TK Nợ (*)
                tk_co,          # 13: TK Có (*)
                amount_val,     # 14: Số tiền
                ma_dt_ct,       # 15: Mã đối tượng (Chi tiết)
                don_vi,         # 16: Đơn vị
                kmcp_final,     # 17: Khoản mục chi phí
                dmh_val,        # 18: Đơn mua hàng
                mr8_val,        # 19: Trường mở rộng chi tiết 8
                None,           # 20: Trường mở rộng chi tiết 9
                None            # 21: Trường mở rộng chi tiết 10
            ]
        else:
            # 20 cột gốc y hệt mẫu công ty
            row_data = [
                1,              # 1: Hiển thị trên sổ
                unc_code,       # 2: Số chứng từ (*)
                d_cell,         # 3: Ngày hạch toán (*)
                d_cell,         # 4: Ngày chứng từ (*)
                tk_chi,         # 5: Tài khoản chi
                tk_nhan,        # 6: Tài khoản nhận
                ma_dt,          # 7: Mã đối tượng
                43,             # 8: Nội dung thanh toán (mã số 43)
                noi_dung_tt,    # 9: Diễn giải nội dung thanh toán
                nhan_vien_val,  # 10: Nhân viên
                dien_giai,      # 11: Diễn giải
                tk_no,          # 12: TK Nợ (*)
                tk_co,          # 13: TK Có (*)
                amount_val,     # 14: Số tiền
                ma_dt_ct,       # 15: Mã đối tượng (Chi tiết)
                don_vi,         # 16: Đơn vị
                dmh_val,        # 17: Đơn mua hàng
                mr8_val,        # 18: Trường mở rộng chi tiết 8
                None,           # 19: Trường mở rộng chi tiết 9
                None            # 20: Trường mở rộng chi tiết 10
            ]

        ws.append(row_data)

        # Định dạng từng ô dữ liệu
        cur_row = row_idx_offset + 2
        for col_idx in range(1, len(row_data) + 1):
            cell = ws.cell(row=cur_row, column=col_idx)
            cell.font = data_font
            cell.border = cell_border

            # Căn lề & Định dạng số
            if col_idx in (3, 4):  # Ngày hạch toán / Ngày chứng từ
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (1, 2, 7, 8, 10, 12, 13, 15, 16, 17, 18):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 14:  # Số tiền
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()
