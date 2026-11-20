# -*- coding: utf-8 -*-
"""Báo cáo biến động và kiểm soát số dư tiền gửi ngân hàng hàng ngày.

Thiết kế riêng cho CÔNG TY CỔ PHẦN BÁCH LIÊN:
- Quản lý danh mục 10 tài khoản ngân hàng trọng yếu (MSB, Techcombank, MB, Shinhan, Standard Chartered, HTECH, ADG, DHP).
- Đối chiếu số dư đầu kỳ, phát sinh Thu/Chi MISA (kết hợp cả tab Quỹ cho DHP), phát sinh Thu/Chi Ngân hàng.
- Tự động phát hiện chênh lệch và xuất File Excel Báo Cáo Số Dư chuẩn mực nộp Kế toán trưởng
  (kế thừa mẫu biểu Bảng kê số dư ngân hàng của công ty).
"""
import datetime as dt
import io
import os
import re
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import pandas as pd

# -----------------------------------------------------------------------------
# DANH MỤC 10 TÀI KHOẢN TRỌNG YẾU (CÔNG TY CỔ PHẦN BÁCH LIÊN)
# -----------------------------------------------------------------------------
KEY_BANK_ACCOUNTS = [
    {
        "stt": 1,
        "acct_key": "03001010124882-BLIEN_MSB_TT",
        "bank_code": "MSB",
        "bank_name": "Ngân hàng TMCP Hàng hải Việt Nam",
        "account_no": "03001010124882",
        "purpose": "Bách Liên - Thanh toán chính",
        "patterns": ["03001010124882", "BLIEN_MSB_TT"],
        "is_dhp": False,
    },
    {
        "stt": 2,
        "acct_key": "80003385052-BLIEN_MSB_TC",
        "bank_code": "MSB",
        "bank_name": "Ngân hàng TMCP Hàng hải Việt Nam",
        "account_no": "80003385052",
        "purpose": "Bách Liên - Tài khoản thấu chi",
        "patterns": ["80003385052", "BLIEN_MSB_TC"],
        "is_dhp": False,
    },
    {
        "stt": 3,
        "acct_key": "13820587297015-BLIEN_TCB_TT",
        "bank_code": "Techcombank",
        "bank_name": "Ngân hàng TMCP Kỹ thương Việt Nam",
        "account_no": "13820587297015",
        "purpose": "Bách Liên - Tài khoản thanh toán",
        "patterns": ["13820587297015", "BLIEN_TCB_TT"],
        "is_dhp": False,
    },
    {
        "stt": 4,
        "acct_key": "19077100539016-BLIEN@DHP_TCB_TT",
        "bank_code": "Techcombank",
        "bank_name": "Ngân hàng TMCP Kỹ thương Việt Nam",
        "account_no": "19077100539016",
        "purpose": "DHP (Đỗ Hoài Phương) - Chi phí lẻ & tạm ứng",
        "patterns": ["19077100539016", "DHP", "HOAI PHUONG"],
        "is_dhp": True,
    },
    {
        "stt": 5,
        "acct_key": "19029780266669-HTECH_TCB_TT",
        "bank_code": "Techcombank",
        "bank_name": "Ngân hàng TMCP Kỹ thương Việt Nam",
        "account_no": "19029780266669",
        "purpose": "HTECH - Tài khoản thanh toán",
        "patterns": ["19029780266669", "HTECH"],
        "is_dhp": False,
    },
    {
        "stt": 6,
        "acct_key": "19029393616996-ADG_TCB_TT",
        "bank_code": "Techcombank",
        "bank_name": "Ngân hàng TMCP Kỹ thương Việt Nam",
        "account_no": "19029393616996",
        "purpose": "ADG - Tài khoản thanh toán",
        "patterns": ["19029393616996", "ADG"],
        "is_dhp": False,
    },
    {
        "stt": 7,
        "acct_key": "951486868-BLIEN_MB_TT",
        "bank_code": "MBBank",
        "bank_name": "Ngân hàng TMCP Quân đội",
        "account_no": "951486868",
        "purpose": "Bách Liên - Tài khoản thanh toán",
        "patterns": ["951486868", "BLIEN_MB_TT"],
        "is_dhp": False,
    },
    {
        "stt": 8,
        "acct_key": "66455511566-BLIEN_STAN_TT",
        "bank_code": "Standard Chartered",
        "bank_name": "Ngân hàng TNHH MTV Standard Chartered",
        "account_no": "66455511566",
        "purpose": "Bách Liên - Tài khoản thanh toán",
        "patterns": ["66455511566", "BLIEN_STAN_TT"],
        "is_dhp": False,
    },
    {
        "stt": 9,
        "acct_key": "700028641218-BLIEN_SHIN_TT",
        "bank_code": "Shinhan Bank",
        "bank_name": "Ngân hàng TNHH MTV Shinhan Việt Nam",
        "account_no": "700028641218",
        "purpose": "Bách Liên - Tài khoản thanh toán",
        "patterns": ["700028641218", "BLIEN_SHIN_TT"],
        "is_dhp": False,
    },
    {
        "stt": 10,
        "acct_key": "700001747484-BLIEN_SHIN_VS",
        "bank_code": "Shinhan Bank",
        "bank_name": "Ngân hàng TNHH MTV Shinhan Việt Nam",
        "account_no": "700001747484",
        "purpose": "Bách Liên - Thẻ tín dụng Visa",
        "patterns": ["700001747484", "BLIEN_SHIN_VS"],
        "is_dhp": False,
    },
]


def clean_num(v: Any) -> float:
    """Chuyển đổi an toàn giá trị tiền sang float, xử lý dấu phẩy, khoảng trắng, gạch ngang '-', NaN."""
    if v is None or pd.isna(v):
        return 0.0
    if isinstance(v, (int, float)):
        return 0.0 if np.isnan(v) else float(v)
    s = str(v).replace(",", "").replace(" ", "").replace("-", "").strip()
    if not s:
        return 0.0
    val = pd.to_numeric(s, errors="coerce")
    return float(val) if pd.notna(val) else 0.0


def match_account_config(label: str) -> Optional[Dict[str, Any]]:
    """Tìm cấu hình tài khoản trọng yếu phù hợp từ chuỗi tên/số tài khoản."""
    if not label or pd.isna(label):
        return None
    s = str(label).strip().upper()
    is_usd = "_USD" in s or " USD" in s
    for cfg in KEY_BANK_ACCOUNTS:
        cfg_is_usd = "_USD" in cfg["acct_key"].upper()
        if is_usd != cfg_is_usd:
            continue
        if s == cfg["acct_key"].upper():
            return cfg
        for pat in cfg["patterns"]:
            if pat.upper() in s:
                return cfg
    return None


# -----------------------------------------------------------------------------
# PHÂN TÍCH FILE SAO KÊ ĐA ĐỊNH DẠNG (MULTI-BANK STATEMENT PARSER)
# -----------------------------------------------------------------------------
def parse_single_bank_excel(content_bytes: bytes, filename: str = "") -> Dict[str, Any]:
    """Phân tích một file Excel sao kê ngân hàng và chuẩn hóa dữ liệu.
    
    Hỗ trợ tự động nhận diện:
    - Techcombank Doanh nghiệp (Txn enquiry)
    - Techcombank Cá nhân DHP (Account statement)
    - MSB (Liệt kê giao dịch / Sheet1)
    - Shinhan Bank (Thanh toán & Visa)
    - Standard Chartered Bank
    - MBBank
    """
    wb = openpyxl.load_workbook(io.BytesIO(content_bytes), data_only=True)
    res = {
        "filename": filename,
        "bank_code": "UNKNOWN",
        "account_no": "",
        "acct_key": "",
        "opening_balance": 0.0,
        "closing_balance": 0.0,
        "transactions": [],
        "total_debit": 0.0,
        "total_credit": 0.0,
    }

    sheet_names = wb.sheetnames
    ws = wb.active

    # 1. Techcombank Doanh nghiệp (Txn enquiry)
    if "Txn enquiry" in sheet_names or any("VIETNAM TECHNOLOGICAL" in str(ws.cell(r, 1).value or "").upper() for r in range(1, 4)):
        ws = wb["Txn enquiry"] if "Txn enquiry" in sheet_names else ws
        res["bank_code"] = "Techcombank"
        for r in range(1, min(15, ws.max_row + 1)):
            c1 = str(ws.cell(r, 1).value or "").strip().lower()
            c4 = str(ws.cell(r, 4).value or "").strip().lower()
            if "số tài khoản" in c1:
                res["account_no"] = str(ws.cell(r, 2).value or "").strip()
            if "số dư đầu" in c4 or "opening balance" in c4:
                val = ws.cell(r, 7).value or ws.cell(r, 6).value
                res["opening_balance"] = clean_num(val)
            if "số dư cuối" in c4 or "closing balance" in c4:
                val = ws.cell(r, 7).value or ws.cell(r, 6).value
                res["closing_balance"] = clean_num(val)

        hdr_row = 13
        for r in range(10, min(25, ws.max_row + 1)):
            row_txt = " ".join(str(ws.cell(r, c).value or "") for c in range(1, 10)).lower()
            if "ngày" in row_txt and ("ghi nợ" in row_txt or "debit" in row_txt or "số tiền" in row_txt):
                hdr_row = r
                break

        df = pd.read_excel(io.BytesIO(content_bytes), sheet_name=ws.title, header=hdr_row - 1)
        date_col = next((c for c in df.columns if "ngày" in str(c).lower() or "date" in str(c).lower()), None)
        debit_col = next((c for c in df.columns if "nợ" in str(c).lower() or "debit" in str(c).lower()), None)
        credit_col = next((c for c in df.columns if "có" in str(c).lower() or "credit" in str(c).lower()), None)
        desc_col = next((c for c in df.columns if "diễn giải" in str(c).lower() or "desc" in str(c).lower() or "nội dung" in str(c).lower()), None)
        ref_col = next((c for c in df.columns if "tham chiếu" in str(c).lower() or "ref" in str(c).lower() or "bút toán" in str(c).lower()), None)

        txs = []
        for _, row in df.iterrows():
            d_val = abs(clean_num(row.get(debit_col))) if debit_col else 0.0
            c_val = abs(clean_num(row.get(credit_col))) if credit_col else 0.0
            if d_val == 0.0 and c_val == 0.0:
                continue
            desc_val = str(row.get(desc_col) or "").strip()
            ref_val = str(row.get(ref_col) or "").strip()
            date_val = pd.to_datetime(row.get(date_col), errors="coerce")
            txs.append({
                "date": date_val,
                "debit": d_val,
                "credit": c_val,
                "ref": ref_val,
                "desc": desc_val,
                "raw_text": f"{ref_val} {desc_val}".strip()
            })
        res["transactions"] = txs

    # 2. Techcombank Cá nhân DHP (Account statement)
    elif "Account statement" in sheet_names or "DO HOAI PHUONG" in str(ws.cell(3, 2).value or "").upper():
        res["bank_code"] = "Techcombank"
        res["account_no"] = str(ws.cell(2, 2).value or "").strip() or "19077100539016"
        res["opening_balance"] = clean_num(ws.cell(3, 4).value)
        res["closing_balance"] = clean_num(ws.cell(4, 4).value)

        df = pd.read_excel(io.BytesIO(content_bytes), sheet_name=ws.title, header=7)
        txs = []
        for _, row in df.iterrows():
            d_val = clean_num(row.get("NO"))
            c_val = clean_num(row.get("CO"))
            if d_val == 0.0 and c_val == 0.0:
                continue
            desc_val = str(row.get("DIEN GIAI") or "").strip()
            ref_val = str(row.get("CHI TIET") or "").strip()
            date_val = pd.to_datetime(row.get("NGAY"), format="%d/%m/%Y", errors="coerce")
            txs.append({
                "date": date_val,
                "debit": d_val,
                "credit": c_val,
                "ref": ref_val,
                "desc": desc_val,
                "raw_text": f"{desc_val} {ref_val}".strip()
            })
        res["transactions"] = txs

    # 3. MSB (Liệt kê giao dịch / Sheet1)
    elif any("HÀNG HẢI" in str(ws.cell(r, 1).value or "").upper() for r in range(1, 12)) or "ACCOUNT STATEMENT" in str(ws.cell(3, 1).value or "").upper():
        res["bank_code"] = "MSB"
        for r in range(4, 10):
            row_txt = " ".join(str(ws.cell(r, c).value or "") for c in range(1, 10))
            m_acc = re.search(r"(\d{10,14})", row_txt)
            if m_acc and not res["account_no"]:
                res["account_no"] = m_acc.group(1)

        hdr_row = 12
        for r in range(8, min(16, ws.max_row + 1)):
            r_txt = " ".join(str(ws.cell(r, c).value or "") for c in range(1, 10)).lower()
            if "ngày giao dịch" in r_txt or "transaction date" in r_txt:
                hdr_row = r
                break

        df = pd.read_excel(io.BytesIO(content_bytes), header=hdr_row - 1)
        stt_col = df.columns[0]
        df = df[pd.to_numeric(df[stt_col], errors="coerce").notna()]

        date_col = next((c for c in df.columns if "ngày" in str(c).lower() or "date" in str(c).lower()), None)
        debit_col = next((c for c in df.columns if "nợ" in str(c).lower() or "debit" in str(c).lower()), None)
        credit_col = next((c for c in df.columns if "có" in str(c).lower() or "credit" in str(c).lower()), None)
        desc_col = next((c for c in df.columns if "diễn giải" in str(c).lower() or "description" in str(c).lower()), None)
        ref_col = next((c for c in df.columns if "bút toán" in str(c).lower() or "reference" in str(c).lower()), None)
        bal_col = next((c for c in df.columns if "số dư" in str(c).lower() or "balance" in str(c).lower()), None)

        txs = []
        for _, row in df.iterrows():
            d_val = clean_num(row.get(debit_col)) if debit_col else 0.0
            c_val = clean_num(row.get(credit_col)) if credit_col else 0.0
            if d_val == 0.0 and c_val == 0.0:
                continue
            desc_val = str(row.get(desc_col) or "").strip()
            ref_val = str(row.get(ref_col) or "").strip()
            date_val = pd.to_datetime(row.get(date_col), errors="coerce")
            bal_val = clean_num(row.get(bal_col)) if bal_col else 0.0
            txs.append({
                "date": date_val,
                "debit": d_val,
                "credit": c_val,
                "ref": ref_val,
                "desc": desc_val,
                "balance": bal_val,
                "raw_text": f"{ref_val} {desc_val}".strip()
            })
        res["transactions"] = txs
        if txs and "balance" in txs[0]:
            res["opening_balance"] = txs[0].get("balance", 0.0)
            res["closing_balance"] = txs[-1].get("balance", 0.0)

    # 4. Shinhan Bank (Thanh toán & Visa)
    elif ws.cell(1, 1).value == "Date" and ws.cell(1, 3).value == "Debit":
        res["bank_code"] = "Shinhan"
        m_sh = re.search(r"(\d{10,14})", filename)
        if m_sh:
            res["account_no"] = m_sh.group(1)

        df = pd.read_excel(io.BytesIO(content_bytes), header=0)
        txs = []
        for _, row in df.iterrows():
            d_val = clean_num(row.get("Debit"))
            c_val = clean_num(row.get("Credit"))
            if d_val == 0.0 and c_val == 0.0:
                continue
            desc_val = str(row.get("Notes") or "").strip()
            ref_val = str(row.get("Reference No") or "").strip()
            date_val = pd.to_datetime(row.get("Date"), format="%d/%m/%Y", errors="coerce")
            bal_val = clean_num(row.get("Balance"))
            txs.append({
                "date": date_val,
                "debit": d_val,
                "credit": c_val,
                "ref": ref_val,
                "desc": desc_val,
                "balance": bal_val,
                "raw_text": f"{ref_val} {desc_val}".strip()
            })
        res["transactions"] = txs
        if txs:
            res["closing_balance"] = txs[0].get("balance", 0.0)
            res["opening_balance"] = txs[-1].get("balance", 0.0)

    # 5. Standard Chartered Bank (STAN)
    elif any("VND66455511566" in str(ws.cell(r, c).value or "") for r in range(1, 15) for c in range(1, 6)) or "66455511566" in filename:
        res["bank_code"] = "Standard Chartered"
        res["account_no"] = "66455511566"
        df = pd.read_excel(io.BytesIO(content_bytes), header=8)
        txs = []
        for _, row in df.iterrows():
            amt = clean_num(row.iloc[5] if len(row) > 5 else 0)
            dc = str(row.iloc[3] if len(row) > 3 else "").strip().upper()
            d_val = amt if dc == "D" else 0.0
            c_val = amt if dc == "C" else 0.0
            if d_val == 0.0 and c_val == 0.0:
                continue
            date_val = pd.to_datetime(row.iloc[0], format="%d/%m/%Y", errors="coerce")
            txs.append({
                "date": date_val,
                "debit": d_val,
                "credit": c_val,
                "ref": "",
                "desc": f"STAN {dc} {amt:,.0f}",
                "raw_text": f"STAN {dc} {amt:,.0f}"
            })
        res["transactions"] = txs

    # 6. MBBank (MB6868 / MBBiz)
    elif "MB6868" in sheet_names or "951486868" in filename or any("NGÀY GIAO DỊCH" in str(ws.cell(r, 2).value or "").upper() for r in range(1, 8)):
        ws = wb["MB6868"] if "MB6868" in sheet_names else ws
        res["bank_code"] = "MBBank"
        res["account_no"] = "951486868"
        hdr_row = 6
        for r in range(1, 10):
            r_txt = " ".join(str(ws.cell(r, c).value or "") for c in range(1, 10)).upper()
            if "NGÀY GIAO DỊCH" in r_txt and "CHI" in r_txt and "THU" in r_txt:
                hdr_row = r
                break

        df = pd.read_excel(io.BytesIO(content_bytes), sheet_name=ws.title, header=hdr_row - 1)
        stt_col = df.columns[0]
        df = df[pd.to_numeric(df[stt_col], errors="coerce").notna()]

        date_col = next((c for c in df.columns if "ngày giao dịch" in str(c).lower()), None)
        debit_col = next((c for c in df.columns if "chi" in str(c).lower()), None)
        credit_col = next((c for c in df.columns if "thu" in str(c).lower()), None)
        desc_col = next((c for c in df.columns if "nội dung" in str(c).lower() or "diễn giải" in str(c).lower()), None)
        ref_col = next((c for c in df.columns if "bút toán" in str(c).lower() or "ref" in str(c).lower()), None)
        bal_col = next((c for c in df.columns if "số dư" in str(c).lower()), None)

        txs = []
        for _, row in df.iterrows():
            d_val = clean_num(row.get(debit_col)) if debit_col else 0.0
            c_val = clean_num(row.get(credit_col)) if credit_col else 0.0
            if d_val == 0.0 and c_val == 0.0:
                continue
            desc_val = str(row.get(desc_col) or "").strip()
            ref_val = str(row.get(ref_col) or "").strip()
            date_val = pd.to_datetime(row.get(date_col), errors="coerce")
            bal_val = clean_num(row.get(bal_col)) if bal_col else 0.0
            txs.append({
                "date": date_val,
                "debit": d_val,
                "credit": c_val,
                "ref": ref_val,
                "desc": desc_val,
                "balance": bal_val,
                "raw_text": f"{ref_val} {desc_val}".strip()
            })
        res["transactions"] = txs
        if txs and "balance" in txs[0]:
            res["closing_balance"] = txs[0].get("balance", 0.0)
            res["opening_balance"] = txs[-1].get("balance", 0.0)

    # Tự động gán acct_key nếu tìm thấy account_no hoặc filename
    if res["account_no"]:
        cfg = match_account_config(res["account_no"])
        if cfg:
            res["acct_key"] = cfg["acct_key"]
            res["bank_code"] = cfg["bank_code"]
    elif filename:
        cfg = match_account_config(filename)
        if cfg:
            res["acct_key"] = cfg["acct_key"]
            res["account_no"] = cfg["account_no"]
            res["bank_code"] = cfg["bank_code"]

    res["total_debit"] = float(sum(t["debit"] for t in res["transactions"]))
    res["total_credit"] = float(sum(t["credit"] for t in res["transactions"]))
    return res


def bank_statements_to_odoo_format(parsed_list: List[Dict[str, Any]]) -> pd.DataFrame:
    """Chuyển đổi danh sách kết quả phân tích file sao kê ngân hàng thành định dạng bảng 'Giao dịch' chuẩn Odoo."""
    rows = []
    for b_res in parsed_list:
        acct_label = b_res.get("acct_key") or b_res.get("account_no") or b_res.get("filename")
        for tx in b_res.get("transactions", []):
            d_val = tx.get("debit", 0.0)
            c_val = tx.get("credit", 0.0)
            dc_sign = "Có (tiền vào)" if c_val > 0 else "Nợ (tiền ra)"
            rows.append({
                "Ngày giờ (VN)": tx.get("date"),
                "Ngân hàng": b_res.get("bank_code", ""),
                "Tài khoản (sổ)": acct_label,
                "Mã giao dịch": tx.get("ref", ""),
                "Chiều": dc_sign,
                "Ghi nợ (tiền ra)": d_val if d_val > 0 else None,
                "Ghi có (tiền vào)": c_val if c_val > 0 else None,
                "Số dư": tx.get("balance", None),
                "Người thụ hưởng / chuyển": "",
                "Diễn giải": tx.get("desc", ""),
                "Khóa giao dịch": tx.get("ref", "") or f"{acct_label}_{tx.get('date')}_{d_val}_{c_val}",
                "Đối chiếu phiếu": "Chưa đối chiếu",
                "Phiếu MISA": "",
                "Mã đối tác": "",
                "Tên đối tác": "",
                "Mã FT": "",
                "Luồng thu": "",
                "Căn cứ nhận diện": "",
            })
    return pd.DataFrame(rows)


def is_unposted_color(color) -> bool:
    """Kiểm tra màu của font hoặc fill có phải là dấu hiệu chứng từ chưa ghi sổ trên MISA không.
    Trên MISA (SME / AMIS), chứng từ chưa ghi sổ (bỏ ghi / nháp) hiển thị bằng chữ MÀU XANH
    (bao gồm cả xanh lá FF008000 và xanh lam 000070C0 / 0000FF / Theme 4).
    Chứng từ đã ghi sổ bình thường luôn có chữ màu ĐEN (FF000000 / Theme 1).
    """
    if not color:
        return False
    try:
        # 1. Indexed color trong bảng màu chuẩn của Excel
        indexed = getattr(color, "indexed", None)
        if indexed is not None and isinstance(indexed, int) and 0 <= indexed < len(COLOR_INDEX):
            hex_str = COLOR_INDEX[indexed]
            if len(hex_str) >= 6:
                h = hex_str[-6:]
                r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
                if (g >= 80 and g > r + 20 and g > b + 15) or (b >= 80 and b > r + 20):
                    return True

        # 2. RGB Hex color (AARRGGBB hoặc RRGGBB)
        rgb = getattr(color, "rgb", None) or getattr(color, "value", None)
        if isinstance(rgb, str) and len(rgb) >= 6:
            hex_str = rgb[-6:]
            r = int(hex_str[0:2], 16)
            g = int(hex_str[2:4], 16)
            b = int(hex_str[4:6], 16)
            # a. Xanh lá (Green - chuẩn mặc định nhiều bản MISA SME): R=0, G=128 (80), B=0
            if g >= 80 and g > r + 20 and g > b + 15:
                return True
            # b. Xanh lam / xanh dương (Blue - MISA AMIS / Office Accent 1): B chiếm ưu thế rõ rệt
            if b >= 80 and b > r + 20 and b >= g - 25 and r < 160:
                return True

        # 3. Theme color (Theme 4: Accent 1 Blue, Theme 8: Accent 5, Theme 9: Accent 6, Theme 10: Hyperlink)
        theme = getattr(color, "theme", None)
        if theme is not None and theme in (4, 8, 9, 10):
            tint = getattr(color, "tint", 0.0) or 0.0
            if tint < 0.85:
                return True
    except Exception:
        pass
    return False

is_blue_color = is_unposted_color


def is_unposted_row_by_col(row, columns) -> bool:
    """Nhận diện chứng từ chưa ghi sổ qua cột trạng thái (nếu có trong file Excel)."""
    unposted_keywords = ("chưa ghi sổ", "chua ghi so", "bỏ ghi", "bo ghi", "chưa ghi", "chua ghi", "draft", "unposted", "false", "0")
    for col in columns:
        col_lower = str(col).lower().strip()
        if any(k in col_lower for k in ("ghi sổ", "ghi so", "trạng thái", "trang thai", "tình trạng", "tinh trang", "posted", "status")):
            val = str(row.get(col, "")).lower().strip()
            if val in unposted_keywords:
                return True
    return False


def get_unposted_excel_rows(path_or_source, sheet_idx=0, header_row=0) -> set:
    """Quét các dòng Excel có chữ hoặc nền màu xanh lam (chứng từ chưa ghi sổ trên MISA).
    Trả về set các số thứ tự dòng Excel (1-based row index) bắt đầu từ sau header_row.
    """
    unposted_rows = set()
    if not path_or_source:
        return unposted_rows
    try:
        if isinstance(path_or_source, bytes):
            src = io.BytesIO(path_or_source)
        elif hasattr(path_or_source, "read") and hasattr(path_or_source, "seek"):
            pos = path_or_source.tell()
            data = path_or_source.read()
            path_or_source.seek(pos)
            src = io.BytesIO(data)
        else:
            src = str(path_or_source)
            if not os.path.exists(src):
                return unposted_rows

        wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
        sheets = wb.sheetnames
        if isinstance(sheet_idx, int):
            ws = wb[sheets[sheet_idx]]
        else:
            ws = wb[sheet_idx] if sheet_idx in sheets else wb.active

        start_r = header_row + 2
        for r_idx, row in enumerate(ws.iter_rows(min_row=start_r), start=start_r):
            is_unposted = False
            for cell in row[:20]:
                if cell.font and is_blue_color(cell.font.color):
                    is_unposted = True
                    break
                if cell.fill and getattr(cell.fill, "fill_type", None):
                    if is_blue_color(getattr(cell.fill, "start_color", None)) or is_blue_color(getattr(cell.fill, "end_color", None)):
                        is_unposted = True
                        break
            if is_unposted:
                unposted_rows.add(r_idx)
        wb.close()
    except Exception:
        pass
    return unposted_rows


def load_misa_file(path_or_bytes: Any, is_quy: bool = False) -> pd.DataFrame:
    """Nạp file MISA (hoặc từ Odoo account.payment) và trả về DataFrame với các cột chuẩn."""
    import json
    from pathlib import Path
    
    if isinstance(path_or_bytes, bytes):
        src = io.BytesIO(path_or_bytes)
    else:
        src = path_or_bytes

    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    sheets = wb.sheetnames
    
    # 1. Nếu là file xuất từ Odoo account.payment (có sheet Data)
    if "Data" in sheets:
        if isinstance(path_or_bytes, bytes):
            src.seek(0)
        df_raw = pd.read_excel(src, sheet_name="Data", dtype=str)
        if "state" in df_raw.columns:
            df_raw = df_raw[df_raw["state"].fillna("posted") == "posted"]
        
        guid_file = Path(__file__).resolve().parent.parent / "tools" / "guid_taikhoan.json"
        gmap = {}
        if guid_file.exists():
            try:
                with open(guid_file, encoding="utf-8") as f:
                    gmap = json.load(f)
            except Exception:
                pass
        
        acct_col = df_raw["mi_bank_account_id"].map(lambda g: gmap.get(str(g).upper()) or gmap.get(str(g)) or f"(chưa rõ TK) {str(g)[:8]}")
        loai_col = df_raw["payment_type"].map({"inbound": "Thu tiền gửi", "outbound": "Chi tiền gửi"}).fillna("")
        
        res = pd.DataFrame({
            "Số chứng từ": df_raw["name"].fillna("").astype(str).str.strip(),
            "Ngày chứng từ": df_raw["date"],
            "Loại chứng từ": loai_col,
            "Số tài khoản NH": acct_col,
            "Số tiền": pd.to_numeric(df_raw["amount"], errors="coerce").fillna(0),
            "Diễn giải": df_raw["ref"].fillna("").astype(str),
        })
        return res[res["Số chứng từ"] != ""].copy()

    # 2. File Excel MISA xuất tay
    first_sheet = sheets[0]
    if isinstance(path_or_bytes, bytes):
        src.seek(0)
    raw_head = pd.read_excel(src, sheet_name=first_sheet, header=None, nrows=25, dtype=object)
    h_idx = None
    for i, row in raw_head.iterrows():
        if any(isinstance(c, str) and "Số chứng từ" in c for c in row.values):
            h_idx = i
            break
        if any(isinstance(c, str) and "Số CT" in c for c in row.values):
            h_idx = i
            break
            
    if h_idx is None:
        h_idx = 0

    if isinstance(path_or_bytes, bytes):
        src.seek(0)
    df = pd.read_excel(src, sheet_name=first_sheet, header=h_idx, dtype=object)

    # Loại bỏ các bút toán chưa ghi sổ (chữ màu xanh lam / chưa hạch toán trên MISA)
    unposted_rows = get_unposted_excel_rows(path_or_bytes, sheet_idx=first_sheet, header_row=h_idx)
    excel_rows = df.index + h_idx + 2
    is_unp = excel_rows.isin(unposted_rows) | df.apply(lambda r: is_unposted_row_by_col(r, df.columns), axis=1)
    if is_unp.any():
        df = df[~is_unp].copy()
    
    col_map = {}
    for c in df.columns:
        c_str = str(c).strip()
        if c_str in ("Số chứng từ", "Số CT") and "Số chứng từ" not in col_map.values():
            col_map[c] = "Số chứng từ"
        elif c_str in ("Ngày chứng từ", "Ngày CT") and "Ngày chứng từ" not in col_map.values():
            col_map[c] = "Ngày chứng từ"
        elif c_str in ("Số tiền", "Số tiền (VND)", "Số tiền (VNĐ)") and "Số tiền" not in col_map.values():
            col_map[c] = "Số tiền"
        elif c_str in ("Số tài khoản NH", "Tài khoản NH", "Số TK NH") and "Số tài khoản NH" not in col_map.values():
            col_map[c] = "Số tài khoản NH"
        elif c_str in ("Diễn giải", "Lý do") and "Diễn giải" not in col_map.values():
            col_map[c] = "Diễn giải"
        elif c_str in ("Loại chứng từ", "Loại CT") and "Loại chứng từ" not in col_map.values():
            col_map[c] = "Loại chứng từ"

    # Chỉ đổi tên các cột cần chuẩn hóa
    rename_dict = {k: v for k, v in col_map.items() if k != v}
    if rename_dict:
        df = df.rename(columns=rename_dict)

    # Đảm bảo các cột chính luôn tồn tại dạng Series duy nhất
    if "Số chứng từ" in df.columns:
        if isinstance(df["Số chứng từ"], pd.DataFrame):
            df["Số chứng từ"] = df["Số chứng từ"].iloc[:, 0]
    else:
        df["Số chứng từ"] = ""

    for req in ("Ngày chứng từ", "Số tiền", "Diễn giải", "Số tài khoản NH", "Loại chứng từ"):
        if req in df.columns:
            if isinstance(df[req], pd.DataFrame):
                df[req] = df[req].iloc[:, 0]
        else:
            df[req] = ""

    v_series = df["Số chứng từ"].fillna("").astype(str).str.strip()
    df = df[v_series != ""].copy()
    v_series2 = df["Số chứng từ"].astype(str)
    df = df[~v_series2.str.contains(r"Tổng cộng|Tổng", case=False, na=False)]
    return df.reset_index(drop=True)


def load_odoo_transactions(path_or_bytes: Any) -> List[Dict[str, Any]]:
    """Nạp danh sách giao dịch Odoo từ file Excel (sheet Giao dịch hoặc Data)."""
    if isinstance(path_or_bytes, bytes):
        src = io.BytesIO(path_or_bytes)
    else:
        src = path_or_bytes
        
    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    target_sheet = "Giao dịch" if "Giao dịch" in wb.sheetnames else ("Data" if "Data" in wb.sheetnames else wb.sheetnames[0])
    
    if isinstance(path_or_bytes, bytes):
        src.seek(0)
    df = pd.read_excel(src, sheet_name=target_sheet, dtype=object)
    return df.to_dict(orient="records")


def resolve_balance_chain(txs: List[Dict[str, Any]]) -> Tuple[Optional[float], Optional[float]]:
    """Giải mã chuỗi số dư ngân hàng (Graph Transition Resolver).
    Tìm ra số dư đầu kỳ (chưa có giao dịch nào dẫn tới nó) và số dư cuối kỳ (chưa có giao dịch nào xuất phát từ nó)."""
    befores = set()
    afters = set()
    for t in txs:
        b_after = clean_num(t.get("pre_balance") if t.get("pre_balance") is not None else t.get("Số dư"))
        deb = clean_num(t.get("debit") if t.get("debit") is not None else t.get("Ghi nợ (tiền ra)"))
        cred = clean_num(t.get("credit") if t.get("credit") is not None else t.get("Ghi có (tiền vào)"))
        if b_after <= 0:
            continue
        b_before = b_after + deb - cred
        afters.add(round(b_after))
        befores.add(round(b_before))

    start_cands = befores - afters
    end_cands = afters - befores
    s_val = float(list(start_cands)[0]) if len(start_cands) == 1 else None
    e_val = float(list(end_cands)[0]) if len(end_cands) == 1 else None
    return s_val, e_val


# -----------------------------------------------------------------------------
# TỔNG HỢP BIẾN ĐỘNG & ĐỐI CHIẾU 10 TÀI KHOẢN TRỌNG YẾU
# -----------------------------------------------------------------------------
def build_daily_balance_summary(
    d_from: dt.date,
    d_to: dt.date,
    df_misa_nh: pd.DataFrame,
    df_misa_quy: Optional[pd.DataFrame] = None,
    odoo_transactions: Optional[List[Dict[str, Any]]] = None,
    bank_files_data: Optional[List[Dict[str, Any]]] = None,
    df_nb: Optional[pd.DataFrame] = None,
    df_chi: Optional[pd.DataFrame] = None,
    df_thu: Optional[pd.DataFrame] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Tính toán bảng tổng hợp số dư và chênh lệch cho 10 tài khoản trọng yếu của Bách Liên.
    
    Returns:
        (df_summary, df_variances, df_dhp_detail)
    """
    def _is_empty_or_nan(v: Any) -> bool:
        if v is None:
            return True
        s = str(v).strip().lower()
        return s in ("", "nan", "none", "false")

    m_nh = df_misa_nh.copy() if df_misa_nh is not None and not df_misa_nh.empty else pd.DataFrame()
    if not m_nh.empty:
        m_nh["acct_col"] = m_nh["Số tài khoản NH"].astype(str)
        m_nh["amt"] = m_nh["Số tiền"].map(clean_num)
        m_nh["date"] = pd.to_datetime(m_nh["Ngày chứng từ"], errors="coerce").dt.date
        m_nh["vouch"] = m_nh["Số chứng từ"].astype(str)
        loai_nh = m_nh["Loại chứng từ"].astype(str) if "Loại chứng từ" in m_nh.columns else pd.Series([""] * len(m_nh))
        m_nh["is_chi"] = m_nh["vouch"].str.startswith(("UNC", "CTTG")) | loai_nh.str.contains(r"chi|outbound", case=False, na=False)
        m_nh["is_thu"] = m_nh["vouch"].str.startswith("NTTK") | loai_nh.str.contains(r"thu|inbound", case=False, na=False)

    m_quy = df_misa_quy.copy() if df_misa_quy is not None and not df_misa_quy.empty else pd.DataFrame()
    if not m_quy.empty:
        m_quy["amt"] = m_quy["Số tiền"].map(clean_num)
        m_quy["date"] = pd.to_datetime(m_quy["Ngày chứng từ"], errors="coerce").dt.date
        m_quy["vouch"] = m_quy["Số chứng từ"].astype(str)
        loai_q = m_quy["Loại chứng từ"].astype(str) if "Loại chứng từ" in m_quy.columns else pd.Series([""] * len(m_quy))
        m_quy["is_chi"] = m_quy["vouch"].str.startswith("PC") | loai_q.str.contains(r"chi", case=False, na=False)
        m_quy["is_thu"] = m_quy["vouch"].str.startswith("PT") | loai_q.str.contains(r"thu", case=False, na=False)
        m_quy["desc"] = m_quy["Diễn giải"].astype(str)

    bank_txs_by_acct: Dict[str, List[Dict[str, Any]]] = {cfg["acct_key"]: [] for cfg in KEY_BANK_ACCOUNTS}
    open_bal_by_acct: Dict[str, float] = {cfg["acct_key"]: 0.0 for cfg in KEY_BANK_ACCOUNTS}
    close_bal_by_acct: Dict[str, float] = {cfg["acct_key"]: 0.0 for cfg in KEY_BANK_ACCOUNTS}

    bank_files_accts = set()
    if bank_files_data:
        for b_res in bank_files_data:
            if b_res.get("acct_key"):
                bank_files_accts.add(b_res["acct_key"])

    # 1. Nạp từ Odoo nếu có (bỏ qua các tài khoản đã được nạp trực tiếp từ Bank Files để tránh trùng lặp)
    if odoo_transactions:
        for t in odoo_transactions:
            acct_desc = str(t.get("bank_account_desc") or t.get("Tài khoản (sổ)") or "")
            cfg = match_account_config(acct_desc)
            if not cfg:
                continue
            k = cfg["acct_key"]
            if k in bank_files_accts:
                continue
            time_val = t.get("trans_time") if t.get("trans_time") is not None else t.get("Ngày giờ (VN)")
            t_time = pd.to_datetime(time_val, errors="coerce")
            t_date = t_time.date() if pd.notna(t_time) else None
            if t_date and (t_date < d_from or t_date > d_to):
                continue
            
            dc = str(t.get("dc_sign") or "").upper()
            chieu = str(t.get("Chiều") or "").upper()
            if not dc and chieu:
                dc = "C" if ("CÓ" in chieu or "VÀO" in chieu) else ("D" if ("NỢ" in chieu or "RA" in chieu) else "")
            
            deb = clean_num(t.get("debit_amount") if t.get("debit_amount") is not None else t.get("Ghi nợ (tiền ra)"))
            cred = clean_num(t.get("credit_amount") if t.get("credit_amount") is not None else t.get("Ghi có (tiền vào)"))
            pre_bal = clean_num(t.get("pre_balance_amount") if t.get("pre_balance_amount") is not None else t.get("Số dư"))
            ref_val = str(t.get("trans_serial") or t.get("Mã giao dịch") or "")
            desc_val = str(t.get("remark") or t.get("Diễn giải") or "")
            matched_val = str(t.get("matched_payment_ref") or t.get("Phiếu MISA") or "")

            bank_txs_by_acct[k].append({
                "date": t_date,
                "time": t_time,
                "ref": ref_val,
                "debit": deb if dc == "D" or deb > 0 else 0.0,
                "credit": cred if dc == "C" or cred > 0 else 0.0,
                "desc": desc_val,
                "pre_balance": pre_bal,
                "source": "Odoo",
                "matched_ref": matched_val
            })

    # 2. Nạp từ Bank Files nếu có
    if bank_files_data:
        for b_res in bank_files_data:
            k = b_res.get("acct_key")
            if not k or k not in bank_txs_by_acct:
                continue
            if b_res.get("opening_balance"):
                open_bal_by_acct[k] = clean_num(b_res["opening_balance"])
            if b_res.get("closing_balance"):
                close_bal_by_acct[k] = clean_num(b_res["closing_balance"])
            for tx in b_res.get("transactions", []):
                t_date = tx["date"].date() if pd.notna(tx.get("date")) else None
                if t_date and (t_date < d_from or t_date > d_to):
                    continue
                bank_txs_by_acct[k].append({
                    "date": t_date,
                    "ref": tx.get("ref", ""),
                    "debit": clean_num(tx.get("debit")),
                    "credit": clean_num(tx.get("credit")),
                    "desc": tx.get("desc", ""),
                    "source": "BankFile",
                    "matched_ref": ""
                })

    summary_rows = []
    variances_list = []
    dhp_detail_list = []

    for cfg in KEY_BANK_ACCOUNTS:
        k = cfg["acct_key"]
        pats = cfg["patterns"]
        is_dhp = cfg["is_dhp"]
        is_cfg_usd = "_USD" in k.upper()
        pat_regex = "|".join(re.escape(p) for p in pats)

        def _match_series(series: pd.Series) -> pd.Series:
            s_up = series.astype(str).str.upper()
            mask = s_up.str.contains(pat_regex, case=False, na=False)
            if not is_cfg_usd:
                mask = mask & (~s_up.str.contains(r"_USD| USD", regex=True, na=False))
            return mask

        m_sub = pd.DataFrame()
        if not m_nh.empty:
            m_sub = m_nh[_match_series(m_nh["acct_col"])]
            m_sub = m_sub[(m_sub["date"] >= d_from) & (m_sub["date"] <= d_to)]

        m_thu = float(m_sub[m_sub["is_thu"]]["amt"].sum()) if not m_sub.empty else 0.0
        m_chi = float(m_sub[m_sub["is_chi"]]["amt"].sum()) if not m_sub.empty else 0.0

        # Chuyển tiền nội bộ (CTNB) MISA: Nợ TK nhận (Thu) / Có TK chuyển (Chi)
        ctnb_out = 0.0
        ctnb_in = 0.0
        if df_nb is not None and not df_nb.empty:
            if "TK chuyển đi (Nợ)" in df_nb.columns:
                c_out = df_nb[_match_series(df_nb["TK chuyển đi (Nợ)"])]
                if not c_out.empty:
                    col_amt = "Số tiền Nợ" if "Số tiền Nợ" in c_out.columns and c_out["Số tiền Nợ"].notna().any() else "Số tiền MISA"
                    ctnb_out = float(c_out[col_amt].map(clean_num).sum())
            if "TK nhận (Có)" in df_nb.columns:
                c_in = df_nb[_match_series(df_nb["TK nhận (Có)"])]
                if not c_in.empty:
                    col_amt = "Số tiền Có" if "Số tiền Có" in c_in.columns and c_in["Số tiền Có"].notna().any() else "Số tiền MISA"
                    ctnb_in = float(c_in[col_amt].map(clean_num).sum())

        quy_thu = 0.0
        quy_chi = 0.0
        m_nh_vouchs = set(m_sub["vouch"].dropna().astype(str)) if not m_sub.empty else set()
        if is_dhp and df_chi is not None and df_thu is not None and not df_chi.empty and not df_thu.empty:
            # Ưu tiên lấy đúng các phiếu Quỹ đã được đối chiếu qua giao dịch ngân hàng thực tế
            # Tránh điều kiện trùng số tiền tròn vơ nhầm các phiếu Quỹ tiền mặt thuần túy (100k, 1.5M...)
            if "Tài khoản" in df_chi.columns:
                c_dhp_sub = df_chi[_match_series(df_chi["Tài khoản"])]
                for _, cr in c_dhp_sub.iterrows():
                    st = str(cr.get("Trạng thái") or "").strip()
                    grp = str(cr.get("Nhóm") or "").strip()
                    vouch = str(cr.get("Số chứng từ MISA") or "").strip()
                    amt_m = clean_num(cr.get("Số tiền MISA"))
                    if not vouch or _is_empty_or_nan(vouch) or amt_m <= 0:
                        continue
                    if st.startswith(("Phiếu chi Quỹ tiền mặt", "Chưa ghi sổ", "Odoo có")) or "Quỹ tiền mặt" in grp or "Chưa ghi sổ" in grp:
                        continue
                    if vouch in m_nh_vouchs:
                        continue
                    quy_chi += amt_m
                    dhp_detail_list.append({
                        "Tài khoản": k,
                        "Nguồn": "MISA Quỹ",
                        "Loại": "Chi (PC)",
                        "Số chứng từ": vouch,
                        "Ngày": cr.get("Ngày"),
                        "Số tiền": amt_m,
                        "Diễn giải": str(cr.get("Diễn giải MISA") or ""),
                    })
            if "Tài khoản" in df_thu.columns:
                t_dhp_sub = df_thu[_match_series(df_thu["Tài khoản"])]
                for _, tr in t_dhp_sub.iterrows():
                    st = str(tr.get("Trạng thái") or "").strip()
                    grp = str(tr.get("Nhóm") or "").strip()
                    vouch = str(tr.get("Số chứng từ MISA") or "").strip()
                    amt_m = clean_num(tr.get("Số tiền MISA"))
                    if not vouch or _is_empty_or_nan(vouch) or amt_m <= 0:
                        continue
                    if st.startswith(("Phiếu thu Quỹ tiền mặt", "Chưa ghi sổ", "Odoo có", "Có chưa có", "NCC hoàn tiền chưa có")) or "Quỹ tiền mặt" in grp or "Chưa ghi sổ" in grp:
                        continue
                    if vouch in m_nh_vouchs:
                        continue
                    quy_thu += amt_m
                    dhp_detail_list.append({
                        "Tài khoản": k,
                        "Nguồn": "MISA Quỹ",
                        "Loại": "Thu (PT)",
                        "Số chứng từ": vouch,
                        "Ngày": tr.get("Ngày"),
                        "Số tiền": amt_m,
                        "Diễn giải": str(tr.get("Diễn giải MISA") or ""),
                    })
        elif is_dhp and not m_quy.empty:
            q_sub = m_quy[(m_quy["date"] >= d_from) & (m_quy["date"] <= d_to)]
            b_txs_dhp = bank_txs_by_acct.get(k, [])
            b_deb_amts = [round(t["debit"]) for t in b_txs_dhp if t["debit"] > 0]
            b_cred_amts = [round(t["credit"]) for t in b_txs_dhp if t["credit"] > 0]

            for _, qr in q_sub.iterrows():
                q_amt = round(qr["amt"])
                q_desc = qr["desc"]
                if qr["is_chi"]:
                    if q_amt in b_deb_amts or "HOAI PHUONG" in q_desc.upper() or "DHP" in q_desc.upper() or "NOP TIEN" in q_desc.upper():
                        quy_chi += qr["amt"]
                        dhp_detail_list.append({
                            "Tài khoản": k,
                            "Nguồn": "MISA Quỹ",
                            "Loại": "Chi (PC)",
                            "Số chứng từ": qr["vouch"],
                            "Ngày": qr["date"],
                            "Số tiền": qr["amt"],
                            "Diễn giải": q_desc
                        })
                elif qr["is_thu"]:
                    if q_amt in b_cred_amts or "HOAI PHUONG" in q_desc.upper() or "DHP" in q_desc.upper():
                        quy_thu += qr["amt"]
                        dhp_detail_list.append({
                            "Tài khoản": k,
                            "Nguồn": "MISA Quỹ",
                            "Loại": "Thu (PT)",
                            "Số chứng từ": qr["vouch"],
                            "Ngày": qr["date"],
                            "Số tiền": qr["amt"],
                            "Diễn giải": q_desc
                        })

        m_total_thu = float(m_thu + ctnb_in + quy_thu)
        m_total_chi = float(m_chi + ctnb_out + quy_chi)

        b_txs = bank_txs_by_acct.get(k, [])
        b_thu = float(sum(clean_num(t["credit"]) for t in b_txs))
        b_chi = float(sum(clean_num(t["debit"]) for t in b_txs))

        # Tính Số dư đầu kỳ & Số dư cuối kỳ từ sao kê ngân hàng nếu chưa nạp từ Bank Files
        op_bal = float(open_bal_by_acct.get(k, 0.0))
        cl_bal = float(close_bal_by_acct.get(k, 0.0))

        txs_with_bal = [t for t in b_txs if clean_num(t.get("pre_balance")) > 0]
        if txs_with_bal:
            # 1. Giải mã chuỗi số dư thực tế qua Graph Transition Resolver
            res_start, res_end = resolve_balance_chain(txs_with_bal)
            if op_bal == 0.0 and res_start is not None:
                op_bal = float(res_start)
            if cl_bal == 0.0 and res_end is not None:
                cl_bal = float(res_end)

            # 2. Dự phòng theo thứ tự thời gian nếu chuỗi số dư có nhánh trùng
            if op_bal == 0.0 or cl_bal == 0.0:
                def _sort_key(tx):
                    t_val = tx.get("time")
                    if pd.notna(t_val) and isinstance(t_val, (pd.Timestamp, dt.datetime)):
                        return (0, t_val)
                    d_val = tx.get("date")
                    if pd.notna(d_val) and isinstance(d_val, (pd.Timestamp, dt.date)):
                        return (1, pd.to_datetime(d_val))
                    return (2, pd.Timestamp.min)

                txs_chrono = sorted(txs_with_bal, key=_sort_key)
                has_time_detail = any(
                    tx.get("time") is not None and pd.notna(tx.get("time"))
                    and hasattr(tx.get("time"), "time") and tx.get("time").time() != dt.time(0, 0)
                    for tx in txs_with_bal
                )
                if not has_time_detail:
                    txs_chrono = list(reversed(txs_with_bal))

                if cl_bal == 0.0:
                    cl_bal = float(clean_num(txs_chrono[-1].get("pre_balance")))
                if op_bal == 0.0:
                    op_bal = float(cl_bal - b_thu + b_chi)

        if cl_bal == 0.0 and op_bal > 0:
            cl_bal = float(op_bal + b_thu - b_chi)
        elif op_bal == 0.0 and cl_bal > 0:
            op_bal = float(cl_bal - b_thu + b_chi)

        diff_thu = float(m_total_thu - b_thu)
        diff_chi = float(m_total_chi - b_chi)

        if abs(diff_thu) < 1.0 and abs(diff_chi) < 1.0:
            status = "🟢 Khớp 100%"
            note = "Khớp hoàn toàn"
        else:
            status_parts = []
            if abs(diff_thu) >= 1.0:
                status_parts.append(f"Lệch Thu {diff_thu:+,.0f} đ")
            if abs(diff_chi) >= 1.0:
                status_parts.append(f"Lệch Chi {diff_chi:+,.0f} đ")
            status = "🔴 " + ", ".join(status_parts)
            note = "Cần kiểm tra hạch toán"

        summary_rows.append({
            "STT": cfg["stt"],
            "Tài khoản ngân hàng": k,
            "Tên ngân hàng": cfg["bank_name"],
            "Mục đích / Đơn vị": cfg["purpose"],
            "Số dư đầu kỳ": op_bal,
            "Phát sinh Nợ (Thu MISA)": m_total_thu,
            "Phát sinh Có (Chi MISA)": m_total_chi,
            "Số dư cuối kỳ (MISA)": op_bal + m_total_thu - m_total_chi,
            "Thu (Sao kê NH)": b_thu,
            "Chi (Sao kê NH)": b_chi,
            "Số dư cuối kỳ (NH)": cl_bal,
            "Thu (Chênh lệch)": diff_thu,
            "Chi (Chênh lệch)": diff_chi,
            "Tình trạng": status,
            "Ghi chú": note
        })

        # Trích xuất Giải trình chênh lệch
        if df_chi is not None and df_thu is not None:
            # 1. Thu chưa khớp
            if not df_thu.empty and "Tài khoản" in df_thu.columns:
                t_sub = df_thu[_match_series(df_thu["Tài khoản"])]
                for _, tr in t_sub.iterrows():
                    st = str(tr.get("Trạng thái") or "").strip()
                    grp = str(tr.get("Nhóm") or "").strip()
                    if st.startswith("Khớp") or "Quỹ tiền mặt" in st or "Quỹ tiền mặt" in grp:
                        continue
                    if st == "Chưa ghi sổ" or "Chưa ghi sổ" in grp:
                        continue
                    amt = clean_num(tr.get("Số tiền Odoo") if pd.notna(tr.get("Số tiền Odoo")) else tr.get("Số tiền MISA"))
                    if amt <= 0:
                        continue
                    flow = str(tr.get("Luồng thu") or "").lower()
                    desc_odoo = str(tr.get("Diễn giải Odoo") or "")
                    desc_misa = str(tr.get("Diễn giải MISA") or "")
                    desc = desc_odoo if desc_odoo else desc_misa
                    ref = str(tr.get("Mã GD Odoo") or tr.get("Số chứng từ MISA") or "")
                    note_txt = str(tr.get("Ghi chú") or "")
                    
                    chieu = "Thu (Báo có)"
                    if "MISA có" in st:
                        chieu = "Thu (MISA)"
                        reason = "MISA đã lập phiếu thu nhưng ngân hàng chưa báo Có (hoặc hạch toán nhầm TK / lệch ngày)"
                        action = "Kiểm tra lại tài khoản thực nhận hoặc ngày hạch toán trên MISA"
                    elif "chưa ghi sổ" in st.lower():
                        reason = note_txt if "CHƯA GHI SỔ" in note_txt else "Ngân hàng đã báo Có; MISA đã lập phiếu thu nhưng CHƯA GHI SỔ (chữ màu xanh)"
                        action = "Kế toán vào MISA mở phiếu thu kiểm tra và bấm Ghi sổ"
                    elif "lãi tiền gửi" in flow or "interest" in desc.lower():
                        reason = "Lãi tiền gửi ngân hàng định kỳ, MISA chưa lập phiếu thu"
                        action = "Kế toán lập phiếu thu lãi tiền gửi ngân hàng (Có 515)"
                    elif "hoàn tiền" in flow or "hoàn trả" in desc.lower() or "hoàn tiền" in st.lower():
                        reason = "NCC hoàn tiền mua hàng, MISA chưa hạch toán thu"
                        action = "Kế toán kiểm tra đơn mua hàng và lập phiếu thu giảm chi phí/thu hồi công nợ"
                    elif "ngoại tệ" in st.lower():
                        reason = "Giao dịch ngoại tệ, cần kiểm tra tỷ giá hạch toán"
                        action = "Kế toán kiểm tra chứng từ ngoại tệ"
                    else:
                        reason = "Khách hàng chuyển khoản thanh toán, MISA chưa lập phiếu thu (NTTK)"
                        action = "Kế toán công nợ kiểm tra hóa đơn và lập phiếu thu NTTK"

                    variances_list.append({
                        "Ngày": tr.get("Ngày") or d_from,
                        "Tài khoản": k,
                        "Ngân hàng": cfg["bank_code"],
                        "Chiều": chieu,
                        "Số tiền": amt,
                        "Mã GD / FT": ref,
                        "Diễn giải ngân hàng": desc,
                        "Lý do chênh lệch": reason,
                        "Hướng xử lý": action,
                    })

            # 2. Chi chưa khớp
            if not df_chi.empty and "Tài khoản" in df_chi.columns:
                c_sub = df_chi[_match_series(df_chi["Tài khoản"])]
                for _, cr in c_sub.iterrows():
                    st = str(cr.get("Trạng thái") or "").strip()
                    grp = str(cr.get("Nhóm") or "").strip()
                    if st.startswith("Khớp") or "Quỹ tiền mặt" in st or "Quỹ tiền mặt" in grp:
                        continue
                    if st == "Chưa ghi sổ" or "Chưa ghi sổ" in grp:
                        continue
                    if "DHP" in grp and is_dhp and dhp_detail_list:
                        # Đã được khớp và giải trình chi tiết trong Sheet DHP
                        continue
                        
                    desc_odoo = str(cr.get("Diễn giải Odoo") or "")
                    desc_misa = str(cr.get("Diễn giải MISA") or "")
                    
                    if "MISA có" in st:
                        amt = clean_num(cr.get("Số tiền MISA"))
                        if amt <= 0:
                            continue
                        variances_list.append({
                            "Ngày": cr.get("Ngày") or d_from,
                            "Tài khoản": k,
                            "Ngân hàng": cfg["bank_code"],
                            "Chiều": "Chi (MISA)",
                            "Số tiền": amt,
                            "Mã GD / FT": str(cr.get("Số chứng từ MISA") or ""),
                            "Diễn giải ngân hàng": desc_misa or "(MISA chưa có diễn giải)",
                            "Lý do chênh lệch": "MISA đã lập UNC nhưng ngân hàng chưa trừ tiền (hoặc lệch ngày)",
                            "Hướng xử lý": "Kiểm tra portal ngân hàng xem lệnh đã duyệt chưa hoặc theo dõi ngày tiếp theo",
                        })
                    elif "Odoo có" in st or "chưa có phiếu" in st.lower() or "cần xem lại" in st.lower() or "Chi TK DHP" in st or "lãi vay" in st.lower():
                        amt = clean_num(cr.get("Số tiền Odoo"))
                        if amt <= 0:
                            continue
                        desc_low = desc_odoo.lower()
                        note_txt = str(cr.get("Ghi chú") or "")
                        if "chưa ghi sổ" in st.lower():
                            reason = note_txt if "CHƯA GHI SỔ" in note_txt else "Ngân hàng đã trừ tiền; MISA đã lập phiếu chi nhưng CHƯA GHI SỔ (chữ màu xanh)"
                            action = "Kế toán vào MISA mở phiếu chi kiểm tra và bấm Ghi sổ"
                        elif "Chi TK DHP" in st:
                            reason = "Chi từ tài khoản DHP nhưng chưa nạp file MISA Quỹ (hoặc MISA Quỹ chưa lập phiếu chi)"
                            action = "Tải file MISA tab Quỹ lên để đối chiếu tự động, hoặc kiểm tra lập phiếu chi PC trên Quỹ"
                        elif "lãi" in desc_low or "lai" in desc_low or "lãi vay" in st.lower():
                            reason = "Ngân hàng tự động trích nợ lãi khế ước vay, kế toán gom hạch toán UNC lãi tổng cuối tháng"
                            action = "Theo dõi và đối chiếu với UNC thanh toán lãi vay định kỳ"
                        elif "phí" in desc_low or amt < 100000:
                            reason = "Phí dịch vụ ngân hàng / phí quản lý tài khoản, MISA chưa hạch toán"
                            action = "Hạch toán phí ngân hàng TK 6425 / 112"
                        elif cfg["bank_code"] == "Standard Chartered":
                            reason = "Ngân hàng Standard Chartered trừ tiền thanh toán quốc tế / debit"
                            action = "Kiểm tra tờ khai / invoice quốc tế để lập UNC"
                        else:
                            reason = "Ngân hàng đã trừ tiền nhưng MISA chưa lập phiếu chi (UNC)"
                            action = "Kế toán kiểm tra hồ sơ thanh toán và lập UNC bổ sung"
                            
                        variances_list.append({
                            "Ngày": cr.get("Ngày") or d_from,
                            "Tài khoản": k,
                            "Ngân hàng": cfg["bank_code"],
                            "Chiều": "Chi (Báo nợ)",
                            "Số tiền": amt,
                            "Mã GD / FT": str(cr.get("Mã GD Odoo") or ""),
                            "Diễn giải ngân hàng": desc_odoo or "(Ngân hàng chưa có diễn giải)",
                            "Lý do chênh lệch": reason,
                            "Hướng xử lý": action,
                        })
        else:
            # Fallback nếu không có df_chi / df_thu
            if abs(diff_thu) >= 1.0 or abs(diff_chi) >= 1.0:
                for bt in b_txs:
                    if _is_empty_or_nan(bt.get("matched_ref")):
                        amt = bt["credit"] if bt["credit"] > 0 else bt["debit"]
                        if amt <= 0:
                            continue
                        variances_list.append({
                            "Ngày": bt["date"] or d_from,
                            "Tài khoản": k,
                            "Ngân hàng": cfg["bank_code"],
                            "Chiều": "Thu (Có)" if bt["credit"] > 0 else "Chi (Nợ)",
                            "Số tiền": amt,
                            "Mã GD / FT": bt["ref"],
                            "Diễn giải ngân hàng": bt["desc"],
                            "Lý do chênh lệch": "MISA chưa lên chứng từ thu/chi",
                            "Hướng xử lý": "Báo kế toán lập phiếu tương ứng"
                        })

    df_summary = pd.DataFrame(summary_rows)
    df_variances = pd.DataFrame(variances_list)
    df_dhp_detail = pd.DataFrame(dhp_detail_list)
    return df_summary, df_variances, df_dhp_detail


# -----------------------------------------------------------------------------
# XUẤT FILE EXCEL BÁO CÁO CHUẨN KẾ TOÁN TRƯỞNG (OPENPYXL)
# -----------------------------------------------------------------------------
def export_daily_balance_excel(
    df_summary: pd.DataFrame,
    df_variances: pd.DataFrame,
    df_dhp_detail: pd.DataFrame,
    report_date_str: str = "",
    creator_name: str = "Lê Quốc An",
) -> bytes:
    """Xuất file Excel Báo cáo Số dư và Đối chiếu Ngân hàng theo form mẫu chuẩn của Kế toán trưởng."""
    wb = openpyxl.Workbook()
    
    font_family = "Segoe UI"
    font_title = Font(name=font_family, size=15, bold=True, color="1E3A8A")
    font_sub = Font(name=font_family, size=10, italic=True, color="475569")
    font_comp = Font(name=font_family, size=10, bold=True, color="0F766E")
    font_header = Font(name=font_family, size=9.5, bold=True, color="FFFFFF")
    font_data = Font(name=font_family, size=9.5)
    font_data_bold = Font(name=font_family, size=9.5, bold=True)
    font_total = Font(name=font_family, size=10, bold=True, color="0F172A")

    fill_hdr_main = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_hdr_misa = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    fill_hdr_bank = PatternFill(start_color="1E40AF", end_color="1E40AF", fill_type="solid")
    fill_hdr_diff = PatternFill(start_color="B91C1C", end_color="B91C1C", fill_type="solid")
    fill_hdr_adjust = PatternFill(start_color="0D9488", end_color="0D9488", fill_type="solid")
    fill_hdr_net = PatternFill(start_color="4338CA", end_color="4338CA", fill_type="solid")
    fill_total = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_ok = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fill_warn = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_highlight_green = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")
    font_highlight_green = Font(name=font_family, size=9.5, color="14532D")

    thin_border = Side(style="thin", color="CBD5E1")
    double_bottom = Side(style="double", color="334155")
    cell_border = Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border)
    total_border = Border(left=thin_border, right=thin_border, top=thin_border, bottom=double_bottom)

    # -------------------------------------------------------------------------
    # SHEET 1: BÁO CÁO TỔNG HỢP (Theo form chuẩn Kế toán trưởng)
    # -------------------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "Báo cáo số dư"
    ws1.views.sheetView[0].showGridLines = True

    ws1["A1"] = "CÔNG TY CỔ PHẦN BÁCH LIÊN"
    ws1["A1"].font = font_comp
    ws1["A2"] = "BẢNG KÊ BIẾN ĐỘNG & ĐỐI CHIẾU SỐ DƯ TIỀN GỬI NGÂN HÀNG"
    ws1["A2"].font = font_title
    ws1["A3"] = f"Ngày báo cáo: {report_date_str} — Người lập: {creator_name} — Áp dụng các tài khoản trọng yếu"
    ws1["A3"].font = font_sub

    headers_group = [
        ("A5", "D5", "THÔNG TIN TÀI KHOẢN NGÂN HÀNG", fill_hdr_main),
        ("E5", "G5", "SỐ LIỆU HẠCH TOÁN MISA (ĐỒNG)", fill_hdr_misa),
        ("H5", "J5", "SAO KÊ NGÂN HÀNG THỰC TẾ (ĐỒNG)", fill_hdr_bank),
        ("K5", "L5", "CHÊNH LỆCH BAN ĐẦU (MISA - SAO KÊ)", fill_hdr_diff),
        ("M5", "N5", "ĐIỀU CHỈNH SAU GIẢI TRÌNH (+)", fill_hdr_adjust),
        ("O5", "P5", "CHÊNH LỆCH THỰC TẾ (NET)", fill_hdr_net),
        ("Q5", "R5", "ĐÁNH GIÁ & GHI CHÚ", fill_hdr_main),
    ]
    for start, end, label, fill_c in headers_group:
        ws1.merge_cells(f"{start}:{end}")
        c = ws1[start]
        c.value = label
        c.font = font_header
        c.fill = fill_c
        c.alignment = Alignment(horizontal="center", vertical="center")

    sub_headers = [
        "STT", "Tài khoản ngân hàng", "Tên ngân hàng", "Mục đích / Đơn vị",
        "Số dư đầu kỳ", "Phát sinh Nợ (Thu)", "Phát sinh Có (Chi)",
        "Thu (Báo có)", "Chi (Báo nợ)", "Số dư cuối kỳ (NH)",
        "Thu (Lệch thô)", "Chi (Lệch thô)",
        "Thu điều chỉnh (+)", "Chi điều chỉnh (+)",
        "Thu lệch ròng", "Chi lệch ròng",
        "Tình trạng sau giải trình", "Ghi chú"
    ]
    for col_idx, h_text in enumerate(sub_headers, 1):
        cell = ws1.cell(row=6, column=col_idx, value=h_text)
        cell.font = font_header
        if col_idx <= 4 or col_idx >= 17:
            cell.fill = fill_hdr_main
        elif col_idx <= 7:
            cell.fill = fill_hdr_misa
        elif col_idx <= 10:
            cell.fill = fill_hdr_bank
        elif col_idx <= 12:
            cell.fill = fill_hdr_diff
        elif col_idx <= 14:
            cell.fill = fill_hdr_adjust
        else:
            cell.fill = fill_hdr_net
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
    ws1.row_dimensions[6].height = 28

    start_row = 7
    for i, row in df_summary.iterrows():
        r_idx = start_row + i
        ws1.row_dimensions[r_idx].height = 22
        is_even = (i % 2 == 1)

        ws1.cell(row=r_idx, column=1, value=row["STT"]).alignment = Alignment(horizontal="center")
        ws1.cell(row=r_idx, column=2, value=row["Tài khoản ngân hàng"]).alignment = Alignment(horizontal="left")
        ws1.cell(row=r_idx, column=3, value=row["Tên ngân hàng"]).alignment = Alignment(horizontal="left")
        ws1.cell(row=r_idx, column=4, value=row["Mục đích / Đơn vị"]).alignment = Alignment(horizontal="left")

        c_op = ws1.cell(row=r_idx, column=5, value=row["Số dư đầu kỳ"])
        c_mn = ws1.cell(row=r_idx, column=6, value=row["Phát sinh Nợ (Thu MISA)"])
        c_mc = ws1.cell(row=r_idx, column=7, value=row["Phát sinh Có (Chi MISA)"])
        c_bt = ws1.cell(row=r_idx, column=8, value=row["Thu (Sao kê NH)"])
        c_bc = ws1.cell(row=r_idx, column=9, value=row["Chi (Sao kê NH)"])
        c_cl = ws1.cell(row=r_idx, column=10, value=f"=+E{r_idx}+H{r_idx}-I{r_idx}")
        c_dt = ws1.cell(row=r_idx, column=11, value=f"=+F{r_idx}-H{r_idx}")
        c_dc = ws1.cell(row=r_idx, column=12, value=f"=+G{r_idx}-I{r_idx}")

        # Cột điều chỉnh sau giải trình (đọc tự động từ Sheet Giải trình chênh lệch: Tự động CỘNG ngân hàng thiếu và TRỪ ngân hàng thừa khi nhầm TK/ngày)
        c_at = ws1.cell(row=r_idx, column=13, value=f'=SUMIFS(\'Giải trình chênh lệch\'!$F:$F, \'Giải trình chênh lệch\'!$C:$C, $B{r_idx}, \'Giải trình chênh lệch\'!$E:$E, "Thu (Báo có)*", \'Giải trình chênh lệch\'!$J:$J, "*Đã hạch toán*") - SUMIFS(\'Giải trình chênh lệch\'!$F:$F, \'Giải trình chênh lệch\'!$C:$C, $B{r_idx}, \'Giải trình chênh lệch\'!$E:$E, "Thu (MISA)*", \'Giải trình chênh lệch\'!$J:$J, "*Đã hạch toán*")')
        c_ac = ws1.cell(row=r_idx, column=14, value=f'=SUMIFS(\'Giải trình chênh lệch\'!$F:$F, \'Giải trình chênh lệch\'!$C:$C, $B{r_idx}, \'Giải trình chênh lệch\'!$E:$E, "Chi (Báo nợ)*", \'Giải trình chênh lệch\'!$J:$J, "*Đã hạch toán*") - SUMIFS(\'Giải trình chênh lệch\'!$F:$F, \'Giải trình chênh lệch\'!$C:$C, $B{r_idx}, \'Giải trình chênh lệch\'!$E:$E, "Chi (MISA)*", \'Giải trình chênh lệch\'!$J:$J, "*Đã hạch toán*")')

        # Cột chênh lệch thực tế còn lại (Net)
        c_nt_thu = ws1.cell(row=r_idx, column=15, value=f"=+K{r_idx}+M{r_idx}")
        c_nt_chi = ws1.cell(row=r_idx, column=16, value=f"=+L{r_idx}+N{r_idx}")

        # Tình trạng sau giải trình
        c_st = ws1.cell(row=r_idx, column=17, value=f'=IF(AND(ABS(O{r_idx})<1, ABS(P{r_idx})<1), IF(AND(ABS(K{r_idx})<1, ABS(L{r_idx})<1), "🟢 Khớp 100%", "🟢 Khớp sau giải trình"), "🔴 Còn lệch thực tế")')
        c_nt = ws1.cell(row=r_idx, column=18, value=row["Ghi chú"])

        for c_idx in range(1, 19):
            cell = ws1.cell(row=r_idx, column=c_idx)
            cell.font = font_data
            cell.border = cell_border
            if is_even:
                cell.fill = fill_zebra
            if 5 <= c_idx <= 16:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (1, 17):
                cell.alignment = Alignment(horizontal="center", vertical="center")

        if abs(row["Thu (Chênh lệch)"]) >= 1:
            c_dt.fill = fill_warn
            c_dt.font = Font(name=font_family, size=9.5, bold=True, color="B91C1C")
        if abs(row["Chi (Chênh lệch)"]) >= 1:
            c_dc.fill = fill_warn
            c_dc.font = Font(name=font_family, size=9.5, bold=True, color="B91C1C")

    tot_row = start_row + len(df_summary)
    ws1.row_dimensions[tot_row].height = 24
    ws1.merge_cells(f"A{tot_row}:D{tot_row}")
    c_tot_label = ws1[f"A{tot_row}"]
    c_tot_label.value = "TỔNG CỘNG TOÀN CÔNG TY"
    c_tot_label.font = font_total
    c_tot_label.alignment = Alignment(horizontal="center", vertical="center")

    for c_idx in range(1, 19):
        cell = ws1.cell(row=tot_row, column=c_idx)
        cell.fill = fill_total
        cell.border = total_border
        if 5 <= c_idx <= 16:
            col_let = get_column_letter(c_idx)
            cell.value = f"=SUM({col_let}{start_row}:{col_let}{tot_row - 1})"
            cell.font = font_total
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif c_idx == 17:
            cell.value = f'=IF(AND(ABS(O{tot_row})<1, ABS(P{tot_row})<1), "🟢 TOÀN BỘ ĐÃ KHỚP", "🔴 CÒN CHÊNH LỆCH THỰC TẾ")'
            cell.font = font_total
            cell.alignment = Alignment(horizontal="center", vertical="center")

    # Conditional Formatting động trên Sheet 1 cho chênh lệch ròng và tình trạng
    rule_warn_thu = FormulaRule(formula=[f"ABS(O{start_row})>=1"], stopIfTrue=False, fill=fill_warn, font=Font(name=font_family, size=9.5, bold=True, color="B91C1C"))
    rule_warn_chi = FormulaRule(formula=[f"ABS(P{start_row})>=1"], stopIfTrue=False, fill=fill_warn, font=Font(name=font_family, size=9.5, bold=True, color="B91C1C"))
    rule_status_ok = FormulaRule(formula=[f'ISNUMBER(SEARCH("Khớp", Q{start_row}))'], stopIfTrue=True, fill=fill_ok, font=Font(name=font_family, size=9.5, bold=True, color="15803D"))
    rule_status_warn = FormulaRule(formula=[f'ISNUMBER(SEARCH("lệch", Q{start_row}))'], stopIfTrue=True, fill=fill_warn, font=Font(name=font_family, size=9.5, bold=True, color="B91C1C"))

    ws1.conditional_formatting.add(f"O{start_row}:O{tot_row}", rule_warn_thu)
    ws1.conditional_formatting.add(f"P{start_row}:P{tot_row}", rule_warn_chi)
    ws1.conditional_formatting.add(f"Q{start_row}:Q{tot_row}", rule_status_ok)
    ws1.conditional_formatting.add(f"Q{start_row}:Q{tot_row}", rule_status_warn)

    sign_row = tot_row + 3
    ws1[f"B{sign_row}"] = "Người lập biểu"
    ws1[f"B{sign_row}"].font = font_data_bold
    ws1[f"B{sign_row}"].alignment = Alignment(horizontal="center")
    ws1[f"B{sign_row + 1}"] = "(Ký, ghi rõ họ tên)"
    ws1[f"B{sign_row + 1}"].font = font_sub
    ws1[f"B{sign_row + 1}"].alignment = Alignment(horizontal="center")
    ws1[f"B{sign_row + 4}"] = creator_name
    ws1[f"B{sign_row + 4}"].font = font_data_bold
    ws1[f"B{sign_row + 4}"].alignment = Alignment(horizontal="center")

    ws1[f"M{sign_row}"] = "Kế toán trưởng"
    ws1[f"M{sign_row}"].font = font_data_bold
    ws1[f"M{sign_row}"].alignment = Alignment(horizontal="center")
    ws1[f"M{sign_row + 1}"] = "(Ký, ghi rõ họ tên)"
    ws1[f"M{sign_row + 1}"].font = font_sub
    ws1[f"M{sign_row + 1}"].alignment = Alignment(horizontal="center")

    for c_idx in range(1, 19):
        col_let = get_column_letter(c_idx)
        if c_idx == 1:
            ws1.column_dimensions[col_let].width = 6
        elif c_idx == 2:
            ws1.column_dimensions[col_let].width = 34
        elif c_idx == 3:
            ws1.column_dimensions[col_let].width = 24
        elif c_idx == 4:
            ws1.column_dimensions[col_let].width = 30
        elif 5 <= c_idx <= 16:
            ws1.column_dimensions[col_let].width = 18
        elif c_idx == 17:
            ws1.column_dimensions[col_let].width = 26
        else:
            ws1.column_dimensions[col_let].width = 22

    # -------------------------------------------------------------------------
    # SHEET 2: GIẢI TRÌNH CHÊNH LỆCH CẦN XỬ LÝ
    # -------------------------------------------------------------------------
    ws2 = wb.create_sheet(title="Giải trình chênh lệch")
    ws2.views.sheetView[0].showGridLines = True
    ws2["A1"] = "CHI TIẾT CÁC GIAO DỊCH CHÊNH LỆCH CẦN XỬ LÝ / BỔ SUNG CHỨNG TỪ"
    ws2["A1"].font = font_title
    ws2["A2"] = f"Danh sách phục vụ giải trình Kế toán trưởng ngày {report_date_str}"
    ws2["A2"].font = font_sub

    var_headers = [
        "STT", "Ngày giao dịch", "Tài khoản", "Ngân hàng", "Chiều",
        "Số tiền (VNĐ)", "Mã GD / FT", "Diễn giải ngân hàng", "Lý do chênh lệch",
        "Xác nhận điều chỉnh", "Ghi chú giải trình"
    ]
    for c_idx, h_text in enumerate(var_headers, 1):
        cell = ws2.cell(row=4, column=c_idx, value=h_text)
        cell.font = font_header
        cell.fill = fill_hdr_diff if c_idx <= 9 else (fill_hdr_adjust if c_idx == 10 else fill_hdr_main)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border
    ws2.row_dimensions[4].height = 24

    if df_variances.empty:
        ws2.cell(row=5, column=1, value="1").alignment = Alignment(horizontal="center")
        ws2.merge_cells("B5:K5")
        ws2["B5"] = "🟢 Không có giao dịch chênh lệch nào trong ngày. Mọi tài khoản đã khớp 100%."
        ws2["B5"].font = Font(name=font_family, size=10, bold=True, color="15803D")
    else:
        for i, vr in df_variances.iterrows():
            r = 5 + i
            ws2.cell(row=r, column=1, value=i + 1).alignment = Alignment(horizontal="center")
            date_val = vr.get("Ngày")
            if pd.notna(date_val):
                if hasattr(date_val, "strftime"):
                    date_str = date_val.strftime("%d/%m/%Y")
                else:
                    d_dt = pd.to_datetime(date_val, errors="coerce")
                    date_str = d_dt.strftime("%d/%m/%Y") if pd.notna(d_dt) else str(date_val)
            else:
                date_str = ""
            ws2.cell(row=r, column=2, value=date_str).alignment = Alignment(horizontal="center")
            ws2.cell(row=r, column=3, value=vr.get("Tài khoản")).alignment = Alignment(horizontal="left")
            ws2.cell(row=r, column=4, value=vr.get("Ngân hàng")).alignment = Alignment(horizontal="center")
            ws2.cell(row=r, column=5, value=vr.get("Chiều")).alignment = Alignment(horizontal="center")
            
            c_amt = ws2.cell(row=r, column=6, value=clean_num(vr.get("Số tiền")))
            c_amt.number_format = "#,##0"
            c_amt.alignment = Alignment(horizontal="right")
            c_amt.font = font_data_bold
            
            ws2.cell(row=r, column=7, value=vr.get("Mã GD / FT")).alignment = Alignment(horizontal="left")
            ws2.cell(row=r, column=8, value=vr.get("Diễn giải ngân hàng")).alignment = Alignment(horizontal="left")
            ws2.cell(row=r, column=9, value=vr.get("Lý do chênh lệch")).alignment = Alignment(horizontal="left")
            
            # Cột 10: Xác nhận điều chỉnh (Mặc định: Chưa hạch toán)
            ws2.cell(row=r, column=10, value="Chưa hạch toán").alignment = Alignment(horizontal="center")
            
            # Cột 11: Ghi chú giải trình (để trống cho kế toán ghi chú thêm)
            ws2.cell(row=r, column=11, value="").alignment = Alignment(horizontal="left")

            for c in range(1, 12):
                ws2.cell(row=r, column=c).border = cell_border
                ws2.cell(row=r, column=c).font = font_data
        
        tot_v_row = 5 + len(df_variances)
        ws2.merge_cells(f"A{tot_v_row}:E{tot_v_row}")
        ws2[f"A{tot_v_row}"] = "TỔNG TIỀN CHÊNH LỆCH CẦN XỬ LÝ"
        ws2[f"A{tot_v_row}"].font = font_total
        ws2[f"A{tot_v_row}"].alignment = Alignment(horizontal="center")
        
        c_v_tot = ws2.cell(row=tot_v_row, column=6, value=f"=SUM(F5:F{tot_v_row - 1})")
        c_v_tot.number_format = "#,##0"
        c_v_tot.font = font_total
        c_v_tot.alignment = Alignment(horizontal="right")
        
        for c in range(1, 12):
            cell_tot = ws2.cell(row=tot_v_row, column=c)
            cell_tot.fill = fill_total
            cell_tot.border = total_border

        # 1. Thêm Dropdown Data Validation cho Cột 10 (Xác nhận điều chỉnh)
        dv_status = DataValidation(
            type="list",
            formula1='"Chưa hạch toán,Đã hạch toán,Đã hạch toán (khác ngày),Đã hạch toán (nhầm TK)"',
            allow_blank=True
        )
        ws2.add_data_validation(dv_status)
        dv_status.add(f"J5:J{tot_v_row - 1}")

        # 2. Thêm Conditional Formatting Highlight cả dòng màu xanh pastel mint dịu mắt khi Đã hạch toán
        rule_row_green = FormulaRule(
            formula=['ISNUMBER(SEARCH("Đã hạch toán", $J5))'],
            stopIfTrue=True,
            fill=fill_highlight_green,
            font=font_highlight_green
        )
        ws2.conditional_formatting.add(f"A5:K{tot_v_row - 1}", rule_row_green)

    for c in range(1, 12):
        col_let = get_column_letter(c)
        if c == 1:
            ws2.column_dimensions[col_let].width = 6
        elif c == 2:
            ws2.column_dimensions[col_let].width = 14
        elif c == 3:
            ws2.column_dimensions[col_let].width = 32
        elif c == 4:
            ws2.column_dimensions[col_let].width = 16
        elif c == 5:
            ws2.column_dimensions[col_let].width = 16
        elif c == 6:
            ws2.column_dimensions[col_let].width = 18
        elif c == 7:
            ws2.column_dimensions[col_let].width = 22
        elif c in (8, 9):
            ws2.column_dimensions[col_let].width = 35
        elif c == 10:
            ws2.column_dimensions[col_let].width = 24
        elif c == 11:
            ws2.column_dimensions[col_let].width = 32

    # -------------------------------------------------------------------------
    # SHEET 3: CHI TIẾT ĐỐI CHIẾU TK DHP (TAB NGÂN HÀNG & QUỸ)
    # -------------------------------------------------------------------------
    ws3 = wb.create_sheet(title="Chi tiết DHP (NH & Quỹ)")
    ws3.views.sheetView[0].showGridLines = True
    ws3["A1"] = "BẢNG KÊ CHỨNG TỪ ĐỐI CHIẾU RIÊNG TÀI KHOẢN DHP (19077100539016)"
    ws3["A1"].font = font_title
    ws3["A2"] = "Phản ánh giao dịch phát sinh qua cả 2 phân hệ: Tab Ngân hàng (UNC/NTTK) và Tab Quỹ (PC/PT)"
    ws3["A2"].font = font_sub

    dhp_headers = ["STT", "Nguồn hạch toán", "Loại chứng từ", "Số chứng từ", "Ngày chứng từ", "Số tiền (VNĐ)", "Diễn giải"]
    for c_idx, h_text in enumerate(dhp_headers, 1):
        cell = ws3.cell(row=4, column=c_idx, value=h_text)
        cell.font = font_header
        cell.fill = fill_hdr_misa
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border
    ws3.row_dimensions[4].height = 24

    if df_dhp_detail.empty:
        ws3.cell(row=5, column=1, value="1").alignment = Alignment(horizontal="center")
        ws3.merge_cells("B5:G5")
        ws3["B5"] = "Không có chứng từ tab Quỹ phát sinh cho DHP trong khoảng thời gian này."
    else:
        for i, dr in df_dhp_detail.iterrows():
            r = 5 + i
            ws3.cell(row=r, column=1, value=i + 1).alignment = Alignment(horizontal="center")
            ws3.cell(row=r, column=2, value=dr.get("Nguồn")).alignment = Alignment(horizontal="center")
            ws3.cell(row=r, column=3, value=dr.get("Loại")).alignment = Alignment(horizontal="center")
            ws3.cell(row=r, column=4, value=dr.get("Số chứng từ")).alignment = Alignment(horizontal="center")
            ws3.cell(row=r, column=5, value=str(dr.get("Ngày") or "")).alignment = Alignment(horizontal="center")
            
            c_amt = ws3.cell(row=r, column=6, value=clean_num(dr.get("Số tiền")))
            c_amt.number_format = "#,##0"
            c_amt.alignment = Alignment(horizontal="right")
            
            ws3.cell(row=r, column=7, value=dr.get("Diễn giải")).alignment = Alignment(horizontal="left")
            for c in range(1, 8):
                ws3.cell(row=r, column=c).border = cell_border
                ws3.cell(row=r, column=c).font = font_data

    for c in range(1, 8):
        col_let = get_column_letter(c)
        ws3.column_dimensions[col_let].width = 16 if c <= 5 else (20 if c == 6 else 45)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
