# -*- coding: utf-8 -*-
"""Engine đối chiếu và tự động hóa khớp Hóa đơn điện tử meInvoice/Odoo với Phiếu báo nợ ngân hàng.

Quy trình:
1. Bóc tách danh sách giao dịch từ Sổ phụ / Phiếu báo nợ (STT, Mã FT, Số tiền, Diễn giải).
2. Chuẩn hóa và bóc tách mã Đơn mua hàng (DMH / PO) với cơ chế tự động phục hồi các số bị ngắt quãng do ngân hàng chèn khoảng trắng.
3. Truy vấn Odoo & MISA để lấy Ký hiệu HĐ, Số HĐ, Ngày HĐ, Tên NCC, MST, Tổng tiền kèm cơ chế ưu tiên PO đang hiệu lực (purchase/done) và khử trùng PO hủy (cancel).
4. Quét thư mục chứa hóa đơn PDF tải từ MISA meInvoice, tự động đổi tên chuẩn theo Mã FT.
5. Xuất Bảng kê đối chiếu Master Excel phục vụ giải trình thuế/ngân hàng.
"""
import io
import os
import re
import shutil
import unicodedata
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import pandas as pd
from pypdf import PdfReader

from core import odoo_po


def clean_text_for_match(s: str) -> str:
    """Loại bỏ dấu tiếng Việt và ký tự đặc biệt để so khớp tên NCC hoặc diễn giải."""
    if not s:
        return ""
    s_norm = unicodedata.normalize("NFD", s)
    s_flat = "".join(c for c in s_norm if not unicodedata.combining(c))
    return re.sub(r"[^a-zA-Z0-9]", "", s_flat).lower()


def extract_ft_code(ref_no: str, desc: str) -> str:
    """Trích xuất mã FT hoặc số bút toán ngân hàng chuẩn xác."""
    # 1. Tìm trong ref_no: e.g. "IB20SML247 / FT262512STN0" hoặc "EBANKING31 / H0726252KGKGBBFB"
    m = re.search(r"\b(FT\w+|H\d\w+)\b", ref_no or "")
    if m:
        return m.group(1).strip()
    # 2. Tìm trong desc: e.g. "FT262532RRC5"
    m = re.search(r"\b(FT\w+|H\d\w+)\b", desc or "")
    if m:
        return m.group(1).strip()
    # 3. Fallback lấy phần sau dấu gạch chéo
    if ref_no:
        parts = [p.strip() for p in ref_no.split("/") if p.strip()]
        if parts:
            return parts[-1]
    return ""


def clean_and_extract_dmhs(desc: str) -> List[str]:
    """Bóc tách các mã đơn mua hàng (DMH/PO) từ nội dung diễn giải.
    
    Tự động xử lý các tình huống đặc thù của sao kê ngân hàng:
    - Ngân hàng ngắt dòng / chèn khoảng trắng giữa các chữ số: ví dụ '1 01359-2' -> 101359,
      '10205 7-2' -> 102057, '10121 9-1' -> 101219, 'DMH9825 8-2' -> 98258, '965 23-1' -> 96523,
      '1013 99 1' -> 101399, '9 8686 3' -> 98686, '9 7905 3' -> 97905.
    - Bảo vệ mã Ủy nhiệm chi (UNC 62476, N63858) để không nhầm sang PO.
    - Loại bỏ số tài khoản ngân hàng và các mã định danh nội bộ.
    """
    if not desc:
        return []

    c = desc
    # 1. Bỏ tiền tố ngân hàng (số tài khoản trích nợ, ref giao dịch hệ thống)
    c = re.sub(r"^\d+-(?:Ref\s+[A-Z0-9]+-\s*)?(?:CK\s+24/7\s+cho\s+\w+-)?", "", c)
    c = re.sub(r"^\d+-[A-Z0-9]+-", "", c)

    # 2. Chuẩn hóa DMH và dấu cách
    c = re.sub(r"(?i)D\s*M\s*H\s*", "DMH", c)
    c = re.sub(r"(?i)DMH\s+(\d+)", r"DMH\1", c)

    # 3. Chuẩn hóa phần trăm và đợt chi
    c = re.sub(r"(\d+)\s*%", r"\1%", c)
    c = re.sub(r"(\d+)\s*PT", r"\1PT", c)
    c = re.sub(r"(\d+)\s*-\s*(\d+)", r"\1-\2", c)
    c = re.sub(r"(?i)Lan[_\s]*(\d+)", r"Lan\1", c)

    # 4. Bảo vệ mã UNC: UNC 62476, UNC62 475, N63858
    c = re.sub(r"(?i)(?:UNC|N)\s*(\d{1,3})\s*(\d{2,4})", r"UNC_\1\2", c)
    c = re.sub(r"(?i)(?:UNC|N)\s*(\d{4,6})", r"UNC_\1", c)

    # 5. Gộp DMH với số bị tách khoảng trắng: ví dụ DMH9825 8-2 -> DMH98258-2
    def fix_dmh_prefix(m):
        p1 = m.group(1)
        p2 = m.group(2)
        suf = m.group(3) or ""
        comb = p1 + p2
        if (len(comb) == 5 and 50000 <= int(comb) <= 99999) or (len(comb) == 6 and 100000 <= int(comb) <= 109999):
            return f"DMH{comb}{suf}"
        return m.group(0)

    c = re.sub(r"(?i)DMH(\d+)\s+(\d+)(-\d+)?", fix_dmh_prefix, c)

    # 6. Gộp các số DMH bị tách đôi bởi dấu cách trong chuỗi
    def merge_split(text):
        tokens = re.split(r"(\s+)", text)
        i = 0
        res = []
        while i < len(tokens):
            tok = tokens[i]
            m_hyphen = re.match(r"^(\d+)(-\d+)?$", tok)
            if m_hyphen:
                d_part = m_hyphen.group(1)
                suffix = m_hyphen.group(2) or ""
                is_full_5 = len(d_part) == 5 and 50000 <= int(d_part) <= 99999
                is_full_6 = len(d_part) == 6 and 100000 <= int(d_part) <= 109999

                # Nếu chưa phải số PO hoàn chỉnh, thử ghép với token kế tiếp
                if not (is_full_5 or is_full_6):
                    if i + 2 < len(tokens):
                        nxt_tok = tokens[i + 2]
                        m_nxt = re.match(r"^(\d+)(-\d+)?$", nxt_tok)
                        if m_nxt:
                            nxt_d = m_nxt.group(1)
                            nxt_suf = m_nxt.group(2) or ""
                            comb = d_part + nxt_d
                            if (len(comb) == 5 and 50000 <= int(comb) <= 99999) or (
                                len(comb) == 6 and 100000 <= int(comb) <= 109999
                            ):
                                res.append(f"{comb}{nxt_suf or suffix}")
                                i += 3
                                continue
            res.append(tok)
            i += 1
        return "".join(res)

    c_merged = merge_split(c)
    c_merged = merge_split(c_merged)

    # 7. Bóc tách các mã PO (DMHxxxxx hoặc số 5-6 chữ số trong dải thực tế)
    found = []
    # Dạng 1: DMHxxxxx
    for m in re.finditer(r"(?i)DMH(\d{5,6})", c_merged):
        p = m.group(1)
        if (len(p) == 5 and 50000 <= int(p) <= 99999) or (len(p) == 6 and 100000 <= int(p) <= 109999):
            found.append(p)

    # Dạng 2: Số đứng độc lập
    for m in re.finditer(r"\b(\d{5,6})(?:-\d+)?\b", c_merged):
        p = m.group(1)
        if (len(p) == 5 and 50000 <= int(p) <= 99999) or (len(p) == 6 and 100000 <= int(p) <= 109999):
            start_pos = m.start()
            prefix_chunk = c_merged[max(0, start_pos - 5) : start_pos]
            if "UNC" not in prefix_chunk:
                found.append(p)

    # Khử trùng lặp và giữ nguyên thứ tự
    seen = set()
    return [x for x in found if not (x in seen or seen.add(x))]


def extract_dmh_candidates(desc: str) -> List[str]:
    """Alias cho clean_and_extract_dmhs để duy trì tính tương thích ngược."""
    return clean_and_extract_dmhs(desc)


def parse_statement(file_source) -> List[Dict[str, Any]]:
    """Đọc file Excel Sổ phụ kiêm phiếu báo nợ ngân hàng."""
    if isinstance(file_source, (str, bytes, io.BytesIO)):
        wb = openpyxl.load_workbook(file_source, data_only=True)
    else:
        wb = openpyxl.load_workbook(file_source, data_only=True)
    ws = wb.active

    rows = []
    # Tìm dòng tiêu đề chứa 'STT' và 'Ngày giao dịch'
    header_row = 11
    for r in range(1, 25):
        val = str(ws.cell(r, 1).value or "").strip().upper()
        if val == "STT":
            header_row = r
            break

    for r in range(header_row + 1, ws.max_row + 1):
        stt_val = ws.cell(r, 1).value
        if not stt_val or not str(stt_val).strip().isdigit():
            continue
        stt = int(stt_val)

        raw_date = str(ws.cell(r, 2).value or "").strip()
        trans_date = raw_date.split(" ")[0] if " " in raw_date else raw_date
        ref_no = str(ws.cell(r, 3).value or "").strip()
        payee = str(ws.cell(r, 4).value or "").strip()
        bank = str(ws.cell(r, 5).value or "").strip()
        desc = str(ws.cell(r, 6).value or "").strip()
        debit = float(ws.cell(r, 7).value or 0)
        credit = float(ws.cell(r, 8).value or 0)

        # Bỏ qua dòng trống ở đáy bảng nếu không có phát sinh tiền và người hưởng rỗng
        if debit == 0 and credit == 0 and not payee and not desc:
            continue

        ft_code = extract_ft_code(ref_no, desc)

        # Nhận diện chuyển tiền nội bộ với các biến thể có khoảng trắng linh hoạt
        is_internal = bool(
            re.search(
                r"CHUY\s*EN\s*KHOAN\s*NO\s*I\s*BO|CHUYỂN\s*KHOẢN\s*NỘI\s*BỘ",
                desc,
                re.I,
            )
        )

        # Nhận diện tạm ứng nội bộ
        is_advance = bool(re.search(r"tam\s*ung|tạm\s*ứng", desc, re.I))

        dmhs = [] if (is_internal or is_advance) else clean_and_extract_dmhs(desc)

        rows.append(
            {
                "stt": stt,
                "date": trans_date,
                "ref_no": ref_no,
                "ft_code": ft_code,
                "payee": payee,
                "bank": bank,
                "desc": desc,
                "debit": debit,
                "credit": credit,
                "is_internal": is_internal,
                "is_advance": is_advance,
                "dmh_list": dmhs,
            }
        )
    return rows


def choose_best_po(po_records: List[Dict[str, Any]], payee_str: str = "") -> Optional[Dict[str, Any]]:
    """Chọn bản ghi PO tốt nhất trong trường hợp Odoo có nhiều PO cùng tên.
    
    Quy tắc xếp hạng:
    1. Ưu tiên trạng thái có hiệu lực: 'purchase' (Đơn mua hàng) hoặc 'done' (+1000 điểm).
       Hạ thấp trạng thái 'cancel' (-1000 điểm) để không bị ghi đè.
    2. Ưu tiên PO đã được gắn hóa đơn Vendor Bill (+500 điểm).
    3. Ưu tiên PO có tên Nhà cung cấp khớp với tên Người thụ hưởng trên sao kê (+300 điểm).
    4. Ưu tiên ID mới hơn (PO được lập sau).
    """
    if not po_records:
        return None
    if len(po_records) == 1:
        return po_records[0]

    clean_payee = clean_text_for_match(payee_str)

    def score(p):
        s = 0
        state = p.get("state")
        if state in ("purchase", "done"):
            s += 1000
        elif state == "cancel":
            s -= 1000

        invs = p.get("invoice_ids", [])
        if invs:
            s += 500

        partner_info = p.get("partner_id")
        partner_name = clean_text_for_match(partner_info[1] if partner_info else "")
        if clean_payee and partner_name:
            # Kiểm tra xem có từ khóa chung nào dài từ 4 ký tự trở lên không
            for tok in partner_name.split():
                if len(tok) >= 4 and tok in clean_payee:
                    s += 300
                    break
        s += p.get("id", 0)
        return s

    return max(po_records, key=score)


def build_ft_invoice_mapping(rows: List[Dict[str, Any]], odoo_cfg) -> pd.DataFrame:
    """Truy vấn Odoo và MISA để tạo bảng mapping đầy đủ từ Mã FT sang Hóa đơn."""
    uid, call, _ = odoo_po.connect(
        odoo_cfg.url, odoo_cfg.db, odoo_cfg.user, odoo_cfg.key, odoo_cfg.insecure
    )

    # 1. Thu thập toàn bộ DMH
    all_dmhs = set()
    for r in rows:
        for d in r["dmh_list"]:
            all_dmhs.add(d)

    # 2. Batch query purchase.order và nhóm theo mã code để hỗ trợ khử trùng lặp
    dmh_list = list(all_dmhs)
    po_groups = {}  # clean_code -> list of PO objects
    batch_size = 100
    for i in range(0, len(dmh_list), batch_size):
        b = dmh_list[i : i + batch_size]
        b_names = [f"DMH{d}" for d in b] + b
        pos = call(
            "purchase.order",
            "search_read",
            [[("name", "in", b_names)]],
            fields=["id", "name", "state", "amount_total", "invoice_ids", "partner_id"],
        )
        for p in pos:
            clean_name = p["name"].replace("DMH", "")
            if clean_name not in po_groups:
                po_groups[clean_name] = []
            po_groups[clean_name].append(p)

    # 3. Thu thập invoice_ids từ các PO tốt nhất
    inv_ids_all = set()
    for r in rows:
        for d in r["dmh_list"]:
            p_list = po_groups.get(d, [])
            best_p = choose_best_po(p_list, r.get("payee", ""))
            if best_p:
                for inv_id in best_p.get("invoice_ids", []):
                    inv_ids_all.add(inv_id)

    # 4. Batch query account.move (Vendor Bills - chỉ lấy in_invoice, loại trừ in_refund hàng mua trả lại)
    move_map = {}
    inv_id_list = list(inv_ids_all)
    for i in range(0, len(inv_id_list), batch_size):
        b = inv_id_list[i : i + batch_size]
        mvs = call(
            "account.move",
            "search_read",
            [[("id", "in", b), ("move_type", "=", "in_invoice")]],
            fields=["id", "name", "invoice_date", "amount_total", "partner_id", "state", "move_type"],
        )
        for m in mvs:
            move_map[m["id"]] = m

    # 5. Batch query account.misa.incoming.tax.transaction (Hóa đơn điện tử MISA)
    # Gom nhóm theo matched_move_id và chấm điểm thông minh để chống ghi đè khi 1 Bill bị gán nhiều HĐ thuế
    tax_candidates = {}
    valid_move_ids = list(move_map.keys())
    for i in range(0, len(valid_move_ids), batch_size):
        b = valid_move_ids[i : i + batch_size]
        taxes = call(
            "account.misa.incoming.tax.transaction",
            "search_read",
            [[("matched_move_id", "in", b)]],
            fields=[
                "id",
                "name",
                "series",
                "invoice_no",
                "invoice_date",
                "seller_name",
                "seller_tax_code",
                "total_amount",
                "matched_move_id",
            ],
        )
        for t in taxes:
            mid = t["matched_move_id"][0] if t["matched_move_id"] else None
            if mid:
                if mid not in tax_candidates:
                    tax_candidates[mid] = []
                tax_candidates[mid].append(t)

    # Chọn hóa đơn thuế khớp chuẩn nhất với từng Vendor Bill (ưu tiên trùng tên NCC và số tiền)
    tax_move_map = {}
    for mid, t_list in tax_candidates.items():
        if len(t_list) == 1:
            tax_move_map[mid] = t_list[0]
            continue

        mv = move_map.get(mid)
        mv_partner = str(mv["partner_id"][1] if mv and mv.get("partner_id") else "").lower()
        mv_total = float(mv.get("amount_total") or 0.0) if mv else 0.0

        def _score_tax(t_rec):
            score = 0
            t_seller = str(t_rec.get("seller_name") or "").lower()
            t_total = float(t_rec.get("total_amount") or 0.0)
            if mv_partner and t_seller:
                words = [w for w in t_seller.split() if len(w) > 3]
                matches = sum(1 for w in words if w in mv_partner)
                score += matches * 15
            if mv_total > 0 and abs(t_total - mv_total) < 100:
                score += 50
            return score

        best_t = max(t_list, key=_score_tax)
        tax_move_map[mid] = best_t

    # 6. Khớp nối từng dòng phiếu báo nợ
    output = []
    for r in rows:
        stt = r["stt"]
        ft = r["ft_code"]
        debit = r["debit"]
        payee = r["payee"]

        if r.get("is_internal"):
            output.append(
                {
                    "STT": stt,
                    "Mã FT": ft,
                    "Ngày GD": r["date"],
                    "Số tiền chi (VND)": debit,
                    "Người hưởng": payee,
                    "Loại giao dịch": "Chuyển tiền nội bộ",
                    "Mã DMH": "",
                    "Tên nhà cung cấp": "",
                    "MST NCC": "",
                    "Ký hiệu HĐ": "",
                    "Số HĐ": "",
                    "Ngày HĐ": "",
                    "Tổng tiền HĐ (VND)": 0,
                    "Trạng thái đối chiếu": "Chuyển khoản nội bộ (Không cần HĐ)",
                    "Tên file HĐ chuẩn (Mã FT)": "",
                }
            )
            continue

        if r.get("is_advance"):
            output.append(
                {
                    "STT": stt,
                    "Mã FT": ft,
                    "Ngày GD": r["date"],
                    "Số tiền chi (VND)": debit,
                    "Người hưởng": payee,
                    "Loại giao dịch": "Tạm ứng nội bộ",
                    "Mã DMH": "",
                    "Tên nhà cung cấp": "",
                    "MST NCC": "",
                    "Ký hiệu HĐ": "",
                    "Số HĐ": "",
                    "Ngày HĐ": "",
                    "Tổng tiền HĐ (VND)": 0,
                    "Trạng thái đối chiếu": "Tạm ứng nội bộ / Chi khác (Không cần HĐ)",
                    "Tên file HĐ chuẩn (Mã FT)": "",
                }
            )
            continue

        if r.get("is_interest"):
            output.append(
                {
                    "STT": stt,
                    "Mã FT": ft,
                    "Ngày GD": r["date"],
                    "Số tiền chi (VND)": debit,
                    "Người hưởng": payee,
                    "Loại giao dịch": "Thu nợ lãi vay / Phí ngân hàng",
                    "Mã DMH": "",
                    "Tên nhà cung cấp": "Ngân hàng MSB",
                    "MST NCC": "",
                    "Ký hiệu HĐ": "",
                    "Số HĐ": "",
                    "Ngày HĐ": "",
                    "Tổng tiền HĐ (VND)": 0,
                    "Trạng thái đối chiếu": "Thu nợ lãi vay (Miễn trừ HĐ)",
                    "Tên file HĐ chuẩn (Mã FT)": "",
                }
            )
            continue

        dmhs = r["dmh_list"]
        if not dmhs:
            output.append(
                {
                    "STT": stt,
                    "Mã FT": ft,
                    "Ngày GD": r["date"],
                    "Số tiền chi (VND)": debit,
                    "Người hưởng": payee,
                    "Loại giao dịch": "Chi khác / Chưa rõ DMH",
                    "Mã DMH": "",
                    "Tên nhà cung cấp": "",
                    "MST NCC": "",
                    "Ký hiệu HĐ": "",
                    "Số HĐ": "",
                    "Ngày HĐ": "",
                    "Tổng tiền HĐ (VND)": 0,
                    "Trạng thái đối chiếu": "Chưa trích xuất được DMH",
                    "Tên file HĐ chuẩn (Mã FT)": f"{ft}.pdf" if ft else "",
                }
            )
            continue

        # Chọn PO tốt nhất cho từng mã DMH của giao dịch
        po_objs = []
        for d in dmhs:
            p_list = po_groups.get(d, [])
            best_p = choose_best_po(p_list, payee)
            if best_p:
                po_objs.append(best_p)

        if not po_objs:
            output.append(
                {
                    "STT": stt,
                    "Mã FT": ft,
                    "Ngày GD": r["date"],
                    "Số tiền chi (VND)": debit,
                    "Người hưởng": payee,
                    "Loại giao dịch": "Mua hàng",
                    "Mã DMH": ", ".join([f"DMH{d}" for d in dmhs]),
                    "Tên nhà cung cấp": "",
                    "MST NCC": "",
                    "Ký hiệu HĐ": "",
                    "Số HĐ": "",
                    "Ngày HĐ": "",
                    "Tổng tiền HĐ (VND)": 0,
                    "Trạng thái đối chiếu": "PO chưa nạp lên Odoo hoặc sai mã",
                    "Tên file HĐ chuẩn (Mã FT)": f"{ft}.pdf" if ft else "",
                }
            )
            continue

        inv_lines = []
        seen_moves = set()
        for po in po_objs:
            p_name = po["name"]
            p_partner = po["partner_id"][1] if po["partner_id"] else ""
            for inv_id in po.get("invoice_ids", []):
                if inv_id in seen_moves:
                    continue
                seen_moves.add(inv_id)
                mv = move_map.get(inv_id)
                if mv:
                    tx = tax_move_map.get(inv_id)
                    inv_lines.append(
                        {
                            "po": p_name,
                            "partner": p_partner,
                            "move": mv,
                            "tax": tx,
                        }
                    )

        # Gộp các Vendor Bill trên Odoo nếu cùng thuộc 1 tờ hóa đơn điện tử thực tế (cùng Ký hiệu & Số HĐ)
        if len(inv_lines) > 1:
            merged_invs = {}
            order = []
            for il in inv_lines:
                mv = il["move"]
                tx = il["tax"]
                if tx:
                    ser = clean_series(tx.get("series") or "")
                    num = str(tx.get("invoice_no") or "").strip().lstrip("0")
                elif mv:
                    parts = mv["name"].split("-")
                    ser = clean_series(parts[0] if len(parts) > 1 else "")
                    num = parts[-1].split("_")[0] if len(parts) > 1 else mv["name"]
                    num = num.strip().lstrip("0")
                else:
                    ser, num = "", ""

                key = (ser, num) if (ser and num) else id(il)
                if key not in merged_invs:
                    merged_invs[key] = {
                        "po_set": {il["po"]},
                        "partner": il["partner"],
                        "move": mv,
                        "tax": tx,
                        "total_amount": (tx.get("total_amount") if tx else mv.get("amount_total", 0.0)) or 0.0,
                    }
                    order.append(key)
                else:
                    m = merged_invs[key]
                    m["po_set"].add(il["po"])
                    if not m["tax"] and tx:
                        m["tax"] = tx
                        m["move"] = mv
                        m["total_amount"] = tx.get("total_amount") or m["total_amount"]
                    elif not m["tax"] and not tx:
                        m["total_amount"] += mv.get("amount_total", 0.0)

            inv_lines = [
                {
                    "po": ", ".join(sorted(list(merged_invs[k]["po_set"]))),
                    "partner": merged_invs[k]["partner"],
                    "move": merged_invs[k]["move"],
                    "tax": merged_invs[k]["tax"],
                    "total_amount": merged_invs[k]["total_amount"],
                }
                for k in order
            ]

        # Lọc thông minh khi PO có nhiều hóa đơn (nhiều đợt giao):
        # Nếu có đúng 1 hóa đơn khớp chính xác 100% với số tiền chi (debit),
        # thì giao dịch ngân hàng này chính là thanh toán đích danh cho hóa đơn đó!
        if len(inv_lines) > 1 and debit > 0:
            exact_matches = [
                il
                for il in inv_lines
                if abs(
                    (il.get("total_amount") or (il["tax"].get("total_amount") if il["tax"] else il["move"]["amount_total"]))
                    - debit
                )
                < 100
            ]
            if len(exact_matches) == 1:
                inv_lines = exact_matches
            elif len(exact_matches) > 1:
                # Nếu có nhiều HĐ cùng số tiền, ưu tiên HĐ có ngày xuất gần ngày giao dịch nhất
                try:
                    t_date = pd.to_datetime(r["date"], dayfirst=True)
                    exact_matches.sort(
                        key=lambda il: abs(
                            (
                                pd.to_datetime(
                                    il["tax"].get("invoice_date")
                                    if il["tax"]
                                    else il["move"]["invoice_date"]
                                )
                                - t_date
                            ).days
                        )
                    )
                    inv_lines = [exact_matches[0]]
                except Exception:
                    inv_lines = [exact_matches[0]]

        if not inv_lines:
            output.append(
                {
                    "STT": stt,
                    "Mã FT": ft,
                    "Ngày GD": r["date"],
                    "Số tiền chi (VND)": debit,
                    "Người hưởng": payee,
                    "Loại giao dịch": "Mua hàng",
                    "Mã DMH": ", ".join([p["name"] for p in po_objs]),
                    "Tên nhà cung cấp": (
                        po_objs[0]["partner_id"][1] if po_objs[0]["partner_id"] else ""
                    ),
                    "MST NCC": "",
                    "Ký hiệu HĐ": "",
                    "Số HĐ": "",
                    "Ngày HĐ": "",
                    "Tổng tiền HĐ (VND)": 0,
                    "Trạng thái đối chiếu": "Có PO nhưng chưa tạo hóa đơn mua hàng (Vendor Bill)",
                    "Tên file HĐ chuẩn (Mã FT)": f"{ft}.pdf" if ft else "",
                }
            )
        else:
            for idx, il in enumerate(inv_lines):
                mv = il["move"]
                tx = il["tax"]
                if tx:
                    series = tx.get("series") or ""
                    inv_no = tx.get("invoice_no") or ""
                    inv_date = str(tx.get("invoice_date") or "")[:10]
                    seller_name = tx.get("seller_name") or il["partner"]
                    seller_tax = tx.get("seller_tax_code") or ""
                    total_amt = il.get("total_amount") or (tx.get("total_amount") if tx else mv["amount_total"])
                    status_text = "Đã khớp hóa đơn"
                else:
                    parts = mv["name"].split("-")
                    series = parts[0] if len(parts) > 1 else ""
                    inv_no = parts[-1].split("_")[0] if len(parts) > 1 else mv["name"]
                    inv_date = str(mv.get("invoice_date") or "")[:10]
                    seller_name = il["partner"]
                    seller_tax = ""
                    total_amt = il.get("total_amount") or mv["amount_total"]
                    status_text = "Khớp hóa đơn nội bộ (Chờ tệp meInvoice)"

                suffix = f"_{idx+1}" if len(inv_lines) > 1 else ""
                file_name = f"{ft}{suffix}.pdf" if ft else f"STT{stt}_{series}_{inv_no}.pdf"

                output.append(
                    {
                        "STT": stt,
                        "Mã FT": ft,
                        "Ngày GD": r["date"],
                        "Số tiền chi (VND)": debit,
                        "Người hưởng": payee,
                        "Loại giao dịch": "Mua hàng",
                        "Mã DMH": il["po"],
                        "Tên nhà cung cấp": seller_name,
                        "MST NCC": seller_tax,
                        "Ký hiệu HĐ": series,
                        "Số HĐ": inv_no,
                        "Ngày HĐ": inv_date,
                        "Tổng tiền HĐ (VND)": total_amt,
                        "Trạng thái đối chiếu": status_text,
                        "Tên file HĐ chuẩn (Mã FT)": file_name,
                    }
                )

    return pd.DataFrame(output)


def clean_series(s: str) -> str:
    """Chuẩn hóa ký hiệu hóa đơn (bỏ tiền tố 1 hoặc 2, viết hoa, loại bỏ khoảng trắng)."""
    if not s:
        return ""
    return re.sub(r"^[12]", "", s.strip().upper())


def clean_mst(m: str) -> str:
    """Chuẩn hóa mã số thuế (chỉ giữ lại các chữ số)."""
    if not m:
        return ""
    return re.sub(r"[^0-9]", "", str(m).strip())


def match_and_rename_invoices(
    input_folder: str,
    output_folder: str,
    df_mapping: pd.DataFrame,
    mode: str = "copy",  # "copy" (nhân bản file gốc) hoặc "move" (di chuyển/cut)
) -> Dict[str, Any]:
    """Quét thư mục chứa PDF từ meInvoice (quét đệ quy cả các thư mục con phân loại theo ngày)
    và đổi tên file chuẩn theo Mã FT vào thư mục đích.
    
    Cơ chế:
    1. Nhận diện chính xác 1-1 theo chuẩn tên file meInvoice: <MST>_<Series>_<InvoiceNo>.pdf
    2. Chống ghi đè (Anti-overwrite): mỗi mã file đích [Mã FT].pdf chỉ được tạo 1 lần.
    3. Hỗ trợ 1 file gốc nhân bản cho nhiều FT (khi NCC xuất 1 HĐ tổng cho nhiều đợt thanh toán).
    4. Fallback đọc nội dung PDF chỉ bóc tách đúng vị trí Ký hiệu & Số HĐ ở tiêu đề, tránh tìm kiếm lỏng lẻo.
    """
    os.makedirs(output_folder, exist_ok=True)
    abs_out = os.path.abspath(output_folder)

    # Xây dựng bảng tra cứu: (Series_Clean, InvoiceNo_Clean) -> Danh sách các đích cần xuất
    lookup = {}
    for idx, row in df_mapping.iterrows():
        ser = clean_series(str(row.get("Ký hiệu HĐ") or ""))
        num = str(row.get("Số HĐ") or "").strip().lstrip("0")
        mst = clean_mst(str(row.get("MST NCC") or ""))
        target_name = str(row.get("Tên file HĐ chuẩn (Mã FT)") or "").strip()

        if not target_name or not num:
            continue

        key = (ser, num)
        if key not in lookup:
            lookup[key] = []
        lookup[key].append({
            "target": target_name,
            "mst": mst,
            "ft": str(row.get("Mã FT") or "").strip(),
        })

    # Quét đệ quy toàn bộ thư mục nguồn và các thư mục con theo ngày
    # Tự động loại trừ thư mục đích (nếu thư mục đích nằm bên trong thư mục nguồn)
    pdf_files_info = []
    if os.path.exists(input_folder):
        for root, dirs, files in os.walk(input_folder):
            if os.path.abspath(root).startswith(abs_out):
                continue
            for f in files:
                if f.lower().endswith(".pdf"):
                    pdf_files_info.append((os.path.join(root, f), f))

    resolved_targets = {}  # target_name -> source_file_name
    renamed_files = []
    unmatched_files = []

    for fpath, fname in pdf_files_info:
        clean_fname_no_ext = os.path.splitext(fname)[0]
        parts = clean_fname_no_ext.split("_")

        f_num = ""
        f_ser = ""
        f_mst = ""

        # Chuẩn hóa tên file tải từ meInvoice: <MST>_<Series>_<SốHĐ>.pdf hoặc <Series>_<SốHĐ>.pdf
        if len(parts) >= 2:
            f_num = parts[-1].lstrip("0")
            f_ser = clean_series(parts[-2])
            f_mst = clean_mst(parts[0]) if len(parts) >= 3 else ""

        matched_candidates = []
        key = (f_ser, f_num)
        if key in lookup:
            for cand in lookup[key]:
                # Nếu cả 2 bên đều có MST, kiểm tra MST để chống trùng số giữa các NCC khác nhau
                if cand["mst"] and f_mst and cand["mst"] != f_mst:
                    continue
                matched_candidates.append(cand)

        # Thử 2: Nếu tên file không theo định dạng chuẩn meInvoice (file scan tự do, tên tùy ý),
        # thì mới đọc tiêu đề trang 1 của PDF bằng pypdf
        if not matched_candidates and not (f_ser and f_num):
            try:
                reader = PdfReader(fpath)
                if reader.pages:
                    text = reader.pages[0].extract_text() or ""
                    # Bóc tách chính xác Ký hiệu và Số HĐ ở tiêu đề hóa đơn
                    m_ser = re.search(r"(?:Ký\s*hiệu|Series|Mẫu\s*số)\s*[:\.]\s*([12]?[A-Z0-9]+)", text, re.I)
                    m_no = re.search(r"(?:Số|Invoice\s*No|Số\s*HĐ)\s*[:\.]\s*0*(\d+)", text, re.I)
                    m_mst = re.search(r"(?:Mã\s*số\s*thuế|MST|Tax\s*code)\s*[:\.]\s*([0-9\-]+)", text, re.I)

                    pdf_ser = clean_series(m_ser.group(1)) if m_ser else ""
                    pdf_num = m_no.group(1).lstrip("0") if m_no else ""
                    pdf_mst = clean_mst(m_mst.group(1)) if m_mst else ""

                    pdf_key = (pdf_ser, pdf_num)
                    if pdf_key in lookup:
                        for cand in lookup[pdf_key]:
                            if cand["mst"] and pdf_mst and cand["mst"] != pdf_mst:
                                continue
                            matched_candidates.append(cand)
            except Exception:
                pass

        if matched_candidates:
            matched_any = False
            for cand in matched_candidates:
                t_name = cand["target"]
                # Chống ghi đè: Mỗi tên file đích chỉ được gán đúng 1 lần từ file khớp chuẩn nhất
                if t_name not in resolved_targets:
                    out_path = os.path.join(output_folder, t_name)
                    if mode == "move":
                        shutil.move(fpath, out_path)
                    else:
                        shutil.copy2(fpath, out_path)

                    resolved_targets[t_name] = fname
                    renamed_files.append({
                        "original": fname,
                        "renamed": t_name,
                        "source_path": fpath,
                    })
                    matched_any = True
            if not matched_any:
                unmatched_files.append(fname)
        else:
            unmatched_files.append(fname)

    return {
        "total_pdfs": len(pdf_files_info),
        "matched_count": len(resolved_targets),
        "renamed_files": renamed_files,
        "unmatched_files": unmatched_files,
        "output_folder": output_folder,
        "mode": mode,
    }


def analyze_transaction_status(
    rows: List[Dict[str, Any]],
    df_mapping: pd.DataFrame,
    output_folder: str = "",
) -> Dict[str, Any]:
    """Phân tích tình trạng hóa đơn ở cấp độ từng giao dịch (Lệnh chi ngân hàng)
    đối chiếu với thư mục file đã xuất, để phục vụ Dashboard và báo cáo các khoản cần bổ sung.
    """
    existing_output_pdfs = set()
    if output_folder and os.path.exists(output_folder):
        for root, _, files in os.walk(output_folder):
            for f in files:
                if f.lower().endswith(".pdf"):
                    existing_output_pdfs.add(f)

    completed_list = []
    partial_list = []
    missing_list = []
    internal_list = []

    for r in rows:
        stt = r["stt"]
        ft = r["ft_code"]
        debit = r["debit"]
        payee = r["payee"]
        desc = r["desc"]
        trans_date = r["date"]

        if r.get("is_internal") or r.get("is_advance") or r.get("is_interest"):
            tx_type = "Chuyển khoản nội bộ" if r.get("is_internal") else ("Thu nợ lãi vay" if r.get("is_interest") else "Tạm ứng nội bộ")
            internal_list.append({
                "STT": stt,
                "Mã FT": ft,
                "Ngày GD": trans_date,
                "Số tiền chi (VND)": debit,
                "Người hưởng": payee,
                "Loại": tx_type,
                "Ghi chú": "Miễn trừ (Không cần hóa đơn VAT mua hàng)",
            })
            continue

        sub_df = df_mapping[df_mapping["STT"] == stt]
        actual_ft_pdfs = find_ft_pdfs_on_disk(ft, existing_output_pdfs)

        if sub_df.empty:
            if actual_ft_pdfs:
                completed_list.append({
                    "STT": stt,
                    "Mã FT": ft,
                    "Ngày GD": trans_date,
                    "Số tiền chi (VND)": debit,
                    "Người hưởng": payee,
                    "Mã DMH": "",
                    "DMH còn thiếu": "",
                    "Số file HĐ": len(actual_ft_pdfs),
                    "Danh sách file": ", ".join(actual_ft_pdfs),
                })
            else:
                missing_list.append({
                    "STT": stt,
                    "Mã FT": ft,
                    "Ngày GD": trans_date,
                    "Số tiền chi (VND)": debit,
                    "Người hưởng": payee,
                    "Mã DMH": "",
                    "DMH còn thiếu": "",
                    "Tình trạng": "Chưa có file",
                    "Lý do & Hướng xử lý": "Chưa bóc tách được DMH hoặc PO chưa nạp Odoo",
                    "File HĐ kỳ vọng": f"{ft}.pdf" if ft else "",
                })
            continue

        expected_files = [
            str(x).strip()
            for x in sub_df["Tên file HĐ chuẩn (Mã FT)"].tolist()
            if str(x).strip()
        ]
        found_files = [f for f in expected_files if f in existing_output_pdfs]
        dmh_str = ", ".join(
            sorted(list(set(str(d).strip() for d in sub_df["Mã DMH"].dropna() if str(d).strip())))
        )
        statuses = sub_df["Trạng thái đối chiếu"].tolist()
        has_real_invoice = any(
            "Đã khớp hóa đơn" in s or "Khớp hóa đơn nội bộ" in s for s in statuses
        )

        # Phân rã chi tiết từng dòng hóa đơn trong sub_df để xác định chính xác DMH/HĐ nào đã có, DMH/HĐ nào còn thiếu
        found_sub_items = []
        missing_sub_items = []
        for _, r_sub in sub_df.iterrows():
            f_name = str(r_sub.get("Tên file HĐ chuẩn (Mã FT)") or "").strip()
            d_code = str(r_sub.get("Mã DMH") or "").strip()
            ser = str(r_sub.get("Ký hiệu HĐ") or "").strip()
            no = str(r_sub.get("Số HĐ") or "").strip()
            ncc = str(r_sub.get("Tên nhà cung cấp") or "").strip()
            amt = r_sub.get("Tổng tiền HĐ (VND)")
            try:
                amt_val = float(amt) if pd.notnull(amt) else 0.0
            except (ValueError, TypeError):
                amt_val = 0.0

            clean_ncc = re.sub(r"^\[NCC\d+\]\s*", "", ncc).strip()
            inv_lbl = f"HĐ {ser}-{no}" if (ser and no) else (f"HĐ {ser or no}" if (ser or no) else "")
            desc_parts = [p for p in [d_code, inv_lbl, clean_ncc[:28]] if p]
            if amt_val > 0:
                desc_parts.append(f"{amt_val:,.0f} đ")
            item_desc = " - ".join(desc_parts) if desc_parts else (f_name or "Hóa đơn")
            if f_name:
                item_desc += f" [{f_name}]"

            sub_item_info = {
                "dmh": d_code,
                "series": ser,
                "inv_no": no,
                "ncc": ncc,
                "amount": amt_val,
                "filename": f_name,
                "desc": item_desc,
            }

            if f_name and f_name in existing_output_pdfs:
                found_sub_items.append(sub_item_info)
            else:
                missing_sub_items.append(sub_item_info)

        missing_dmhs = sorted(list(set(m["dmh"] for m in missing_sub_items if m["dmh"])))
        missing_dmh_str = ", ".join(missing_dmhs)

        if has_real_invoice and len(expected_files) > 0 and len(found_files) == len(expected_files):
            completed_list.append({
                "STT": stt,
                "Mã FT": ft,
                "Ngày GD": trans_date,
                "Số tiền chi (VND)": debit,
                "Người hưởng": payee,
                "Mã DMH": dmh_str,
                "DMH còn thiếu": "",
                "Số file HĐ": len(found_files),
                "Danh sách file": ", ".join(found_files),
            })
        elif has_real_invoice and len(found_files) > 0:
            missing_files = [f for f in expected_files if f not in found_files]
            miss_details_str = " | ".join(m["desc"] for m in missing_sub_items)
            reason_str = (
                f"Mới có {len(found_files)}/{len(expected_files)} HĐ. CÒN THIẾU: {miss_details_str}"
                if miss_details_str
                else "Đơn hàng nhiều đợt, còn thiếu HĐ gối đầu tháng khác"
            )
            partial_list.append({
                "STT": stt,
                "Mã FT": ft,
                "Ngày GD": trans_date,
                "Số tiền chi (VND)": debit,
                "Người hưởng": payee,
                "Mã DMH": dmh_str,
                "DMH còn thiếu": missing_dmh_str,
                "Tình trạng": f"Mới có {len(found_files)}/{len(expected_files)} HĐ",
                "Lý do & Hướng xử lý": reason_str,
                "File HĐ kỳ vọng": ", ".join(missing_files),
            })
        elif actual_ft_pdfs:
            # Người dùng đã tự bổ sung trực tiếp file <Mã_FT>.pdf vào thư mục xuất (kể cả khi Odoo chưa tạo Bill)
            completed_list.append({
                "STT": stt,
                "Mã FT": ft,
                "Ngày GD": trans_date,
                "Số tiền chi (VND)": debit,
                "Người hưởng": payee,
                "Mã DMH": dmh_str,
                "DMH còn thiếu": "",
                "Số file HĐ": len(actual_ft_pdfs),
                "Danh sách file": ", ".join(actual_ft_pdfs),
            })
        else:
            if any("chưa tạo hóa đơn mua hàng" in s for s in statuses):
                reason = "Đã có PO nhưng chưa tạo Bill trên Odoo -> Cần tạo Vendor Bill"
            elif any("Chờ tệp meInvoice" in s for s in statuses):
                reason = "HĐ nội bộ Odoo -> Chờ đồng bộ tệp meInvoice"
            else:
                dates = sub_df["Ngày HĐ"].dropna().tolist()
                tx_ym = ""
                try:
                    dt_tx = pd.to_datetime(trans_date, dayfirst=True)
                    if not pd.isna(dt_tx):
                        tx_ym = dt_tx.strftime("%Y-%m")
                except Exception:
                    pass
                other_dates = [d for d in dates if tx_ym and str(d)[:7] not in (tx_ym, "")]
                if other_dates:
                    reason = f"HĐ xuất ở tháng khác ({other_dates[0][:7]}) -> Cần tải meInvoice tháng tương ứng"
                elif len(expected_files) > 1 and missing_sub_items:
                    miss_details_str = " | ".join(m["desc"] for m in missing_sub_items)
                    reason = f"Chưa có file nào ({len(expected_files)} HĐ): {miss_details_str}"
                else:
                    reason = "Chưa có file trong thư mục tải về"

            missing_list.append({
                "STT": stt,
                "Mã FT": ft,
                "Ngày GD": trans_date,
                "Số tiền chi (VND)": debit,
                "Người hưởng": payee,
                "Mã DMH": dmh_str,
                "DMH còn thiếu": missing_dmh_str or dmh_str,
                "Tình trạng": "Chưa có file",
                "Lý do & Hướng xử lý": reason,
                "File HĐ kỳ vọng": ", ".join(expected_files),
            })

    # Gộp danh sách cần bổ sung gồm cả missing_list và partial_list
    need_attention_list = missing_list + partial_list
    need_attention_list.sort(key=lambda x: x["STT"])

    total_count = len(rows)
    internal_count = len(internal_list)
    required_count = max(0, total_count - internal_count)
    completed_count = len(completed_list)
    partial_count = len(partial_list)
    missing_count = len(missing_list)
    need_attention_count = len(need_attention_list)

    completed_pct = round((completed_count / required_count) * 100, 1) if required_count > 0 else 0.0
    need_attention_pct = round((need_attention_count / required_count) * 100, 1) if required_count > 0 else 0.0

    completed_files_count = sum(t.get("Số file HĐ", 0) for t in completed_list)

    return {
        "summary": {
            "total_tx": total_count,
            "internal_tx": internal_count,
            "required_tx": required_count,
            "completed_tx": completed_count,
            "partial_tx": partial_count,
            "missing_tx": missing_count,
            "need_attention_tx": need_attention_count,
            "completed_pct": completed_pct,
            "need_attention_pct": need_attention_pct,
            "total_output_files": len(existing_output_pdfs),
            "completed_files": completed_files_count,
        },
        "df_completed": pd.DataFrame(completed_list),
        "df_missing": pd.DataFrame(missing_list),
        "df_partial": pd.DataFrame(partial_list),
        "df_need_attention": pd.DataFrame(need_attention_list),
        "df_internal": pd.DataFrame(internal_list),
    }


def check_invoices_availability_on_nas(
    input_folder: str,
    df_mapping: pd.DataFrame,
) -> Dict[str, Any]:
    """Quét siêu tốc thư mục ổ chia sẻ IT (NAS) để kiểm tra số lượng hóa đơn đã có sẵn
    so với danh sách đơn mua hàng / hóa đơn cần trên sổ phụ ngân hàng.
    """
    if not input_folder or not os.path.exists(input_folder) or df_mapping is None or df_mapping.empty:
        return {
            "total_invoices_needed": 0,
            "found_count": 0,
            "missing_count": 0,
            "found_pct": 0.0,
            "available_keys": set(),
            "total_nas_pdfs": 0,
            "df_missing_invoices": pd.DataFrame(),
        }

    # 1. Quét và lập chỉ mục nhanh danh sách PDF trên NAS (~0.16s cho >3000 files)
    nas_index = {}
    total_nas_pdfs = 0
    for root, _, files in os.walk(input_folder):
        for f in files:
            if f.lower().endswith(".pdf"):
                total_nas_pdfs += 1
                clean = os.path.splitext(f)[0]
                parts = clean.split("_")
                f_num = ""
                f_ser = ""
                f_mst = ""
                for i in range(len(parts) - 1):
                    p_ser = parts[i]
                    p_num = parts[i + 1]
                    if re.match(r"^[12]?[A-Z0-9]{5,7}$", p_ser, re.I) and re.match(r"^\d+$", p_num):
                        f_ser = clean_series(p_ser)
                        f_num = p_num.lstrip("0")
                        f_mst = clean_mst(parts[0]) if (i >= 1 and re.match(r"^\d{10,14}$", parts[0])) else ""
                        break
                if not f_num and len(parts) >= 2 and re.match(r"^\d+$", parts[-1]):
                    f_num = parts[-1].lstrip("0")
                    f_ser = clean_series(parts[-2])
                    f_mst = clean_mst(parts[0]) if len(parts) >= 3 else ""

                if f_ser and f_num:
                    nas_index[(f_ser, f_num)] = os.path.join(root, f)
                    if f_mst:
                        nas_index[(f_mst, f_ser, f_num)] = os.path.join(root, f)

    # 2. Kiểm tra từng hóa đơn cần trong df_mapping
    needed_targets = set()
    found_targets = set()
    missing_rows = []

    for _, row in df_mapping.iterrows():
        ser = clean_series(str(row.get("Ký hiệu HĐ") or ""))
        num = str(row.get("Số HĐ") or "").strip().lstrip("0")
        mst = clean_mst(str(row.get("MST NCC") or row.get("MST") or ""))
        target_name = str(row.get("Tên file HĐ chuẩn (Mã FT)") or row.get("Tên file PDF hóa đơn") or "").strip()
        ft_code = str(row.get("Mã FT") or row.get("Mã giao dịch (Mã FT)") or "").strip()

        if not target_name or not num or not ser:
            continue

        key = (ser, num)
        key_mst = (mst, ser, num) if mst else None
        needed_targets.add(target_name)

        if (key_mst and key_mst in nas_index) or (key in nas_index):
            found_targets.add(target_name)
        else:
            missing_rows.append(row.to_dict())

    total_needed = len(needed_targets)
    found_cnt = len(found_targets)
    missing_cnt = max(0, total_needed - found_cnt)
    pct = round((found_cnt / total_needed) * 100, 1) if total_needed > 0 else 0.0

    return {
        "total_invoices_needed": total_needed,
        "found_count": found_cnt,
        "missing_count": missing_cnt,
        "found_pct": pct,
        "available_keys": found_targets,
        "total_nas_pdfs": total_nas_pdfs,
        "df_missing_invoices": pd.DataFrame(missing_rows),
    }
