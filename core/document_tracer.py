# -*- coding: utf-8 -*-
"""Module lõi truy vết giao dịch & liên kết chứng từ 360° (Document Tracer).

Chức năng:
1. Tiếp nhận mọi định dạng tra cứu:
   - Mã FT / Mã GD ngân hàng (vd: FT26304600730332)
   - Mã PO / Đơn mua hàng (vd: DMH92827, PO91067)
   - Số hóa đơn điện tử / Ký hiệu hóa đơn (vd: 3009, C26TYY-3009, 1C26TAA-00006711)
   - Mã số thuế (MST) hoặc Tên đối tác (vd: 0107469877, STECH, MCNEX, NCC3993)
   - Từ khóa thiết bị / model sản phẩm (vd: DW-40L262, DW40L262)
2. Tự động bóc tách và liên kết đa chiều (Multi-Hop 360° Tracing):
   - Giao dịch ngân hàng (account.misa.bank.transaction)
   - Thông tin đối tác pháp nhân, MST, STK ngân hàng (res.partner & res.partner.bank)
   - Đơn mua hàng (purchase.order) & ghi chú của team mua hàng (notes)
   - Hóa đơn điện tử đầu vào/đầu ra (account.move)
   - File PDF hóa đơn gốc lưu trữ tại máy (Hóa đơn đầu vào/...)
   - Chứng từ thanh toán & tạm ứng cọc liên quan (account.payment)
   - Tự động tính toán bù trừ dòng tiền (Tiền cọc - Hóa đơn dịch vụ = Tiền hoàn về).
3. Hỗ trợ toàn diện 2 luồng:
   - Luồng Nhà cung cấp hoàn tiền / trả cọc / hủy đơn / trả tiền thừa
   - Luồng Khách hàng thanh toán / trả nợ / thanh toán theo hóa đơn (truy vết ngược HĐ)
"""

import os
import re
import ssl
import sys
import xmlrpc.client
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

from core import runner, secrets_store
from core.partner_classifier import (
    ABBR_MAP,
    load_invoice_directory,
    load_partner_directory,
    norm_partner_name,
    strip_accents,
    strip_entity_prefix,
)

# Thư mục lưu trữ hóa đơn điện tử PDF cục bộ & Ổ chia sẻ IT (NAS)
LOCAL_INVOICE_DIRS = [
    Path(r"\\10.10.100.17\ACC_INV\BLIEN\incoming"),
    Path(r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC"),
    Path(r"D:\WEB_PORTAL\Hóa đơn đầu vào"),
]

# Cache danh sách file PDF hóa đơn trong bộ nhớ để tìm kiếm siêu tốc
_PDF_INDEX: Optional[List[Tuple[str, str]]] = None
_PDF_INDEX_TIME: float = 0.0


def _get_pdf_index() -> List[Tuple[str, str]]:
    global _PDF_INDEX, _PDF_INDEX_TIME
    now = datetime.now().timestamp()
    if _PDF_INDEX is not None and (now - _PDF_INDEX_TIME < 180):
        return _PDF_INDEX

    index = []
    seen_dirs = set()
    for base_dir in LOCAL_INVOICE_DIRS:
        try:
            resolved = base_dir.resolve()
            if resolved in seen_dirs or not resolved.exists():
                continue
            seen_dirs.add(resolved)
            for root, _, files in os.walk(resolved):
                for f in files:
                    if f.lower().endswith(".pdf"):
                        index.append((f, os.path.join(root, f)))
        except Exception:
            pass

    _PDF_INDEX = index
    _PDF_INDEX_TIME = now
    return _PDF_INDEX


def get_xmlrpc_connection(cfg: Optional[runner.OdooCfg] = None):
    """Khởi tạo kết nối XML-RPC tới Odoo."""
    if not cfg:
        settings, key = secrets_store.load()
        cfg = runner.OdooCfg(
            url=settings.get("url", "https://erp.vietmro.com"),
            db=settings.get("db", "vmoerp_prod"),
            user=settings.get("user", ""),
            key=key,
            insecure=bool(settings.get("insecure", False))
        )
    if not cfg.complete:
        return None, None, None, None, "Chưa có thông tin kết nối Odoo hoặc chưa đăng nhập."

    ctx = ssl._create_unverified_context() if cfg.insecure else None
    kw = {"allow_none": True}
    if ctx and cfg.url.startswith("https"):
        kw["context"] = ctx

    try:
        common = xmlrpc.client.ServerProxy(f"{cfg.url}/xmlrpc/2/common", **kw)
        uid = common.authenticate(cfg.db, cfg.user, cfg.key, {})
        if not uid:
            return None, None, None, None, "Đăng nhập Odoo thất bại: kiểm tra user và API key."
        models = xmlrpc.client.ServerProxy(f"{cfg.url}/xmlrpc/2/object", **kw)
        return cfg.db, uid, cfg.key, models, ""
    except Exception as e:
        return None, None, None, None, f"Lỗi kết nối Odoo: {e}"


def extract_invoice_number(inv_name: str) -> Tuple[str, str]:
    """Bóc tách số hóa đơn dạng số nguyên và dạng 8 chữ số từ chuỗi tên hóa đơn Odoo.
    
    Ví dụ: 'C26TYY-3009_8B3C230B' -> ('3009', '00003009')
           '1C26TAA-00006711' -> ('6711', '00006711')
    """
    if not inv_name:
        return "", ""
    s = str(inv_name).strip()
    m = re.search(r"[-_](\d{1,8})(?:_[A-Za-z0-9]+)?$", s)
    if m:
        num_str = m.group(1).lstrip("0") or "0"
        return num_str, num_str.zfill(8)

    nums = re.findall(r"\b\d{4,8}\b", s)
    if nums:
        num_str = nums[-1].lstrip("0") or "0"
        return num_str, num_str.zfill(8)

    clean_digits = re.sub(r"\D", "", s)
    if clean_digits:
        num_str = clean_digits[-8:].lstrip("0") or "0"
        return num_str, num_str.zfill(8)

    return "", ""


def find_local_invoice_pdf(inv_no: str, vat: str = "") -> Optional[str]:
    """Tìm file PDF hóa đơn điện tử trong kho lưu trữ cục bộ (tra cứu in-memory index 2 pass: ưu tiên khớp MST)."""
    if not inv_no:
        return None

    clean_no, padded_no = extract_invoice_number(inv_no)
    clean_vat = re.sub(r"\D", "", str(vat)) if vat else ""
    pdf_list = _get_pdf_index()

    # Pass 1: Ưu tiên tìm file chứa cả MST và số hóa đơn
    if clean_vat:
        for file, full_path in pdf_list:
            if clean_vat in file:
                if padded_no and (f"_{padded_no}" in file or f"-{padded_no}" in file):
                    return full_path
                if clean_no and (f"_{clean_no}." in file or f"_{clean_no}_" in file):
                    return full_path

    # Pass 2: Khớp theo 8 chữ số hóa đơn nếu chưa tìm thấy theo MST
    for file, full_path in pdf_list:
        file_lower = file.lower()
        if padded_no and (f"_{padded_no}" in file or f"{padded_no}.pdf" in file_lower):
            return full_path
        if clean_no and (f"_{clean_no}." in file or f"-{clean_no}." in file):
            return full_path

    return None


def clean_html_notes(html_text: str) -> str:
    """Loại bỏ thẻ HTML để hiển thị ghi chú PO sạch sẽ."""
    if not html_text or str(html_text).strip() in ("False", "None"):
        return ""
    text = re.sub(r"<[^>]+>", " ", str(html_text))
    text = re.sub(r"\s+", " ", text).strip()
    return text


def trace_document(query: str, cfg: Optional[runner.OdooCfg] = None) -> Dict[str, Any]:
    """Hàm chính: Truy vết 360° hồ sơ chứng từ từ bất kỳ chuỗi tìm kiếm nào.

    Trả về dictionary cấu trúc chi tiết:
    - ok: True/False
    - query: chuỗi tìm kiếm
    - message: thông báo
    - tx: thông tin giao dịch ngân hàng
    - partner: thông tin đối tác Odoo
    - flow_type: 'ncc_refund' | 'customer_pay' | 'vendor_pay' | 'other'
    - flow_label: Nhãn tiếng Việt
    - pos: danh sách đơn mua hàng liên quan
    - invoices: danh sách hóa đơn (bill / out_invoice) liên quan
    - payments: danh sách chứng từ thanh toán / UNC / NTTK liên quan
    - math: tính toán bù trừ cọc / công nợ (nếu có)
    - action_note: khuyến nghị hạch toán kế toán
    """
    raw_query = str(query or "").strip()
    if not raw_query:
        return {"ok": False, "message": "Vui lòng nhập từ khóa tra cứu (mã FT, DMH, số HĐ, MST...)"}

    db, uid, key, models, err = get_xmlrpc_connection(cfg)
    if err:
        return {"ok": False, "message": err}

    res: Dict[str, Any] = {
        "ok": True,
        "query": raw_query,
        "tx": None,
        "partner": None,
        "flow_type": "other",
        "flow_label": "Giao dịch ngân hàng",
        "pos": [],
        "invoices": [],
        "payments": [],
        "math": None,
        "action_note": "",
    }

    # =========================================================================
    # BƯỚC 1: TÌM GIAO DỊCH NGÂN HÀNG (account.misa.bank.transaction)
    # =========================================================================
    tx_records = []
    # 1.1 Tìm chính xác theo mã giao dịch
    try:
        tx_records = models.execute_kw(db, uid, key, "account.misa.bank.transaction", "search_read", [
            [("trans_serial", "=", raw_query)]
        ], {"fields": [
            "id", "trans_serial", "trans_time", "bank_account_desc", "dc_sign",
            "debit_amount", "credit_amount", "pre_balance_amount", "remark",
            "beneficiary_acct_name", "beneficiary_acct_no", "beneficiary_acct_bank",
            "matched_payment_ref", "matched_partner_id", "flow_category"
        ], "limit": 5})
    except Exception:
        pass

    # 1.2 Nếu chưa thấy, thử tìm theo diễn giải hoặc STK đối tác
    if not tx_records and len(raw_query) >= 4:
        try:
            tx_records = models.execute_kw(db, uid, key, "account.misa.bank.transaction", "search_read", [
                ["|", ("remark", "ilike", raw_query), ("beneficiary_acct_no", "=", raw_query)]
            ], {"fields": [
                "id", "trans_serial", "trans_time", "bank_account_desc", "dc_sign",
                "debit_amount", "credit_amount", "pre_balance_amount", "remark",
                "beneficiary_acct_name", "beneficiary_acct_no", "beneficiary_acct_bank",
                "matched_payment_ref", "matched_partner_id", "flow_category"
            ], "limit": 5, "order": "id desc"})
        except Exception:
            pass

    tx = tx_records[0] if tx_records else None
    if tx:
        tx_time_str = str(tx.get("trans_time", ""))
        try:
            tx_dt = datetime.fromisoformat(tx_time_str) + timedelta(hours=7)
            tx["trans_time_vn"] = tx_dt.strftime("%d/%m/%Y %H:%M:%S")
            tx["trans_date_vn"] = tx_dt.strftime("%Y-%m-%d")
        except Exception:
            tx["trans_time_vn"] = tx_time_str
            tx["trans_date_vn"] = tx_time_str[:10] if len(tx_time_str) >= 10 else ""
        res["tx"] = tx

    rem_text = str(tx.get("remark", "") if tx else raw_query).upper()

    # =========================================================================
    # BƯỚC 2: TRUY VẾT PO / MODEL CODE ĐỂ ĐỊNH VỊ ĐỐI TÁC CHÍNH XÁC
    # =========================================================================
    partner_id = None
    partner_data = None
    po_ids_found = set()
    pos_result = []

    # 2.1 Bóc tách mã DMH... từ query hoặc remark
    dmh_codes = set(re.findall(r"\b(DMH\d+|PO\d+)\b", raw_query.upper() + " " + rem_text))
    if dmh_codes:
        try:
            direct_pos = models.execute_kw(db, uid, key, "purchase.order", "search_read", [
                [("name", "in", list(dmh_codes))]
            ], {"fields": ["id", "name", "date_order", "amount_total", "partner_ref", "partner_id", "notes", "order_line", "invoice_ids", "state"]})
            for p in direct_pos:
                po_ids_found.add(p["id"])
                pos_result.append(p)
                if not partner_id and p.get("partner_id"):
                    partner_id = p["partner_id"][0]
        except Exception:
            pass

    # 2.2 Bóc tách mã Model / thiết bị từ remark (vd: DW40L262 -> DW-40L262)
    model_tokens = re.findall(r"\b[A-Za-z]{2,}[0-9]{2,}[A-Za-z0-9]*\b", rem_text)
    for mt in model_tokens:
        if mt.startswith(("FT2", "UNC", "NTTK", "TECHCOM", "VIETCOM", "020097", "BATCH")):
            continue
        cand_variants = [mt]
        mt_hyphen = re.sub(r"^([A-Za-z]+)(\d)", r"\1-\2", mt)
        if mt_hyphen != mt:
            cand_variants.append(mt_hyphen)

        for cv in cand_variants:
            try:
                matching_lines = models.execute_kw(db, uid, key, "purchase.order.line", "search_read", [
                    [("name", "ilike", cv)]
                ], {"fields": ["order_id", "name", "price_subtotal"], "limit": 3})
                for ml in matching_lines:
                    if ml.get("order_id"):
                        po_id = ml["order_id"][0]
                        if po_id not in po_ids_found:
                            po_ids_found.add(po_id)
                            po_rec = models.execute_kw(db, uid, key, "purchase.order", "read", [
                                [po_id]
                            ], {"fields": ["id", "name", "date_order", "amount_total", "partner_ref", "partner_id", "notes", "order_line", "invoice_ids", "state"]})
                            if po_rec:
                                pos_result.append(po_rec[0])
                                if not partner_id and po_rec[0].get("partner_id"):
                                    partner_id = po_rec[0]["partner_id"][0]
            except Exception:
                pass

    # =========================================================================
    # BƯỚC 3: TÌM HÓA ĐƠN TRỰC TIẾP TỪ QUERY (NẾU QUERY LÀ SỐ HÓA ĐƠN / KÝ HIỆU)
    # =========================================================================
    invoices_result = []
    inv_ids_found = set()

    if not partner_id and not pos_result and (len(raw_query) >= 3):
        # Thử tra cứu account.move với name ilike query
        try:
            direct_invs = models.execute_kw(db, uid, key, "account.move", "search_read", [
                [("move_type", "in", ["out_invoice", "in_invoice"]), ("name", "ilike", raw_query)]
            ], {"fields": ["id", "name", "ref", "partner_id", "amount_total", "amount_untaxed", "date", "invoice_line_ids", "payment_state", "state", "move_type"], "limit": 5, "order": "id desc"})
            for inv in direct_invs:
                inv_ids_found.add(inv["id"])
                invoices_result.append(inv)
                if not partner_id and inv.get("partner_id"):
                    partner_id = inv["partner_id"][0]
        except Exception:
            pass

    # =========================================================================
    # BƯỚC 4: NHẬN DIỆN ĐỐI TÁC (res.partner & res.partner.bank & partner_map)
    # =========================================================================
    if not partner_id and tx:
        if tx.get("matched_partner_id"):
            partner_id = tx["matched_partner_id"][0]

        # 4.1 Khớp qua số tài khoản ngân hàng từ danh bạ đệm
        if not partner_id and tx.get("beneficiary_acct_no"):
            acc_clean = re.sub(r"\D", "", str(tx["beneficiary_acct_no"]))
            p_dir = load_partner_directory()
            b_map = p_dir.get("bank_map", {})
            if acc_clean in b_map:
                partner_id = b_map[acc_clean].get("partner_id")

        # 4.2 Khớp qua tên đối tác ngân hàng mở rộng từ viết tắt (<1ms O(1))
        if not partner_id and tx.get("beneficiary_acct_name"):
            norm_bank_name = norm_partner_name(tx["beneficiary_acct_name"])
            p_dir = load_partner_directory()
            nmap = p_dir.get("norm_name_map", {})
            if norm_bank_name in nmap:
                partner_id = int(nmap[norm_bank_name].get("pid") or 0)
            else:
                core_p = strip_entity_prefix(norm_bank_name) if "strip_entity_prefix" in globals() else ""
                cmap = p_dir.get("core_name_map", {})
                if core_p and core_p in cmap:
                    partner_id = int(cmap[core_p].get("pid") or 0)
                else:
                    pmap = p_dir.get("partner_map", {})
                    for pid_str, p in pmap.items():
                        if norm_partner_name(p.get("name", "")) == norm_bank_name:
                            partner_id = int(pid_str)
                            break

        # 4.3 Khớp thương hiệu trong remark (vd STECH) với ranh giới từ nguyên vẹn \b
        if not partner_id:
            brand_tokens = [w for w in re.findall(r"[A-Z0-9]{3,}", rem_text)
                            if w not in ("CHO", "CTY", "TIEN", "CONG", "BACH", "LIEN", "TECHCOMBANK", "TRA", "LAI", "COC", "TRU", "PHI", "THUE")]
            for bt in brand_tokens[:3]:
                try:
                    cands = models.execute_kw(db, uid, key, "res.partner", "search_read", [
                        [("name", "ilike", bt)]
                    ], {"fields": ["id", "name", "ref", "vat", "supplier_rank", "customer_rank"], "limit": 10})
                    for c in cands:
                        if re.search(r"\b" + re.escape(bt) + r"\b", c["name"], re.I) or (c.get("ref") and bt in c["ref"].upper()):
                            partner_id = c["id"]
                            partner_data = c
                            break
                    if partner_id:
                        break
                except Exception:
                    pass

    # 4.4 Nếu tra cứu trực tiếp theo query (MST, Tên đối tác...)
    if not partner_id:
        try:
            p_cands = models.execute_kw(db, uid, key, "res.partner", "search_read", [
                "|", "|", ("name", "ilike", raw_query), ("ref", "ilike", raw_query), ("vat", "=", raw_query)
            ], {"fields": ["id", "name", "ref", "vat", "supplier_rank", "customer_rank"], "limit": 1})
            if p_cands:
                partner_id = p_cands[0]["id"]
                partner_data = p_cands[0]
        except Exception:
            pass

    # Lấy thông tin chi tiết của đối tác
    if partner_id and not partner_data:
        try:
            p_info = models.execute_kw(db, uid, key, "res.partner", "read", [
                [partner_id]
            ], {"fields": ["id", "name", "ref", "vat", "supplier_rank", "customer_rank", "bank_ids"]})
            if p_info:
                partner_data = p_info[0]
        except Exception:
            pass

    if partner_data:
        bank_list = []
        if partner_data.get("bank_ids"):
            try:
                b_records = models.execute_kw(db, uid, key, "res.partner.bank", "read", [
                    partner_data["bank_ids"]
                ], {"fields": ["acc_number", "bank_name"]})
                bank_list = [f"{b['acc_number']}" + (f" ({b['bank_name']})" if b.get("bank_name") else "") for b in b_records if b.get("acc_number")]
            except Exception:
                pass
        partner_data["bank_display"] = ", ".join(bank_list) if bank_list else "Chưa lưu STK trên Odoo"
        res["partner"] = partner_data

    # =========================================================================
    # BƯỚC 5: PHÂN LOẠI LUỒNG NGHIỆP VỤ (FLOW TYPE)
    # =========================================================================
    is_credit = False
    amount_tx = 0.0
    if tx:
        is_credit = (tx.get("dc_sign") == "C") or (float(tx.get("credit_amount") or 0.0) > 0)
        amount_tx = float(tx.get("credit_amount") or tx.get("debit_amount") or 0.0)

    if is_credit:
        has_refund_kw = any(k in rem_text for k in ("TRA LAI", "TRẢ LẠI", "HOAN TIEN", "HOÀN TIỀN", "TIEN COC", "TIỀN CỌC", "BACK TIEN", "HUY DON", "HỦY ĐƠN", "TRU DI PHI"))
        is_supplier = partner_data and partner_data.get("supplier_rank", 0) > partner_data.get("customer_rank", 0)
        if has_refund_kw or is_supplier:
            res["flow_type"] = "ncc_refund"
            res["flow_label"] = "🟢 Nhà cung cấp hoàn tiền / Trả lại cọc"
        else:
            res["flow_type"] = "customer_pay"
            res["flow_label"] = "🔵 Khách hàng thanh toán"
    elif tx:
        res["flow_type"] = "vendor_pay"
        res["flow_label"] = "🟣 Chi thanh toán mua hàng / Chi phí"
    else:
        # Nếu không có tx ban đầu, dựa vào move_type hoặc rank
        if invoices_result and invoices_result[0].get("move_type") == "out_invoice":
            res["flow_type"] = "customer_pay"
            res["flow_label"] = "🔵 Khách hàng thanh toán"
        elif partner_data and partner_data.get("supplier_rank", 0) > partner_data.get("customer_rank", 0):
            res["flow_type"] = "ncc_refund"
            res["flow_label"] = "🟢 Nhà cung cấp"
        elif partner_data:
            res["flow_type"] = "customer_pay"
            res["flow_label"] = "🔵 Khách hàng"

    # =========================================================================
    # BƯỚC 6: BỔ SUNG PO & ĐỌC CHI TIẾT DÒNG
    # =========================================================================
    if partner_id and not pos_result and res["flow_type"] in ("ncc_refund", "vendor_pay"):
        try:
            recent_pos = models.execute_kw(db, uid, key, "purchase.order", "search_read", [
                [("partner_id", "=", partner_id)]
            ], {"fields": ["id", "name", "date_order", "amount_total", "partner_ref", "partner_id", "notes", "order_line", "invoice_ids", "state"],
                "limit": 5, "order": "id desc"})
            for p in recent_pos:
                if p["id"] not in po_ids_found:
                    po_ids_found.add(p["id"])
                    pos_result.append(p)
        except Exception:
            pass

    for po in pos_result:
        po["notes_clean"] = clean_html_notes(po.get("notes", ""))
        po["date_str"] = str(po.get("date_order", ""))[:10]
        lines_data = []
        if po.get("order_line"):
            try:
                lines_data = models.execute_kw(db, uid, key, "purchase.order.line", "read", [
                    po["order_line"]
                ], {"fields": ["name", "price_unit", "product_qty", "price_subtotal"]})
            except Exception:
                pass
        po["lines"] = lines_data
    res["pos"] = pos_result

    # =========================================================================
    # BƯỚC 7: TRUY VẾT HÓA ĐƠN & meInvoice LIÊN QUAN (account.move)
    # =========================================================================
    # 7.1 Nếu là luồng Khách hàng thanh toán
    if res["flow_type"] == "customer_pay":
        # Khớp theo số HĐ nếu chưa có
        if not invoices_result:
            inv_no_cand, _ = extract_invoice_number(raw_query + " " + rem_text)
            if inv_no_cand:
                try:
                    inv_by_no = models.execute_kw(db, uid, key, "account.move", "search_read", [
                        [("move_type", "=", "out_invoice"), ("name", "ilike", inv_no_cand)]
                    ], {"fields": ["id", "name", "ref", "partner_id", "amount_total", "amount_untaxed", "date", "invoice_line_ids", "payment_state", "state"], "limit": 3})
                    for inv in inv_by_no:
                        if inv["id"] not in inv_ids_found:
                            inv_ids_found.add(inv["id"])
                            invoices_result.append(inv)
                except Exception:
                    pass

        # Khớp theo số tiền chính xác
        if amount_tx > 0 and not invoices_result:
            try:
                out_invs = models.execute_kw(db, uid, key, "account.move", "search_read", [
                    [("move_type", "=", "out_invoice"), ("amount_total", "=", amount_tx)]
                ], {"fields": ["id", "name", "ref", "partner_id", "amount_total", "amount_untaxed", "date", "invoice_line_ids", "payment_state", "state"], "limit": 3})
                for inv in out_invs:
                    if inv["id"] not in inv_ids_found:
                        inv_ids_found.add(inv["id"])
                        invoices_result.append(inv)
            except Exception:
                pass

        # Lấy thêm các HĐ bán ra của khách hàng này nếu chưa có
        if partner_id and not invoices_result:
            try:
                p_invs = models.execute_kw(db, uid, key, "account.move", "search_read", [
                    [("partner_id", "=", partner_id), ("move_type", "=", "out_invoice")]
                ], {"fields": ["id", "name", "ref", "partner_id", "amount_total", "amount_untaxed", "date", "invoice_line_ids", "payment_state", "state"], "limit": 5, "order": "id desc"})
                for pi in p_invs:
                    if pi["id"] not in inv_ids_found:
                        inv_ids_found.add(pi["id"])
                        invoices_result.append(pi)
            except Exception:
                pass

    # 7.2 Nếu là luồng NCC hoàn tiền hoặc Chi mua hàng
    else:
        for po in pos_result:
            if po.get("invoice_ids"):
                for inv_id in po["invoice_ids"]:
                    if inv_id not in inv_ids_found:
                        try:
                            inv_data = models.execute_kw(db, uid, key, "account.move", "read", [
                                [inv_id]
                            ], {"fields": ["id", "name", "ref", "partner_id", "amount_total", "amount_untaxed", "date", "invoice_line_ids", "payment_state", "state"]})
                            if inv_data:
                                inv_ids_found.add(inv_id)
                                invoices_result.append(inv_data[0])
                        except Exception:
                            pass

        if partner_id and len(invoices_result) < 5:
            try:
                p_bills = models.execute_kw(db, uid, key, "account.move", "search_read", [
                    [("partner_id", "=", partner_id), ("move_type", "=", "in_invoice")]
                ], {"fields": ["id", "name", "ref", "partner_id", "amount_total", "amount_untaxed", "date", "invoice_line_ids", "payment_state", "state"], "limit": 5, "order": "id desc"})
                for pb in p_bills:
                    if pb["id"] not in inv_ids_found:
                        inv_ids_found.add(pb["id"])
                        invoices_result.append(pb)
            except Exception:
                pass

    partner_vat = partner_data.get("vat", "") if partner_data else ""
    for inv in invoices_result:
        inv["date_str"] = str(inv.get("date", ""))[:10]
        lines_data = []
        if inv.get("invoice_line_ids"):
            try:
                lines_data = models.execute_kw(db, uid, key, "account.move.line", "read", [
                    inv["invoice_line_ids"]
                ], {"fields": ["name", "price_unit", "quantity", "price_subtotal", "price_total"]})
            except Exception:
                pass
        inv["lines"] = lines_data
        pdf_path = find_local_invoice_pdf(inv.get("name", ""), partner_vat)
        inv["pdf_path"] = pdf_path
        inv["has_pdf"] = bool(pdf_path and os.path.exists(pdf_path))

    res["invoices"] = invoices_result

    # =========================================================================
    # BƯỚC 8: TRUY VẾT CHỨNG TỪ THANH TOÁN (account.payment)
    # =========================================================================
    payments_result = []
    if partner_id:
        try:
            pay_records = models.execute_kw(db, uid, key, "account.payment", "search_read", [
                [("partner_id", "=", partner_id)]
            ], {"fields": ["id", "name", "date", "amount", "ref", "payment_type", "state"], "limit": 8, "order": "id desc"})
            for p in pay_records:
                p["date_str"] = str(p.get("date", ""))[:10]
                payments_result.append(p)
        except Exception:
            pass
    res["payments"] = payments_result

    # =========================================================================
    # BƯỚC 9: TỰ ĐỘNG TÍNH TOÁN BÙ TRỪ & KHUYẾN NGHỊ HÀNH ĐỘNG
    # =========================================================================
    partner_name_display = partner_data.get("name", "") if partner_data else ""

    if res["flow_type"] == "ncc_refund" and amount_tx > 0:
        for p in payments_result:
            dep_amt = float(p.get("amount", 0.0))
            if p.get("payment_type") == "outbound" and dep_amt > amount_tx:
                diff = dep_amt - amount_tx
                for inv in invoices_result:
                    inv_amt = float(inv.get("amount_total", 0.0))
                    inv_untaxed = float(inv.get("amount_untaxed", 0.0))
                    is_match = (
                        abs(inv_amt - diff) <= 2000
                        or abs(inv_untaxed * 1.08 - diff) <= 2000
                        or abs(inv_untaxed * 1.1 - diff) <= 2000
                    )
                    if is_match:
                        matched_cost = diff
                        res["math"] = {
                            "deposit_voucher": p["name"],
                            "deposit_date": p["date_str"],
                            "deposit_amount": dep_amt,
                            "deposit_ref": p.get("ref", ""),
                            "invoice_name": inv["name"],
                            "invoice_date": inv["date_str"],
                            "invoice_amount": matched_cost,
                            "refund_amount": amount_tx,
                            "formula": f"{dep_amt:,.0f} đ (Cọc {p['name']}) - {matched_cost:,.0f} đ (HĐ {inv['name']}) = {amount_tx:,.0f} đ (Hoàn về)"
                        }
                        res["action_note"] = (
                            f"💡 **Khuyến nghị hạch toán đối trừ**: NCC hoàn trả cọc sau khi trừ chi phí hóa đơn {inv['name']}.\n"
                            f"- **Định khoản**: Nợ 1121 ({amount_tx:,.0f} đ) / Có 331 đối tác {partner_name_display}.\n"
                            f"- **Bù trừ cọc**: Cấn trừ khoản cọc {dep_amt:,.0f} đ ({p['name']}) với hóa đơn chi phí {matched_cost:,.0f} đ ({inv['name']}) để đưa số dư cọc về 0."
                        )
                        break
                if res["math"]:
                    break

    elif res["flow_type"] == "customer_pay" and invoices_result:
        first_inv = invoices_result[0]
        inv_total = float(first_inv.get("amount_total", amount_tx))
        res["action_note"] = (
            f"💡 **Khuyến nghị hạch toán**: Khách hàng thanh toán cho Hóa đơn {first_inv.get('name', '')}.\n"
            f"- **Định khoản**: Nợ 1121 ({amount_tx:,.0f} đ) / Có 131 đối tác {partner_name_display}.\n"
            f"- **Trạng thái HĐ**: Tổng tiền {inv_total:,.0f} đ, trạng thái thanh toán Odoo: `{first_inv.get('payment_state', 'not_paid')}`."
        )

    return res
