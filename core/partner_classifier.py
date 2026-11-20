# -*- coding: utf-8 -*-
"""Module nhận diện và phân loại luồng giao dịch thu tiền vào tài khoản ngân hàng.

Phân biệt chính xác giữa 2 luồng nghiệp vụ:
1. NCC hoàn tiền (Supplier refund -> định khoản Nợ 112 / Có 331, 1388 hoặc giảm chi phí).
2. Khách hàng thanh toán (Customer payment -> định khoản Nợ 112 / Có 131).
Cùng các luồng đặc thù: Chuyển tiền nội bộ, Lãi tiền gửi ngân hàng.

Thuật toán kết hợp 5 lớp:
- Lớp 0: Lọc luồng nội bộ (CTNB) và lãi ngân hàng
- Lớp 1: Khớp chính xác số tài khoản ngân hàng người chuyển (res.partner.bank)
- Lớp 2: Đối chiếu chứng từ MISA đã ghép hoặc đối tác Odoo (matched_partner_id, flow_category)
- Lớp 3: Bóc tách mã Đơn Mua Hàng (DMH/PO) và từ khóa hoàn tiền trong Diễn giải (Remark)
- Lớp 4: Khớp Mã số thuế (VAT) và chuẩn hóa tên pháp nhân (res.partner)
- Lớp 5: Giải quyết đối tác 2 chiều (vừa là KH vừa là NCC)
"""
import json
import os
import re
import ssl
import time
import unicodedata
import xmlrpc.client
from typing import Any, Dict, Optional, Tuple

DIR_PATH = os.path.dirname(os.path.abspath(__file__))
PARTNER_FILE_NAME = "partner_directory.json"
INVOICE_FILE_NAME = "invoice_directory.json"

INV_RE = re.compile(r'\b(?:HD|HDO|HOA\s*DON|INV|INVOICE|HDSO)\s*(?:SO|NO)?\s*[:\.\-_/]?\s*(\d{4,8})\b', re.I)

REFUND_KW = re.compile(
    r"\b(hoan tra|hoan tien|hoan lai|back lai|back|tra lai|tra tien thua|ck lai|thieu hang|ko du hang|huy don|huy po|huy dmh|dat coc)\b",
    re.I
)
INTERNAL_KW = re.compile(
    r"\b(chuyen khoan noi bo|ck noi bo|noi bo|rut tien|nop tien|chuyen tien noi bo)\b",
    re.I
)
INTEREST_KW = re.compile(r"\b(lai tien gui|lai nh|lai thang|tra lai tien gui)\b", re.I)
PAYMENT_KW = re.compile(
    r"\b(thanh toan|tt|tien hang|mua hang|hd|hoa don|thanh toan tien|payment|pays for|paying|cong ty tra|cty tra)\b",
    re.I
)
DMH_PO_KW = re.compile(r"\b(DMH|PO)\s*(\d{4,8})\b", re.I)


def strip_accents(s: Any) -> str:
    """Xóa dấu tiếng Việt và chuyển thành chữ HOA để so khớp không phân biệt dấu."""
    if not s or s is None:
        return ""
    s_str = str(s).strip()
    norm = unicodedata.normalize("NFD", s_str)
    return "".join(c for c in norm if unicodedata.category(c) != "Mn").upper()


def clean_acc(a: Any) -> str:
    """Chỉ giữ lại ký tự số cho số tài khoản ngân hàng hoặc MST."""
    if not a:
        return ""
    return re.sub(r"\D", "", str(a))


# Từ điển mở rộng viết tắt ngân hàng thông dụng ở Việt Nam
ABBR_MAP = {
    "CTY": "CONG TY",
    "CP": "CO PHAN",
    "TNHH": "TRACH NHIEM HUU HAN",
    "MTV": "MOT THANH VIEN",
    "1TV": "MOT THANH VIEN",
    "SX": "SAN XUAT",
    "TM": "THUONG MAI",
    "DV": "DICH VU",
    "XD": "XAY DUNG",
    "TT": "TRUNG TAM",
    "CN": "CHI NHANH",
    "TC": "TAI CHINH",
    "XNK": "XUAT NHAP KHAU",
    "KHQT": "KHOA HOC QUOC TE",
    "DP": "DUOC PHAM",
    "TB": "THIET BI",
    "VT": "VAT TU",
    "DNTN": "DOANH NGHIEP TU NHAN",
}


def norm_partner_name(text: Any) -> str:
    """Chuẩn hóa tên đối tác: bỏ dấu, mở rộng viết tắt (CTY CP -> CONG TY CO PHAN...)."""
    s = strip_accents(str(text or "")).upper()
    words = re.findall(r"[A-Z0-9]+", s)
    expanded = [ABBR_MAP.get(w, w) for w in words]
    return " ".join(expanded)


def strip_entity_prefix(norm_name: str) -> str:
    """Bỏ tiền tố loại hình doanh nghiệp (CONG TY CO PHAN, TNHH...) để lấy tên thương hiệu cốt lõi."""
    p = str(norm_name or "").strip()
    for prefix in [
        "CONG TY TRACH NHIEM HUU HAN MOT THANH VIEN",
        "CONG TY TRACH NHIEM HUU HAN",
        "CONG TY CO PHAN",
        "CONG TY",
        "DOANH NGHIEP TU NHAN",
        "CHI NHANH CONG TY CO PHAN",
        "CHI NHANH CONG TY TRACH NHIEM HUU HAN",
        "CHI NHANH",
    ]:
        if p.startswith(prefix + " "):
            p = p[len(prefix) + 1:].strip()
    return p


_DIRECTORY_CACHE: Optional[Dict[str, Any]] = None


def find_partner_directory_file() -> Optional[str]:
    """Tìm file partner_directory.json ở thư mục hiện tại, tools, hoặc thư mục cha."""
    candidates = [
        os.path.join(DIR_PATH, "..", "tools", PARTNER_FILE_NAME),
        os.path.join(DIR_PATH, PARTNER_FILE_NAME),
        os.path.join(DIR_PATH, "..", PARTNER_FILE_NAME),
        os.path.join(os.getcwd(), "tools", PARTNER_FILE_NAME),
        os.path.join(os.getcwd(), PARTNER_FILE_NAME),
    ]
    for p in candidates:
        abs_p = os.path.abspath(p)
        if os.path.exists(abs_p):
            return abs_p
    return None


def load_partner_directory(force_reload: bool = False) -> Dict[str, Any]:
    """Nạp danh bạ tài khoản ngân hàng và đối tác NCC/KH từ file JSON cache."""
    global _DIRECTORY_CACHE
    if _DIRECTORY_CACHE is not None and not force_reload:
        return _DIRECTORY_CACHE

    fpath = find_partner_directory_file()
    if fpath and os.path.exists(fpath):
        try:
            with open(fpath, "r", encoding="utf-8") as f:
                data = json.load(f)
                # Xây dựng thêm vat_map, norm_name_map và core_name_map nếu chưa có
                partner_map = data.get("partner_map", {})
                vat_map = {}
                norm_name_map = {}
                core_name_map = {}
                for pid_str, p in partner_map.items():
                    vat = clean_acc(p.get("vat"))
                    if len(vat) >= 9:
                        vat_map[vat] = p
                    nm = norm_partner_name(p.get("name", ""))
                    if nm:
                        p_info = dict(p)
                        p_info["pid"] = pid_str
                        norm_name_map[nm] = p_info
                        core = strip_entity_prefix(nm)
                        if core and len(core) >= 5:
                            if core not in core_name_map or (p.get("sup") and not core_name_map[core].get("sup")):
                                core_name_map[core] = p_info
                data["vat_map"] = vat_map
                data["norm_name_map"] = norm_name_map
                data["core_name_map"] = core_name_map
                _DIRECTORY_CACHE = data
                return _DIRECTORY_CACHE
        except Exception:
            pass

    # Nếu chưa có file cache, tạo cấu trúc trống an toàn
    _DIRECTORY_CACHE = {
        "bank_map": {},
        "partner_map": {},
        "vat_map": {},
        "norm_name_map": {},
        "core_name_map": {},
    }
    return _DIRECTORY_CACHE



_INVOICE_CACHE: Optional[Dict[str, Any]] = None


def find_invoice_directory_file() -> Optional[str]:
    """Tìm file invoice_directory.json ở thư mục hiện tại, tools, hoặc thư mục cha."""
    candidates = [
        os.path.join(DIR_PATH, "..", "tools", INVOICE_FILE_NAME),
        os.path.join(DIR_PATH, INVOICE_FILE_NAME),
        os.path.join(DIR_PATH, "..", INVOICE_FILE_NAME),
        os.path.join(os.getcwd(), "tools", INVOICE_FILE_NAME),
        os.path.join(os.getcwd(), INVOICE_FILE_NAME),
    ]
    for p in candidates:
        abs_p = os.path.abspath(p)
        if os.path.exists(abs_p):
            return abs_p
    return None


def load_invoice_directory(force_reload: bool = False) -> Dict[str, Any]:
    """Nạp danh bạ hóa đơn bán hàng chưa thanh toán từ Odoo và lập chỉ mục nhanh."""
    global _INVOICE_CACHE
    if _INVOICE_CACHE is not None and not force_reload:
        return _INVOICE_CACHE

    fpath = find_invoice_directory_file()
    if not fpath or not os.path.exists(fpath):
        _INVOICE_CACHE = {"by_no": {}, "by_total": {}, "by_residual": {}}
        return _INVOICE_CACHE

    try:
        with open(fpath, "r", encoding="utf-8") as f:
            data = json.load(f)
        invs = data.get("invoices", [])
        by_no = {}
        by_total = {}
        by_residual = {}

        def extract_no(n):
            m = re.search(r'(\d{4,8})$', str(n or ''))
            return str(int(m.group(1))) if m else None

        for inv in invs:
            num = extract_no(inv.get("name"))
            if num:
                by_no.setdefault(num, []).append(inv)
            tot = int(round(inv.get("total") or 0))
            if tot > 0:
                by_total.setdefault(tot, []).append(inv)
            res = int(round(inv.get("residual") or 0))
            if 0 < res < tot:
                by_residual.setdefault(res, []).append(inv)

        _INVOICE_CACHE = {"by_no": by_no, "by_total": by_total, "by_residual": by_residual}
        return _INVOICE_CACHE
    except Exception:
        _INVOICE_CACHE = {"by_no": {}, "by_total": {}, "by_residual": {}}
        return _INVOICE_CACHE


def match_unpaid_invoices(remark: Any, amount: float, inv_data: Optional[Dict[str, Any]] = None) -> Optional[Dict[str, str]]:
    """Truy vết ngược từ Hóa đơn bán ra Odoo:

    1. Khớp theo Số hóa đơn trong Diễn giải (100% hoặc thanh toán 1 phần).
    2. Khớp theo Số tiền chính xác (amount_total).
    3. Khớp theo Số nợ còn lại sau đợt 1 (amount_residual).
    """
    if not inv_data:
        inv_data = load_invoice_directory()

    by_no = inv_data.get("by_no", {})
    by_total = inv_data.get("by_total", {})
    by_residual = inv_data.get("by_residual", {})

    rem_str = str(remark or "").strip()
    rem_upper = rem_str.upper()
    amt_int = int(round(amount or 0))

    # Kịch bản 1: Bắt số hóa đơn xuất hiện trong diễn giải
    m_inv = INV_RE.search(rem_str)
    if m_inv:
        no_str = str(int(m_inv.group(1)))
        if no_str in by_no:
            inv = by_no[no_str][0]
            tot = inv["total"]
            p_name = inv["pname"]
            inv_name = inv["name"]
            if abs(tot - amount) <= 1.0:
                return {
                    "luong_thu": "Khách hàng thanh toán",
                    "can_cu": f"[100% HĐ] Khớp số HĐ {no_str} ({inv_name}) đúng số tiền {amount:,.0f}đ - {p_name}",
                    "doi_tac": f"{p_name} (Truy vết từ HĐ {inv_name})",
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {p_name} (Đối trừ HĐ {inv_name})"
                }
            else:
                return {
                    "luong_thu": "Khách hàng thanh toán",
                    "can_cu": f"[1 Phần HĐ] Diễn giải có số HĐ {no_str} ({inv_name} tổng {tot:,.0f}đ, lần này TT {amount:,.0f}đ) - {p_name}",
                    "doi_tac": f"{p_name} (Truy vết từ HĐ {inv_name})",
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {p_name} (Đối trừ 1 phần HĐ {inv_name})"
                }

    # Kịch bản 2: Khớp chính xác số tiền với Hóa đơn bán ra
    if amt_int > 0 and amt_int in by_total:
        cands = by_total[amt_int]
        if len(cands) == 1:
            inv = cands[0]
            return {
                "luong_thu": "Khách hàng thanh toán",
                "can_cu": f"[100% HĐ] Khớp chính xác số tiền với HĐ {inv['name']} ({amount:,.0f}đ) - {inv['pname']}",
                "doi_tac": f"{inv['pname']} (Truy vết từ HĐ {inv['name']})",
                "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {inv['pname']} (Đối trừ HĐ {inv['name']})"
            }
        else:
            # Nếu có nhiều HĐ cùng số tiền, so khớp thêm tên khách hàng trong diễn giải
            for inv in cands:
                p_name = inv["pname"]
                toks = [w for w in re.split(r'[\s,]+', p_name) if len(w) >= 3 and w.upper() not in ('CONG', 'TY', 'TNHH', 'CP', 'CO', 'PHAN', 'CHI', 'NHANH', 'MOT', 'THANH', 'VIEN')]
                if any(tok.upper() in rem_upper for tok in toks):
                    return {
                        "luong_thu": "Khách hàng thanh toán",
                        "can_cu": f"[100% HĐ + Tên KH] Khớp số tiền & tên KH trong diễn giải: HĐ {inv['name']} ({amount:,.0f}đ) - {p_name}",
                        "doi_tac": f"{p_name} (Truy vết từ HĐ {inv['name']})",
                        "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {p_name} (Đối trừ HĐ {inv['name']})"
                    }
            # So khớp tháng hóa đơn (ví dụ PAYMENT 09.2026 hoặc T09.2026)
            m_month = re.search(r'\b(?:T|THANG|THÁNG|PAYMENT|INV)?\s*(0?[1-9]|1[0-2])[\./_](\d{4})\b', rem_upper)
            if m_month:
                mo_str = f"{m_month.group(2)}-{int(m_month.group(1)):02d}"
                for inv in cands:
                    if inv.get("date", "").startswith(mo_str):
                        return {
                            "luong_thu": "Khách hàng thanh toán",
                            "can_cu": f"[100% HĐ + Kỳ HĐ] Khớp số tiền & kỳ HĐ {mo_str}: HĐ {inv['name']} ({amount:,.0f}đ) - {inv['pname']}",
                            "doi_tac": f"{inv['pname']} (Truy vết từ HĐ {inv['name']})",
                            "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {inv['pname']} (Đối trừ HĐ {inv['name']})"
                        }
            # 3. Nếu tất cả ứng viên thuộc cùng 1 khách hàng
            pids = set(c.get("pid") for c in cands if c.get("pid"))
            if len(pids) == 1:
                inv = cands[0]
                return {
                    "luong_thu": "Khách hàng thanh toán",
                    "can_cu": f"[100% HĐ - Cùng KH] Khớp số tiền ({amount:,.0f}đ) với {len(cands)} HĐ của {inv['pname']}",
                    "doi_tac": f"{inv['pname']} (Truy vết từ {len(cands)} HĐ)",
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {inv['pname']}"
                }
            # 4. Nếu có nhiều KH khác nhau nhưng số ứng viên ít (len <= 3) và số tiền >= 1.000.000đ
            if amount >= 1000000.0 and len(cands) <= 3:
                inv = cands[0]
                cand_str = " | ".join(f"{c['name']}: {c['pname']}" for c in cands)
                return {
                    "luong_thu": "Khách hàng thanh toán",
                    "can_cu": f"[100% HĐ - Đa ứng viên] Khớp số tiền ({amount:,.0f}đ) với {len(cands)} HĐ ({cand_str})",
                    "doi_tac": f"{inv['pname']} (hoặc {len(cands)-1} KH khác cùng số tiền)",
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - Khách hàng ({inv['pname']})"
                }

    # Kịch bản 3: Khớp số nợ còn lại sau đợt 1 (residual debt)
    if amt_int > 0 and amt_int in by_residual:
        cands = by_residual[amt_int]
        if len(cands) == 1:
            inv = cands[0]
            return {
                "luong_thu": "Khách hàng thanh toán",
                "can_cu": f"[Nợ còn lại] Khớp số nợ còn lại của HĐ {inv['name']} (Tổng {inv['total']:,.0f}đ, nợ {amount:,.0f}đ) - {inv['pname']}",
                "doi_tac": f"{inv['pname']} (Truy vết từ HĐ {inv['name']})",
                "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {inv['pname']} (Đối trừ nợ tồn HĐ {inv['name']})"
            }

    return None


def update_invoice_directory(conn=None, cfg=None, min_date: str = "2026-06-01", force: bool = False) -> int:
    """Tự động tải danh bạ hóa đơn bán hàng chưa thanh toán từ Odoo và lưu vào invoice_directory.json.

    Nếu file đã tồn tại và mới hơn 6 giờ (trừ khi force=True), bỏ qua để tối ưu tốc độ.
    """
    global _INVOICE_CACHE
    fpath = find_invoice_directory_file()
    if not fpath:
        fpath = os.path.join(DIR_PATH, "..", "tools", INVOICE_FILE_NAME)
    fpath = os.path.abspath(fpath)

    if not force and os.path.exists(fpath):
        mtime = os.path.getmtime(fpath)
        if time.time() - mtime < 6 * 3600:
            return 0

    try:
        models, db, uid, key = None, None, None, None
        if conn:
            models, db, uid, key = conn
        else:
            from core import secrets_store
            saved, key = secrets_store.load()
            url = (getattr(cfg, "url", None) if cfg else None) or saved.get("url") or "https://erp.vietmro.com"
            db = (getattr(cfg, "db", None) if cfg else None) or saved.get("db") or "vmoerp_prod"
            user = (getattr(cfg, "user", None) if cfg else None) or saved.get("user")
            key = (getattr(cfg, "key", None) if cfg else None) or key
            if not user or not key:
                return 0
            common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common", context=ssl._create_unverified_context())
            uid = common.authenticate(db, user, key, {})
            if not uid:
                return 0
            models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object", context=ssl._create_unverified_context())

        domain = [
            ("move_type", "=", "out_invoice"),
            ("state", "=", "posted"),
            ("payment_state", "!=", "paid"),
            ("invoice_date", ">=", min_date)
        ]
        invs = models.execute_kw(
            db, uid, key, "account.move", "search_read", [domain],
            {"fields": ["name", "partner_id", "amount_total", "amount_residual", "invoice_date", "payment_state"]}
        )
        if not invs:
            return 0

        clean_invs = []
        for inv in invs:
            pid = inv.get("partner_id")
            clean_invs.append({
                "name": inv.get("name"),
                "pid": pid[0] if isinstance(pid, (list, tuple)) else None,
                "pname": pid[1] if isinstance(pid, (list, tuple)) else str(pid or ""),
                "total": float(inv.get("amount_total") or 0.0),
                "residual": float(inv.get("amount_residual") or 0.0),
                "date": inv.get("invoice_date") or "",
                "state": inv.get("payment_state") or "",
            })

        out_data = {
            "updated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            "total_invoices": len(clean_invs),
            "invoices": clean_invs
        }
        os.makedirs(os.path.dirname(fpath), exist_ok=True)
        with open(fpath, "w", encoding="utf-8") as f:
            json.dump(out_data, f, ensure_ascii=False, indent=2)

        load_invoice_directory(force_reload=True)
        return len(clean_invs)
    except Exception:
        return 0


def classify_receipt(
    *,
    beneficiary_acct_no: Any = "",
    beneficiary_acct_name: Any = "",
    remark: Any = "",
    amount: float = 0.0,
    matched_partner_id: Any = None,
    flow_category: str = "",
    misa_partner: str = "",
    directory: Optional[Dict[str, Any]] = None
) -> Dict[str, str]:
    """Phân loại giao dịch thu tiền vào tài khoản ngân hàng.

    Trả về dict:
    - 'luong_thu': 'NCC hoàn tiền' | 'Khách hàng thanh toán' | 'Chuyển tiền nội bộ' | 'Lãi tiền gửi' | 'Chưa rõ'
    - 'can_cu': Căn cứ đối chiếu
    - 'doi_tac': Tên/mã đối tác nhận diện
    - 'dinh_khoan_goi_y': Gợi ý định khoản kế toán
    """
    if directory is None:
        directory = load_partner_directory()

    bank_map = directory.get("bank_map", {})
    partner_map = directory.get("partner_map", {})
    vat_map = directory.get("vat_map", {})
    norm_name_map = directory.get("norm_name_map", {})
    core_name_map = directory.get("core_name_map", {})

    rem_raw = str(remark or "").strip()
    rem_no_acc = strip_accents(rem_raw)
    payee_raw = str(beneficiary_acct_name or "").strip()
    payee_no_acc = strip_accents(payee_raw)
    acc = clean_acc(beneficiary_acct_no)
    flow_cat = str(flow_category or "").strip().lower()
    misa_p = str(misa_partner or "").strip()
    misa_p_no_acc = strip_accents(misa_p)

    has_refund_kw = bool(REFUND_KW.search(rem_no_acc))
    has_dmh_match = DMH_PO_KW.search(rem_no_acc)
    dmh_code = has_dmh_match.group(0).upper() if has_dmh_match else ""
    ft_match = re.search(r"\b(FT\d{12,14}|FT[A-Z0-9]{10,16})\b", rem_no_acc)
    ft_code = ft_match.group(1).upper() if ft_match else ""

    # --- 0. LỌC NỘI BỘ VÀ LÃI NGÂN HÀNG TRƯỚC ---
    if flow_cat == "internal" or INTERNAL_KW.search(rem_no_acc) or "BACH LIEN" in payee_no_acc:
        return {
            "luong_thu": "Chuyển tiền nội bộ",
            "can_cu": "Lệnh chuyển tiền giữa các tài khoản nội bộ Bách Liên",
            "doi_tac": "Nội bộ công ty",
            "dinh_khoan_goi_y": "Nợ 112 / Có 112 (Chuyển tiền nội bộ)",
        }

    if flow_cat == "interest" or INTEREST_KW.search(rem_no_acc):
        return {
            "luong_thu": "Lãi tiền gửi",
            "can_cu": "Lãi tiền gửi ngân hàng định kỳ",
            "doi_tac": "Ngân hàng",
            "dinh_khoan_goi_y": "Nợ 112 / Có 515 (Doanh thu hoạt động tài chính - Lãi tiền gửi)",
        }

    # --- 1. KHỚP THEO SỐ TÀI KHOẢN NGÂN HÀNG (res.partner.bank) - 100% TIN CẬY ---
    if acc and acc in bank_map:
        b = bank_map[acc]
        p_name = b.get("name") or ""
        p_ref = b.get("ref") or ""
        tag = p_name if (p_ref and f"[{p_ref}]" in p_name) else (f"[{p_ref}] {p_name}" if p_ref else p_name)
        is_sup = bool(b.get("sup"))
        is_cus = bool(b.get("cus"))

        if is_sup and not is_cus:
            return {
                "luong_thu": "NCC hoàn tiền",
                "can_cu": f"Khớp STK ngân hàng của NCC {acc} ({tag})",
                "doi_tac": tag,
                "dinh_khoan_goi_y": f"Nợ 112 / Có 331 (hoặc giảm chi phí/1388) - NCC: {p_name}",
            }
        elif is_cus and not is_sup:
            return {
                "luong_thu": "Khách hàng thanh toán",
                "can_cu": f"Khớp STK ngân hàng của KH {acc} ({tag})",
                "doi_tac": tag,
                "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - Khách hàng: {p_name}",
            }
        elif is_sup and is_cus:
            if has_refund_kw or dmh_code or ft_code:
                return {
                    "luong_thu": "NCC hoàn tiền",
                    "can_cu": f"Khớp STK đối tác 2 chiều ({tag}) + Có từ khóa hoàn tiền/DMH/mã FT",
                    "doi_tac": tag,
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 331 - NCC: {p_name}",
                }
            else:
                return {
                    "luong_thu": "Khách hàng thanh toán",
                    "can_cu": f"Khớp STK đối tác 2 chiều ({tag}) + Mặc định thu tiền hàng",
                    "doi_tac": tag,
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - Khách hàng: {p_name}",
                }

    # --- 1A. KHỚP THEO TÊN PHÁP NHÂN NGƯỜI CHUYỂN (beneficiary_acct_name) TRONG DANH BẠ ĐỐI TÁC ---
    if payee_raw:
        norm_p = norm_partner_name(payee_raw)
        matched_by_name = norm_name_map.get(norm_p)
        if not matched_by_name:
            core_p = strip_entity_prefix(norm_p)
            if core_p and len(core_p) >= 5:
                matched_by_name = core_name_map.get(core_p)

        if matched_by_name:
            p_name = matched_by_name.get("name") or payee_raw
            p_ref = matched_by_name.get("ref") or ""
            tag = p_name if (p_ref and f"[{p_ref}]" in p_name) else (f"[{p_ref}] {p_name}" if p_ref else p_name)
            is_sup = bool(matched_by_name.get("sup")) or str(p_ref).startswith("NCC")
            is_cus = bool(matched_by_name.get("cus")) or str(p_ref).startswith("KH")

            # Tự động học số tài khoản mới vào bank_map nếu chưa có
            if acc and acc not in bank_map:
                bank_map[acc] = {
                    "partner_id": int(matched_by_name.get("pid") or 0),
                    "name": p_name,
                    "ref": p_ref,
                    "sup": 1 if is_sup else 0,
                    "cus": 1 if is_cus else 0,
                    "acc_number": acc,
                }

            if is_sup and not is_cus:
                extra_ft = f" + Diễn giải trích dẫn mã FT thanh toán gốc {ft_code}" if ft_code else ""
                return {
                    "luong_thu": "NCC hoàn tiền",
                    "can_cu": f"Khớp tên pháp nhân người chuyển của NCC ({tag}){extra_ft}",
                    "doi_tac": tag,
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 331 (hoặc giảm chi phí/1388) - NCC: {p_name}",
                }
            elif is_cus and not is_sup:
                return {
                    "luong_thu": "Khách hàng thanh toán",
                    "can_cu": f"Khớp tên pháp nhân người chuyển của KH ({tag})",
                    "doi_tac": tag,
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - Khách hàng: {p_name}",
                }
            elif is_sup and is_cus:
                if has_refund_kw or dmh_code or ft_code:
                    extra = f" (Mã gốc: {ft_code or dmh_code})" if (ft_code or dmh_code) else ""
                    return {
                        "luong_thu": "NCC hoàn tiền",
                        "can_cu": f"Khớp tên đối tác 2 chiều ({tag}) + Có từ khóa/mã hoàn tiền{extra}",
                        "doi_tac": tag,
                        "dinh_khoan_goi_y": f"Nợ 112 / Có 331 - NCC: {p_name}",
                    }
                else:
                    return {
                        "luong_thu": "Khách hàng thanh toán",
                        "can_cu": f"Khớp tên đối tác 2 chiều ({tag}) + Mặc định thu tiền hàng",
                        "doi_tac": tag,
                        "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - Khách hàng: {p_name}",
                    }

    # --- 1B. TRUY VẾT NGƯỢC TỪ HÓA ĐƠN BÁN RA ODOO (Khi bị ẩn tên/STK hoặc thanh toán 1 phần) ---
    if not (has_refund_kw or dmh_code):
        inv_res = match_unpaid_invoices(rem_raw, amount)
        if inv_res:
            return inv_res

    # --- 2. ĐỐI CHIẾU CHỨNG TỪ MISA ĐÃ GHÉP ---
    if misa_p:
        is_sup = "NCC" in misa_p.upper()
        is_cus = "KH" in misa_p.upper()
        if is_sup and not is_cus:
            return {
                "luong_thu": "NCC hoàn tiền",
                "can_cu": f"Phiếu MISA định danh đối tác là NCC ({misa_p})",
                "doi_tac": misa_p,
                "dinh_khoan_goi_y": f"Nợ 112 / Có 331 - {misa_p}",
            }
        elif is_cus and not is_sup:
            return {
                "luong_thu": "Khách hàng thanh toán",
                "can_cu": f"Phiếu MISA định danh đối tác là Khách hàng ({misa_p})",
                "doi_tac": misa_p,
                "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {misa_p}",
            }

    # --- 3. ĐỐI CHIẾU matched_partner_id TRÊN ODOO ---
    pid = None
    if matched_partner_id:
        if isinstance(matched_partner_id, (list, tuple)) and len(matched_partner_id) > 0:
            pid = matched_partner_id[0]
        elif isinstance(matched_partner_id, int):
            pid = matched_partner_id
        elif isinstance(matched_partner_id, str) and matched_partner_id.isdigit():
            pid = int(matched_partner_id)

    if pid and str(pid) in partner_map:
        p = partner_map[str(pid)]
        p_name = p.get("name") or ""
        p_ref = p.get("ref") or ""
        tag = p_name if (p_ref and f"[{p_ref}]" in p_name) else (f"[{p_ref}] {p_name}" if p_ref else p_name)
        is_sup = bool(p.get("sup"))
        is_cus = bool(p.get("cus"))

        if is_sup and not is_cus:
            return {
                "luong_thu": "NCC hoàn tiền",
                "can_cu": f"Odoo đã gắn đối tác NCC ({tag})",
                "doi_tac": tag,
                "dinh_khoan_goi_y": f"Nợ 112 / Có 331 - NCC: {p_name}",
            }
        elif is_cus and not is_sup:
            return {
                "luong_thu": "Khách hàng thanh toán",
                "can_cu": f"Odoo đã gắn đối tác Khách hàng ({tag})",
                "doi_tac": tag,
                "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - Khách hàng: {p_name}",
            }
        elif is_sup and is_cus:
            if has_refund_kw or dmh_code or ft_code:
                return {
                    "luong_thu": "NCC hoàn tiền",
                    "can_cu": f"Odoo gắn đối tác 2 chiều ({tag}) + Có từ khóa/mã hoàn tiền",
                    "doi_tac": tag,
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 331 - NCC: {p_name}",
                }
            else:
                return {
                    "luong_thu": "Khách hàng thanh toán",
                    "can_cu": f"Odoo gắn đối tác 2 chiều ({tag}) + Mặc định thu tiền hàng",
                    "doi_tac": tag,
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - Khách hàng: {p_name}",
                }

    # --- 4. BÓC TÁCH MÃ ĐƠN MUA HÀNG (DMH/PO) & TỪ KHÓA HOÀN TIỀN ---
    if dmh_code and has_refund_kw:
        p_guess = payee_raw or "Nhà cung cấp"
        return {
            "luong_thu": "NCC hoàn tiền",
            "can_cu": f"Diễn giải có mã đơn mua {dmh_code} + Từ khóa hoàn trả tiền hàng",
            "doi_tac": p_guess,
            "dinh_khoan_goi_y": f"Nợ 112 / Có 331 (hoặc giảm chi phí) - Đơn mua: {dmh_code}",
        }

    # --- 4B. TRÍCH XUẤT MÃ FT/UNC THANH TOÁN GỐC TRONG DIỄN GIẢI ---
    if ft_code and (has_refund_kw or dmh_code or "HOAN" in rem_no_acc or "TRA" in rem_no_acc or "LONGCHAU" in rem_no_acc):
        p_guess = payee_raw or "Nhà cung cấp"
        return {
            "luong_thu": "NCC hoàn tiền",
            "can_cu": f"Diễn giải trích dẫn mã FT thanh toán gốc {ft_code} (NCC hoàn trả tiền đơn hàng)",
            "doi_tac": p_guess,
            "dinh_khoan_goi_y": f"Nợ 112 / Có 331 (hoặc giảm chi phí) - Tham chiếu FT gốc: {ft_code}",
        }

    # --- 5. ODOO flow_category == supplier PHÂN LOẠI SẴN ---
    if flow_cat == "supplier":
        return {
            "luong_thu": "NCC hoàn tiền",
            "can_cu": "Odoo phân loại luồng: Trả tiền/hoàn tiền NCC (supplier)",
            "doi_tac": payee_raw or "Nhà cung cấp",
            "dinh_khoan_goi_y": "Nợ 112 / Có 331 (hoặc giảm chi phí)",
        }

    # --- 6. KHỚP MÃ SỐ THUẾ (VAT) NẾU CÓ TRONG DIỄN GIẢI ---
    vat_match = re.search(r"\b(0\d{9,12})\b", rem_no_acc)
    if vat_match:
        vat_num = vat_match.group(1)
        if vat_num in vat_map:
            p = vat_map[vat_num]
            p_name = p.get("name") or ""
            p_ref = p.get("ref") or ""
            tag = p_name if (p_ref and f"[{p_ref}]" in p_name) else (f"[{p_ref}] {p_name}" if p_ref else p_name)
            if p.get("sup"):
                return {
                    "luong_thu": "NCC hoàn tiền",
                    "can_cu": f"Khớp MST trong diễn giải của NCC {vat_num} ({tag})",
                    "doi_tac": tag,
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 331 - NCC: {p_name}",
                }
            elif p.get("cus"):
                return {
                    "luong_thu": "Khách hàng thanh toán",
                    "can_cu": f"Khớp MST trong diễn giải của KH {vat_num} ({tag})",
                    "doi_tac": tag,
                    "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - Khách hàng: {p_name}",
                }

    # --- 7. TỪ KHÓA ĐẶC TRƯNG TRONG DIỄN GIẢI ---
    if has_refund_kw:
        return {
            "luong_thu": "NCC hoàn tiền",
            "can_cu": "Diễn giải có từ khóa hoàn trả/back tiền mua hàng",
            "doi_tac": payee_raw or "Nhà cung cấp",
            "dinh_khoan_goi_y": "Nợ 112 / Có 331 (hoặc giảm chi phí)",
        }

    has_payment_kw = bool(PAYMENT_KW.search(rem_no_acc))
    if has_payment_kw:
        p_guess = payee_raw or "Khách hàng"
        return {
            "luong_thu": "Khách hàng thanh toán",
            "can_cu": "Diễn giải có từ khóa thanh toán công nợ/tiền hàng (PAYMENT/TT) -> Khách hàng thanh toán",
            "doi_tac": p_guess,
            "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {p_guess}",
        }

    # --- 7B. ODOO flow_category == customer (chỉ dùng làm dự phòng khi các lớp nhận diện không có kết quả) ---
    if flow_cat == "customer":
        return {
            "luong_thu": "Khách hàng thanh toán",
            "can_cu": "Odoo phân loại luồng: Thu tiền khách hàng (customer)",
            "doi_tac": payee_raw or "Khách hàng",
            "dinh_khoan_goi_y": "Nợ 112 / Có 131 (Thu tiền khách hàng)",
        }

    # --- 8. MẶC ĐỊNH CHO TIỀN VÀO (KHÁCH HÀNG THANH TOÁN) ---
    p_guess = payee_raw or "Khách hàng"
    return {
        "luong_thu": "Khách hàng thanh toán",
        "can_cu": "Thu tiền vào tài khoản (mặc định khách hàng thanh toán tiền hàng)",
        "doi_tac": p_guess,
        "dinh_khoan_goi_y": f"Nợ 112 / Có 131 - {p_guess}",
    }
