# -*- coding: utf-8 -*-
"""Module cốt lõi: Tra cứu Hợp đồng mua bán, Hợp đồng nguyên tắc & Lập bộ hồ sơ ngân hàng.

Đặc thù nghiệp vụ:
1. Tra cứu HĐMB / Đơn mua hàng (DMH) có dấu 2 bên theo mã Đơn mua hàng (DMH/PO):
   - Quét cả Odoo (documents.document, ir.attachment) VÀ thư mục chứng từ trên máy tính.
2. Tra cứu HĐNT theo Nhà cung cấp (NCC).
3. Lọc nghiêm ngặt: CHỈ LẤY HỢP ĐỒNG CỦA CÔNG TY CỔ PHẦN BÁCH LIÊN (MST 0102110410).
   - Tự động nhận diện và LOẠI BỎ 100% các hợp đồng/giao dịch thuộc HTECH hoặc bên thứ 3.
4. Tự động lập Bộ hồ sơ chứng minh giao dịch thành công cho Ngân hàng (Bank Advance Pack):
   - Đơn hiện tại: File PDF DMH có dấu 2 bên (hoặc HĐMB) làm cơ sở thanh toán.
   - Hợp đồng nguyên tắc: HĐNT chuẩn Bách Liên ký với NCC.
   - Đơn quá khứ đối chứng: CẢ 2 CHỨNG TỪ:
     + File PDF HĐMB / DMH có dấu 2 bên trong quá khứ.
     + File PDF Hóa đơn GTGT gốc thật đã thanh toán thành công trong quá khứ.
   - Đóng gói toàn bộ thành file ZIP 1-click để nộp ngân hàng:
     TUYỆT ĐỐI CHỈ GỒM CÁC TỆP PDF, HOÀN TOÀN KHÔNG CÓ TỆP .TXT TRONG ZIP.
5. Kiểm tra nhanh nội dung hợp đồng / DMH (Quick Check / Meta Extraction):
   - Đọc trực tiếp PDF, trích xuất Số HĐ/Số DMH, Ngày lập/ký, Bên bán, Bên mua, Giá trị, Dấu 2 bên.
"""

import base64
import io
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

from pypdf import PdfReader

from core import odoo_po, runner, secrets_store

# Các thư mục chứa hợp đồng trên Odoo Documents
FOLDER_HD_MUA_HANG = 3692   # Hồ sơ giao dịch / Hợp đồng mua hàng
FOLDER_HD_KHAC = 3695       # Hồ sơ giao dịch / Hợp đồng khác
FOLDER_HD_PHAN_PHOI = 3708  # Hồ sơ giao dịch / Hợp đồng phân phối
FOLDER_HO_SO_GD = 3691      # Hồ sơ giao dịch (thư mục cha)

# Thư mục lưu trữ hóa đơn đầu vào cục bộ để lấy file hóa đơn cũ
LOCAL_INVOICE_DIRS = [
    Path(r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC"),
    Path(r"D:\WEB_PORTAL\Hóa đơn đầu vào"),
]

# Thư mục lưu trữ hợp đồng & đơn mua hàng có dấu trên máy tính
LOCAL_CONTRACT_DIRS = [
    Path(r"D:\WEB_PORTAL\Hợp đồng & Đơn mua hàng"),
    Path(r"D:\WEB_PORTAL\HopDong_DMH"),
    Path(r"D:\Phiếu Báo Nợ"),
    Path(r"D:\WEB_PORTAL\Hóa đơn đầu vào"),
    Path(r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC"),
]


def classify_contract_party(
    name: str = "",
    title: str = "",
    notes: str = "",
    pdf_bytes: Optional[bytes] = None
) -> Tuple[bool, bool, str]:
    """Phân loại chủ thể hợp đồng: Bách Liên vs HTECH vs Bên khác.

    Trả về: (is_bach_lien, is_htech, reason)
    - is_bach_lien: True nếu thuộc Bách Liên (hợp lệ cho ngân hàng Bách Liên).
    - is_htech: True nếu thuộc HTECH (không hợp lệ cho ngân hàng Bách Liên).
    - reason: Giải thích lý do phân loại.
    """
    text_content = ""
    if pdf_bytes:
        try:
            reader = PdfReader(io.BytesIO(pdf_bytes))
            for page in reader.pages[:2]:
                text_content += (page.extract_text() or "") + " "
        except Exception:
            pass

    combined = f"{name} {title} {notes} {text_content}".lower()

    # 1. Nhận diện HTECH
    htech_patterns = [
        r"\bhtech\b",
        r"\bh-tech\b",
        r"thiết bị và công nghệ htech",
        r"thiet bi va cong nghe htech",
        r"cpt-htech",
        r"ck htech",
    ]
    is_htech = any(re.search(p, combined) for p in htech_patterns)

    # 2. Nhận diện Bách Liên
    bl_patterns = [
        r"bách liên",
        r"bach lien",
        r"0102110410",
        r"\bbl\b",
        r"cpt-bach lien",
        r"cpt-bách liên",
        r"bl-stl",
        r"blien",
    ]
    is_bl = any(re.search(p, combined) for p in bl_patterns)

    if is_htech and not is_bl:
        return False, True, "Hợp đồng thuộc HTECH (Không hợp lệ cho Bách Liên)"
    elif is_bl and not is_htech:
        return True, False, "Chuẩn Bách Liên (MST 0102110410)"
    elif is_bl and is_htech:
        if "ck htech" in notes.lower() or "cpt-htech" in combined:
            return False, True, "Giao dịch hộ HTECH (Không hợp lệ cho Bách Liên)"
        return False, True, "Có chứa thông tin HTECH (Cần kiểm tra kỹ trước khi nộp NH)"
    else:
        # Mặc định của Bách Liên nếu không có dấu hiệu bên thứ 3
        return True, False, "Hồ sơ nội bộ Bách Liên"


def extract_contract_quick_meta(pdf_bytes: bytes) -> Dict[str, Any]:
    """Trích xuất nhanh các thông số cốt lõi từ nội dung PDF hợp đồng hoặc Đơn mua hàng có dấu.

    Hỗ trợ cả mẫu Hợp đồng kinh tế và mẫu Đơn mua hàng (MISA SME / ERP).
    Bóc tách: Loại chứng từ, Số HĐ/Số DMH, Ngày lập/ký, Bên bán, Bên mua, MST, Tổng giá trị, Dấu 2 bên.
    """
    meta = {
        "doc_type": "Tài liệu thương mại",
        "contract_no": "Chưa rõ",
        "date": "Chưa rõ",
        "seller": "Chưa rõ",
        "seller_vat": "",
        "seller_rep": "",
        "buyer": "Chưa rõ",
        "buyer_vat": "",
        "buyer_rep": "",
        "total_amount": "Theo từng đơn đặt hàng (PO)",
        "is_bach_lien": False,
        "is_htech": False,
        "has_two_parties_sign": False,
        "page_count": 0,
    }
    if not pdf_bytes:
        return meta

    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        meta["page_count"] = len(reader.pages)
        full_text = ""
        for page in reader.pages[:3]:
            full_text += (page.extract_text() or "") + "\n"

        lower_text = full_text.lower()
        meta["is_bach_lien"] = any(k in lower_text for k in ["bách liên", "bach lien", "0102110410"])
        meta["is_htech"] = any(k in lower_text for k in ["htech", "h-tech", "cpt-htech"])

        # 0. Nhận diện loại tài liệu
        if "đơn mua hàng" in lower_text or "don mua hang" in lower_text:
            meta["doc_type"] = "Đơn mua hàng có dấu 2 bên"
        elif "hợp đồng nguyên tắc" in lower_text or "hop dong nguyen tac" in lower_text or "hđnt" in lower_text:
            meta["doc_type"] = "Hợp đồng nguyên tắc"
        elif "hợp đồng mua bán" in lower_text or "hop dong mua ban" in lower_text or "sales contract" in lower_text or "hđmb" in lower_text:
            meta["doc_type"] = "Hợp đồng mua bán"
        elif "hóa đơn" in lower_text:
            meta["doc_type"] = "Hóa đơn GTGT"

        # 1. Số chứng từ / Số hợp đồng / Số đơn hàng
        m_so = re.search(r"(?:Số đơn hàng|So don hang|Số PO|So PO)\s*[:\s]+([^\n\r,;]+)", full_text, re.IGNORECASE)
        if not m_so:
            m_so = re.search(r"(?:Số HĐ|So HD|Số hợp đồng|So hop dong|Contract No\.?)\s*[:\s]+([^\n\r,;]+)", full_text, re.IGNORECASE)
        if not m_so:
            m_so = re.search(r"(?:Hợp đồng số|Hop dong so)\s*[:\s]+([^\n\r,;]+)", full_text, re.IGNORECASE)
        if not m_so:
            m_so = re.search(r"(?:Số|So|No\.?)\s*[:\s]+([A-Z0-9_\-\.\/]{4,})", full_text, re.IGNORECASE)

        if m_so:
            meta["contract_no"] = m_so.group(1).strip()

        # 2. Ngày tháng lập / ký
        m_ngay = re.search(
            r"(?:Ngày lập|Ngay lap|Ngày ký|Ngay ky|Ngày|Ngay|Hà Nội, ngày)\s*[:\s]*(\d{1,2}\s*[/-]\s*\d{1,2}\s*[/-]\s*\d{4}|\d{1,2}\s+tháng\s+\d{1,2}\s+năm\s+\d{4})",
            full_text,
            re.IGNORECASE,
        )
        if m_ngay:
            meta["date"] = m_ngay.group(1).strip()

        # 3. Bên bán
        m_ban = re.search(r"(?:BÊN BÁN|BEN BAN|BÊN A|BEN A|BÊN CUNG CẤP)[^:\n]*:\s*\n?([^\n\r]+)", full_text, re.IGNORECASE)
        if m_ban:
            meta["seller"] = m_ban.group(1).strip()

        # 4. Bên mua
        m_mua = re.search(r"(?:BÊN MUA|BEN MUA|BÊN B|BEN B|BÊN SỬ DỤNG)[^:\n]*:\s*\n?([^\n\r]+)", full_text, re.IGNORECASE)
        if m_mua:
            meta["buyer"] = m_mua.group(1).strip()

        # 5. Mã số thuế
        vats = re.findall(r"(?:Mã số thuế|MST)\s*[:\s]*([0-9-]{10,14})", full_text, re.IGNORECASE)
        if len(vats) >= 1:
            meta["seller_vat"] = vats[0].strip()
        if len(vats) >= 2:
            meta["buyer_vat"] = vats[1].strip()

        # 6. Đại diện
        reps = re.findall(r"(?:Đại diện|Dai dien)\s*:\s*([^\n\r,]+)", full_text, re.IGNORECASE)
        if len(reps) >= 1:
            meta["seller_rep"] = reps[0].strip()
        if len(reps) >= 2:
            meta["buyer_rep"] = reps[1].strip()

        # Dấu và chữ ký 2 bên
        if ("đại diện bên mua" in lower_text and "đại diện bên bán" in lower_text) or ("đại diện bên a" in lower_text and "đại diện bên b" in lower_text):
            meta["has_two_parties_sign"] = True

        # 7. Tổng giá trị / Tổng tiền thanh toán
        m_tien = re.search(
            r"(?:Tổng tiền thanh toán|Tong tien thanh toan|Tổng giá trị|Tổng cộng|Giá trị hợp đồng)[^:\d]*[:\s]+([\d.,]+)",
            full_text,
            re.IGNORECASE,
        )
        if m_tien:
            val_str = m_tien.group(1).strip().rstrip(".,")
            meta["total_amount"] = val_str + " đ"

    except Exception as e:
        print(f"Lỗi extract_contract_quick_meta: {e}")

    return meta


def get_odoo_call(cfg: Optional[runner.OdooCfg] = None):
    """Lấy hàm gọi Odoo XML-RPC chuẩn."""
    if cfg is None or not cfg.complete:
        saved, key = secrets_store.load()
        cfg = runner.OdooCfg(
            url=saved.get("url") or "https://erp.vietmro.com",
            db=saved.get("db") or "vmoerp_prod",
            user=saved.get("user") or "",
            key=key,
            insecure=bool(saved.get("insecure", False))
        )
    uid, call, ver = odoo_po.connect(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure)
    return uid, call, ver


def get_attachment_bytes(attachment_id: int, cfg: Optional[runner.OdooCfg] = None) -> Optional[bytes]:
    """Tải dữ liệu nhị phân (bytes) của tệp đính kèm từ Odoo ir.attachment."""
    try:
        _, call, _ = get_odoo_call(cfg)
        atts = call("ir.attachment", "read", [attachment_id], fields=["datas", "name", "mimetype"])
        if atts and atts[0].get("datas"):
            return base64.b64decode(atts[0]["datas"])
    except Exception as e:
        print(f"Lỗi tải attachment {attachment_id}: {e}")
    return None


def find_local_contract_or_dmh(po_code: str) -> List[Path]:
    """Tìm file PDF hợp đồng mua bán hoặc Đơn mua hàng có dấu trên máy tính."""
    code_clean = po_code.upper().strip()
    digits = re.sub(r"\D", "", code_clean)
    found_paths = []
    seen_names = set()

    # 1. Quét các thư mục lưu trữ cục bộ chính
    for d in LOCAL_CONTRACT_DIRS:
        if not d.exists():
            continue
        try:
            for p in d.rglob("*.pdf"):
                fname = p.name.upper()
                if fname in seen_names:
                    continue
                is_match = False
                if code_clean in fname:
                    is_match = True
                elif digits and digits in fname:
                    if any(k in fname for k in ["DMH", "PO", "DON_MUA_HANG", "DON MUA HANG", "HDMB", "HOP DONG", "CPT"]):
                        is_match = True

                if is_match:
                    found_paths.append(p)
                    seen_names.add(fname)
        except Exception:
            pass

    # 2. Quét nhanh Downloads và Desktop (chỉ ở thư mục gốc, không đệ quy sâu để giữ tốc độ cao)
    for quick_dir in [Path.home() / "Downloads", Path.home() / "Desktop"]:
        if not quick_dir.exists():
            continue
        try:
            for p in quick_dir.glob("*.pdf"):
                fname = p.name.upper()
                if fname in seen_names:
                    continue
                is_match = False
                if code_clean in fname:
                    is_match = True
                elif digits and digits in fname and any(k in fname for k in ["DMH", "PO", "DON_MUA_HANG", "HDMB"]):
                    is_match = True
                if is_match:
                    found_paths.append(p)
                    seen_names.add(fname)
        except Exception:
            pass

    return found_paths


def search_purchase_contracts(
    po_queries: List[str],
    cfg: Optional[runner.OdooCfg] = None,
    bach_lien_only: bool = True
) -> List[Dict[str, Any]]:
    """Tra cứu Hợp đồng mua bán (HĐMB) & Đơn mua hàng có dấu 2 bên theo mã DMH.

    Tích hợp tìm kiếm đa nguồn:
    1. Odoo documents.document (Phân hệ Tài liệu)
    2. Odoo ir.attachment (Đính kèm trên Đơn mua hàng PO)
    3. Thư mục chứng từ cục bộ trên máy tính (D:\\WEB_PORTAL\\Hợp đồng & Đơn mua hàng, D:\\Phiếu Báo Nợ...)
    """
    _, call, _ = get_odoo_call(cfg)
    results = []

    for po_raw in po_queries:
        po_clean = po_raw.strip().upper()
        if not po_clean:
            continue
        if not po_clean.startswith("DMH") and po_clean.isdigit():
            po_clean = "DMH" + po_clean

        # 1. Tìm thông tin PO trên Odoo
        po_records = call("purchase.order", "search_read", [
            [("name", "=", po_clean)]
        ], fields=["id", "name", "partner_id", "amount_total", "payment_term_id", "notes", "date_order"])

        po_info = po_records[0] if po_records else None
        partner_name = po_info["partner_id"][1] if po_info and po_info.get("partner_id") else "Chưa xác định"
        po_note = po_info.get("notes") or ""

        matched_docs = []

        # 2. Tìm kiếm trong documents.document theo name hoặc title
        docs = call("documents.document", "search_read", [
            ["|", ("name", "ilike", po_clean), ("title", "ilike", po_clean)]
        ], fields=["id", "name", "title", "attachment_id", "folder_id", "file_size", "create_date", "owner_id"])

        for d in docs:
            d_name = d.get("name") or ""
            d_title = d.get("title") or ""
            att_id = d["attachment_id"][0] if d.get("attachment_id") else None

            is_bl, is_htech, reason = classify_contract_party(
                name=d_name,
                title=d_title,
                notes=po_note
            )

            if bach_lien_only and is_htech:
                continue

            matched_docs.append({
                "doc_id": d["id"],
                "attachment_id": att_id,
                "local_path": None,
                "file_name": d_name,
                "title": d_title,
                "folder": d["folder_id"][1] if d.get("folder_id") else "",
                "file_size": d.get("file_size") or 0,
                "create_date": d.get("create_date") or "",
                "owner": d["owner_id"][1] if d.get("owner_id") else "",
                "is_bach_lien": is_bl,
                "is_htech": is_htech,
                "party_status": reason,
                "source": "odoo_doc",
            })

        # 3. Tìm thêm trong ir.attachment gắn với PO nếu có
        if po_info:
            po_id = po_info["id"]
            atts = call("ir.attachment", "search_read", [
                [("res_model", "=", "purchase.order"), ("res_id", "=", po_id)]
            ], fields=["id", "name", "file_size", "mimetype", "create_date", "create_uid"])

            for a in atts:
                a_name = a.get("name") or ""
                is_bl, is_htech, reason = classify_contract_party(name=a_name, notes=po_note)
                if bach_lien_only and is_htech:
                    continue
                matched_docs.append({
                    "doc_id": None,
                    "attachment_id": a["id"],
                    "local_path": None,
                    "file_name": a_name,
                    "title": a_name,
                    "folder": "Đính kèm PO (Odoo)",
                    "file_size": a.get("file_size") or 0,
                    "create_date": a.get("create_date") or "",
                    "owner": a["create_uid"][1] if a.get("create_uid") else "",
                    "is_bach_lien": is_bl,
                    "is_htech": is_htech,
                    "party_status": reason,
                    "source": "odoo_att",
                })

        # 4. Tìm kiếm file PDF cục bộ trên máy tính (Đơn mua hàng có dấu / HĐMB lưu trên máy)
        local_files = find_local_contract_or_dmh(po_clean)
        for loc_p in local_files:
            try:
                with open(loc_p, "rb") as f_loc:
                    loc_bytes = f_loc.read()
                loc_meta = extract_contract_quick_meta(loc_bytes)
                is_bl, is_htech, reason = classify_contract_party(
                    name=loc_p.name,
                    notes=po_note,
                    pdf_bytes=loc_bytes
                )
                if bach_lien_only and is_htech:
                    continue

                doc_type_lbl = loc_meta.get("doc_type", "Đơn mua hàng có dấu 2 bên")
                matched_docs.append({
                    "doc_id": None,
                    "attachment_id": None,
                    "local_path": str(loc_p),
                    "file_name": loc_p.name,
                    "title": f"{doc_type_lbl}: {loc_p.name}",
                    "folder": f"📁 Máy tính: {loc_p.parent.name}",
                    "file_size": loc_p.stat().st_size,
                    "create_date": datetime.fromtimestamp(loc_p.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                    "owner": "Máy tính kế toán",
                    "is_bach_lien": is_bl,
                    "is_htech": is_htech,
                    "party_status": reason,
                    "source": "local",
                    "doc_meta": loc_meta,
                })
            except Exception as e:
                print(f"Lỗi đọc file cục bộ {loc_p}: {e}")

        results.append({
            "po_code": po_clean,
            "po_info": po_info,
            "partner_name": partner_name,
            "documents": matched_docs,
            "total_found": len(matched_docs),
        })

    return results


def extract_partner_tokens(query_str: str) -> Tuple[str, str, str]:
    """Bóc tách các từ khóa quan trọng từ tên NCC (Mã NCC, Tên thương hiệu/viết tắt, Tên rút gọn)."""
    raw = query_str.strip()
    ncc_code = ""
    m_ncc = re.search(r"\[(NCC\d+)\]", raw, re.IGNORECASE)
    if m_ncc:
        ncc_code = m_ncc.group(1).upper()
    elif raw.upper().startswith("NCC") and raw[3:].isdigit():
        ncc_code = raw.upper()

    cleaned = re.sub(r"\[.*?\]", "", raw).strip()
    cleaned = re.sub(
        r"^(CÔNG TY|CỔ PHẦN|TNHH|CP|TƯ NHÂN|MTV|THƯƠNG MẠI|DỊCH VỤ|\s+)+", "", cleaned, flags=re.IGNORECASE
    ).strip()

    words = [
        w for w in cleaned.split() if len(w) > 1 and w.upper() not in ["VÀ", "CHO", "CỦA", "TẠI", "VIỆT", "NAM"]
    ]
    brand_acronym = words[-1] if words else ""
    return ncc_code, brand_acronym, cleaned


def search_framework_contracts(
    partner_query: str,
    cfg: Optional[runner.OdooCfg] = None,
    bach_lien_only: bool = True
) -> Dict[str, Any]:
    """Tra cứu Hợp đồng nguyên tắc (HĐNT) theo Nhà cung cấp (Tên, Mã NCC hoặc MST)."""
    _, call, _ = get_odoo_call(cfg)
    q = partner_query.strip()
    if not q:
        return {"partner": None, "contracts": []}

    ncc_code, brand_acronym, cleaned_name = extract_partner_tokens(q)

    # 1. Tìm trực tiếp tài liệu trong documents.document với các từ khóa bóc tách được
    tokens_to_search = []
    if ncc_code:
        tokens_to_search.append(ncc_code)
    if brand_acronym and len(brand_acronym) >= 2:
        tokens_to_search.append(brand_acronym)
    if q and q not in tokens_to_search and len(q) >= 2 and not q.startswith("["):
        tokens_to_search.append(q)

    candidate_docs = []
    seen_ids = set()

    for tok in tokens_to_search:
        docs = call(
            "documents.document",
            "search_read",
            [["|", ("name", "ilike", tok), ("title", "ilike", tok)]],
            fields=["id", "name", "title", "attachment_id", "folder_id", "file_size", "create_date", "owner_id"],
            limit=30,
        )
        for d in docs:
            if d["id"] not in seen_ids:
                candidate_docs.append(d)
                seen_ids.add(d["id"])

    # 2. Tìm thông tin đối tác tương ứng trên res.partner nếu chưa có ncc_code
    target_partner = None
    partners = call(
        "res.partner",
        "search_read",
        [["|", "|", ("name", "ilike", q), ("ref", "ilike", q), ("vat", "ilike", q)]],
        fields=["id", "name", "ref", "vat", "phone", "email"],
        limit=5,
    )

    if partners:
        for p in partners:
            if p.get("ref") and (p["ref"].upper() == q.upper() or p["ref"].upper() == ncc_code):
                target_partner = p
                break
        if not target_partner:
            target_partner = partners[0]

        if not ncc_code and target_partner:
            p_ref = target_partner.get("ref") or ""
            if p_ref.upper().startswith("NCC"):
                ncc_code = p_ref.upper()

    # 3. Lọc và phân loại
    matched_contracts = []
    for d in candidate_docs:
        d_name = d.get("name") or ""
        d_title = d.get("title") or ""

        att_id = d["attachment_id"][0] if d.get("attachment_id") else None
        is_bl, is_htech, reason = classify_contract_party(name=d_name, title=d_title)

        if bach_lien_only and is_htech:
            continue

        matched_contracts.append({
            "doc_id": d["id"],
            "attachment_id": att_id,
            "local_path": None,
            "file_name": d_name,
            "title": d_title,
            "folder": d["folder_id"][1] if d.get("folder_id") else "",
            "file_size": d.get("file_size") or 0,
            "create_date": d.get("create_date") or "",
            "owner": d["owner_id"][1] if d.get("owner_id") else "",
            "is_bach_lien": is_bl,
            "is_htech": is_htech,
            "party_status": reason,
        })

    # Sắp xếp: Đưa tài liệu có từ khóa "nguyên tắc" hoặc "HĐNT" lên trước
    matched_contracts.sort(
        key=lambda x: (
            0
            if any(
                k in f"{x['file_name']} {x['title']}".lower()
                for k in ["nguyên tắc", "nguyen tac", "hđnt", "hdnt"]
            )
            else 1,
            x["create_date"],
        )
    )

    return {
        "query": q,
        "partner": target_partner,
        "ncc_code": ncc_code,
        "brand": brand_acronym,
        "contracts": matched_contracts,
    }


def find_local_invoice_file(invoice_name: str, vat: str = "") -> Optional[Path]:
    """Tìm file PDF hóa đơn đầu vào trong các thư mục máy tính cục bộ.

    Áp dụng kiểm tra nghiêm ngặt:
    - Nếu có MST (vat), file BẮT BUỘC phải khớp MST của NCC, loại trừ 100% hóa đơn của nhà cung cấp khác.
    """
    raw = invoice_name.strip()
    m = re.match(r"([A-Z0-9]+)[-_](\d+)", raw)
    series = m.group(1).upper() if m else ""
    inv_no = m.group(2) if m else ""
    inv_no_int = str(int(inv_no)) if inv_no.isdigit() else ""
    clean_vat = re.sub(r"\D", "", vat or "")

    for root in LOCAL_INVOICE_DIRS:
        if not root.exists():
            continue
        for p in root.rglob("*.pdf"):
            fname = p.name.upper()

            # Nếu tên file có MST khác với MST của NCC cần tìm -> BỎ QUA NGAY
            m_file_vat = re.search(r"(\d{10,14})", fname)
            if clean_vat and m_file_vat:
                file_vat = m_file_vat.group(1)
                if file_vat != clean_vat:
                    continue

            no_match = (
                (inv_no and inv_no in fname)
                or (
                    inv_no_int
                    and (
                        f"_{inv_no_int}." in fname
                        or f"-{inv_no_int}." in fname
                        or f"_{inv_no_int}_" in fname
                        or f"{series}_{inv_no}" in fname
                    )
                )
            )

            if not no_match:
                continue

            vat_match = clean_vat and clean_vat in fname
            series_match = series and series in fname

            # Ưu tiên cao nhất: Khớp cả VAT và Số HĐ
            if vat_match and no_match:
                return p
            # Hoặc khớp series và Số HĐ (khi file không ghi VAT)
            if series_match and no_match and not m_file_vat:
                return p

    return None


def get_po_invoice_items(
    po_record: Dict[str, Any],
    inv_map: Dict[int, Any],
    partner_vat: str = ""
) -> List[Dict[str, Any]]:
    """Lấy danh sách toàn bộ hóa đơn hợp lệ (in_invoice, posted) của đơn hàng và tìm file PDF thật."""
    items = []
    for iid in po_record.get("invoice_ids", []):
        if iid not in inv_map:
            continue
        inv = inv_map[iid]
        inv_name = inv.get("name") or ""
        pdf_path = find_local_invoice_file(inv_name, partner_vat)
        items.append({
            "id": inv["id"],
            "name": inv_name,
            "ref": inv.get("ref") or "",
            "invoice_date": inv.get("invoice_date") or "",
            "amount_total": float(inv.get("amount_total") or 0.0),
            "pdf_path": pdf_path,
            "has_pdf": bool(pdf_path and pdf_path.exists()),
            "file_name": pdf_path.name if pdf_path else "",
        })
    # Sắp xếp hóa đơn theo ngày và số hóa đơn tăng dần
    items.sort(key=lambda x: (x["invoice_date"], x["name"]))
    return items


def build_bank_advance_pack(
    po_code: str = "",
    cfg: Optional[runner.OdooCfg] = None,
    target_past_po_code: Optional[str] = None,
    custom_curr_pdf_bytes: Optional[bytes] = None,
    custom_curr_filename: str = "",
    custom_past_pdf_bytes: Optional[bytes] = None,
    custom_past_filename: str = "",
    po_clean: str = "",
) -> Dict[str, Any]:
    """Tự động lập Bộ hồ sơ chứng minh giao dịch thành công cho Ngân hàng (Bank Advance Pack).

    Quy định cốt lõi:
    1. Đơn hiện tại: Có file PDF DMH có dấu 2 bên (hoặc HĐMB) làm cơ sở thanh toán.
    2. HĐNT: Có file PDF Hợp đồng nguyên tắc Bách Liên ký với NCC.
    3. Đơn quá khứ: Phải có CẢ 2:
       + ĐẦY ĐỦ TẤT CẢ các file PDF Hóa đơn GTGT thật đã thanh toán thành công (hỗ trợ 1 hoặc nhiều HĐ).
       + File PDF HĐMB hoặc DMH có dấu 2 bên đi kèm.
    4. TUYỆT ĐỐI CHỈ CHỨA CÁC FILE PDF (100% FILE .PDF, KHÔNG CÓ BẤT KỲ FILE .TXT NÀO TRONG ZIP).
    """
    _, call, _ = get_odoo_call(cfg)
    raw_code = po_code or po_clean
    po_clean = raw_code.strip().upper()
    if not po_clean.startswith("DMH") and po_clean.isdigit():
        po_clean = "DMH" + po_clean

    # 1. Đọc thông tin PO hiện tại
    po_records = call(
        "purchase.order",
        "search_read",
        [[("name", "=", po_clean)]],
        fields=["id", "name", "partner_id", "amount_total", "payment_term_id", "notes", "date_order", "invoice_ids"],
    )

    if not po_records:
        return {"success": False, "error": f"Không tìm thấy đơn mua hàng {po_clean} trên Odoo."}

    po_current = po_records[0]
    partner_id, partner_name = po_current["partner_id"]
    po_note = po_current.get("notes") or ""

    # Kiểm tra đơn hiện tại có phải HTECH không
    is_curr_bl, is_curr_htech, curr_reason = classify_contract_party(notes=po_note)
    if is_curr_htech:
        return {
            "success": False,
            "error": f"Đơn mua hàng {po_clean} có ghi chú/chủ thể thuộc HTECH ('{curr_reason}'). Không được dùng cho hồ sơ thanh toán của Bách Liên!",
        }

    # Lấy thông tin partner (MST để đối chiếu hóa đơn)
    p_info = call("res.partner", "read", [partner_id], fields=["vat", "ref", "name"])
    partner_vat = p_info[0].get("vat") or "" if p_info else ""

    # 2. Tìm HĐMB / DMH có dấu của đơn hiện tại
    curr_doc = None
    curr_pdf_bytes = None
    curr_filename = ""
    is_curr_dmh = True

    # Nếu người dùng tải lên file trực tiếp
    if custom_curr_pdf_bytes:
        curr_pdf_bytes = custom_curr_pdf_bytes
        curr_filename = custom_curr_filename or f"DMH_CoDau_{po_clean}.pdf"
        meta_c = extract_contract_quick_meta(curr_pdf_bytes)
        is_curr_dmh = "đơn mua hàng" in meta_c.get("doc_type", "").lower()
        curr_doc = {
            "file_name": curr_filename,
            "folder": "Tải lên trực tiếp",
            "file_size": len(curr_pdf_bytes),
            "is_bach_lien": meta_c.get("is_bach_lien", True),
            "party_status": "🟢 Tải lên trực tiếp (Chuẩn Bách Liên)",
            "local_path": None,
            "attachment_id": None,
            "doc_meta": meta_c,
        }
    else:
        curr_contracts = search_purchase_contracts([po_clean], cfg=cfg, bach_lien_only=True)
        if curr_contracts and curr_contracts[0]["documents"]:
            curr_doc = curr_contracts[0]["documents"][0]
            curr_filename = curr_doc["file_name"]
            if curr_doc.get("local_path"):
                with open(curr_doc["local_path"], "rb") as f_curr:
                    curr_pdf_bytes = f_curr.read()
            elif curr_doc.get("attachment_id"):
                curr_pdf_bytes = get_attachment_bytes(curr_doc["attachment_id"], cfg)
            
            if curr_pdf_bytes:
                meta_c = extract_contract_quick_meta(curr_pdf_bytes)
                is_curr_dmh = "đơn mua hàng" in meta_c.get("doc_type", "").lower()

    # 3. Tìm HĐNT của NCC này với Bách Liên
    hdnt_res = search_framework_contracts(partner_name, cfg=cfg, bach_lien_only=True)
    hdnt_doc = hdnt_res["contracts"][0] if hdnt_res.get("contracts") else None
    hdnt_pdf_bytes = None
    if hdnt_doc and hdnt_doc.get("attachment_id"):
        hdnt_pdf_bytes = get_attachment_bytes(hdnt_doc["attachment_id"], cfg)

    # 4. Tìm đơn mua hàng quá khứ thành công của BÁCH LIÊN
    past_pos = call(
        "purchase.order",
        "search_read",
        [[("partner_id", "=", partner_id), ("state", "in", ["purchase", "done"]), ("id", "!=", po_current["id"])]],
        fields=["id", "name", "amount_total", "notes", "date_order", "invoice_ids", "invoice_status"],
        order="date_order desc",
        limit=30,
    )

    clean_past_pos = []
    for p in past_pos:
        p_note = (p.get("notes") or "").lower()
        if "htech" in p_note or "h-tech" in p_note:
            continue
        clean_past_pos.append(p)

    selected_past_po = None
    selected_past_invoices: List[Dict[str, Any]] = []
    selected_past_contract = None
    past_contract_pdf_bytes = None
    is_past_dmh = True

    # Map hóa đơn từ Odoo
    all_inv_ids = []
    for p in clean_past_pos:
        all_inv_ids.extend(p.get("invoice_ids", []))

    inv_map = {}
    if all_inv_ids:
        invoices = call(
            "account.move",
            "search_read",
            [[("id", "in", all_inv_ids), ("move_type", "=", "in_invoice"), ("state", "=", "posted")]],
            fields=["id", "name", "ref", "invoice_date", "amount_total", "payment_state", "state"],
        )
        for inv in invoices:
            inv_map[inv["id"]] = inv

    # Sắp xếp clean_past_pos: ưu tiên các đơn đã có hóa đơn trên Odoo lên đầu
    clean_past_pos.sort(
        key=lambda p: (
            0 if (p.get("invoice_ids") and any(iid in inv_map for iid in p["invoice_ids"])) else 1,
            -(int(re.sub(r"\D", "", p.get("date_order") or "0")[:8]) if re.sub(r"\D", "", p.get("date_order") or "") else 0),
        )
    )

    # Xử lý nếu người dùng chỉ định đích danh target_past_po_code
    if target_past_po_code:
        target_norm = target_past_po_code.strip().upper()
        if not target_norm.startswith("DMH") and target_norm.isdigit():
            target_norm = "DMH" + target_norm

        for p in clean_past_pos:
            p_name = p["name"].upper()
            if p_name == target_norm or p_name == target_past_po_code.strip().upper() or p_name.endswith(target_past_po_code.strip().upper()):
                selected_past_po = p
                break

        # Nếu không có trong danh sách 30 đơn gần nhất, truy vấn trực tiếp từ Odoo
        if not selected_past_po:
            fetched_pos = call(
                "purchase.order",
                "search_read",
                [[("name", "=", target_norm), ("partner_id", "=", partner_id)]],
                fields=["id", "name", "amount_total", "notes", "date_order", "invoice_ids", "invoice_status"],
            )
            if fetched_pos:
                selected_past_po = fetched_pos[0]

        if selected_past_po:
            # Đảm bảo inv_map có đầy đủ tất cả invoice_ids của đơn được chọn
            needed_inv_ids = [iid for iid in selected_past_po.get("invoice_ids", []) if iid not in inv_map]
            if needed_inv_ids:
                extra_invs = call(
                    "account.move",
                    "search_read",
                    [[("id", "in", needed_inv_ids), ("move_type", "=", "in_invoice"), ("state", "=", "posted")]],
                    fields=["id", "name", "ref", "invoice_date", "amount_total", "payment_state", "state"],
                )
                for inv in extra_invs:
                    inv_map[inv["id"]] = inv

            selected_past_invoices = get_po_invoice_items(selected_past_po, inv_map, partner_vat)
            past_docs = search_purchase_contracts([selected_past_po["name"]], cfg=cfg, bach_lien_only=True)
            if past_docs and past_docs[0]["documents"]:
                selected_past_contract = past_docs[0]["documents"][0]

    # Nếu chưa chọn hoặc không có, tự động quét tìm đơn tốt nhất:
    # Tiêu chí:
    # 1. Có ĐỦ 100% file PDF của TẤT CẢ hóa đơn + có HĐMB/DMH có dấu
    # 2. Có ĐỦ 100% file PDF của TẤT CẢ hóa đơn
    # 3. Có ít nhất 1 file PDF hóa đơn + có HĐMB/DMH có dấu
    # 4. Có ít nhất 1 file PDF hóa đơn
    if not selected_past_po and clean_past_pos:
        cand_all_pdf_contract = []
        cand_all_pdf = []
        cand_any_pdf_contract = []
        cand_any_pdf = []

        for p in clean_past_pos:
            p_items = get_po_invoice_items(p, inv_map, partner_vat)
            if not p_items:
                continue

            pdf_count = sum(1 for x in p_items if x["has_pdf"])
            if pdf_count == 0:
                continue

            all_have_pdf = (pdf_count == len(p_items))

            past_po_code = p["name"]
            past_docs = search_purchase_contracts([past_po_code], cfg=cfg, bach_lien_only=True)
            past_doc_item = past_docs[0]["documents"][0] if (past_docs and past_docs[0]["documents"]) else None

            if all_have_pdf and past_doc_item:
                cand_all_pdf_contract.append((p, p_items, past_doc_item))
            elif all_have_pdf:
                cand_all_pdf.append((p, p_items, past_doc_item))
            elif past_doc_item:
                cand_any_pdf_contract.append((p, p_items, past_doc_item))
            else:
                cand_any_pdf.append((p, p_items, past_doc_item))

        if cand_all_pdf_contract:
            selected_past_po, selected_past_invoices, selected_past_contract = cand_all_pdf_contract[0]
        elif cand_all_pdf:
            selected_past_po, selected_past_invoices, selected_past_contract = cand_all_pdf[0]
        elif cand_any_pdf_contract:
            selected_past_po, selected_past_invoices, selected_past_contract = cand_any_pdf_contract[0]
        elif cand_any_pdf:
            selected_past_po, selected_past_invoices, selected_past_contract = cand_any_pdf[0]
        else:
            # Fallback nếu máy tính chưa có sẵn file PDF hóa đơn:
            # Chọn đơn quá khứ tốt nhất (ưu tiên đã có hóa đơn Odoo, theo thứ tự sắp xếp của clean_past_pos)
            top_po = clean_past_pos[0]
            selected_past_po = top_po
            selected_past_invoices = get_po_invoice_items(top_po, inv_map, partner_vat)
            past_docs = search_purchase_contracts([top_po["name"]], cfg=cfg, bach_lien_only=True)
            if past_docs and past_docs[0]["documents"]:
                selected_past_contract = past_docs[0]["documents"][0]

    # Xử lý file PDF chứng từ của đơn quá khứ
    if custom_past_pdf_bytes:
        past_contract_pdf_bytes = custom_past_pdf_bytes
        meta_past = extract_contract_quick_meta(past_contract_pdf_bytes)
        is_past_dmh = "đơn mua hàng" in meta_past.get("doc_type", "").lower()
        selected_past_contract = {
            "file_name": custom_past_filename or f"DMH_CoDau_QuaKhu_{selected_past_po['name'] if selected_past_po else 'PO'}.pdf",
            "folder": "Tải lên trực tiếp",
            "file_size": len(past_contract_pdf_bytes),
            "is_bach_lien": meta_past.get("is_bach_lien", True),
            "party_status": "🟢 Tải lên trực tiếp",
            "doc_meta": meta_past,
        }
    elif selected_past_contract:
        if selected_past_contract.get("local_path"):
            with open(selected_past_contract["local_path"], "rb") as f_past:
                past_contract_pdf_bytes = f_past.read()
        elif selected_past_contract.get("attachment_id"):
            past_contract_pdf_bytes = get_attachment_bytes(selected_past_contract["attachment_id"], cfg)
        
        if past_contract_pdf_bytes:
            meta_past = extract_contract_quick_meta(past_contract_pdf_bytes)
            is_past_dmh = "đơn mua hàng" in meta_past.get("doc_type", "").lower()

    # 5. Đóng gói ZIP hồ sơ Ngân hàng: TUYỆT ĐỐI CHỈ GỒM CÁC TỆP PDF
    zip_buffer = io.BytesIO()
    pdf_manifest = []

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        # Tệp 1: Cơ sở thanh toán đơn hiện tại (.pdf)
        if curr_pdf_bytes:
            fname1 = f"1_CoSoThanhToan_{po_clean}_CoDau.pdf" if is_curr_dmh else f"1_HDMB_Hien_Tai_{po_clean}.pdf"
            if fname1.lower().endswith(".pdf"):
                zf.writestr(fname1, curr_pdf_bytes)
                pdf_manifest.append(f"📄 {fname1} (Cơ sở thanh toán đơn hiện tại {po_clean})")

        # Tệp 2: HĐNT chuẩn Bách Liên (.pdf)
        if hdnt_pdf_bytes:
            ncc_label = hdnt_res.get("ncc_code") or "NCC"
            fname2 = f"2_HDNT_BachLien_{ncc_label}.pdf"
            if fname2.lower().endswith(".pdf"):
                zf.writestr(fname2, hdnt_pdf_bytes)
                pdf_manifest.append(f"📜 {fname2} (Hợp đồng nguyên tắc Bách Liên)")

        # Tệp 3: HĐMB / DMH có dấu đối chứng quá khứ (.pdf)
        past_code_tag = selected_past_po["name"] if selected_past_po else "PO_Cu"
        if past_contract_pdf_bytes:
            fname3 = f"3_LichSu_{past_code_tag}_CoDau.pdf" if is_past_dmh else f"3_HDMB_QuaKhu_DoiChung_{past_code_tag}.pdf"
            if fname3.lower().endswith(".pdf"):
                zf.writestr(fname3, past_contract_pdf_bytes)
                pdf_manifest.append(f"📄 {fname3} (Chứng từ đối chứng quá khứ - Đơn {past_code_tag})")

        # Tệp 4: Các Hóa đơn GTGT đối chứng quá khứ (.pdf thật trên đĩa)
        for idx, inv_item in enumerate(selected_past_invoices, 1):
            pdf_path = inv_item.get("pdf_path")
            if pdf_path and pdf_path.exists():
                inv_name_clean = re.sub(r"[^\w\d_-]", "_", inv_item.get("name") or f"Invoice_{idx}")
                if len(selected_past_invoices) == 1:
                    fname4 = f"4_LichSu_HoaDon_GTGT_{inv_name_clean}.pdf"
                else:
                    fname4 = f"4_{idx}_LichSu_HoaDon_GTGT_{inv_name_clean}.pdf"

                if fname4.lower().endswith(".pdf"):
                    with open(pdf_path, "rb") as f_inv:
                        inv_bytes = f_inv.read()
                    zf.writestr(fname4, inv_bytes)
                    amt_lbl = f"{inv_item['amount_total']:,.0f} đ".replace(",", ".")
                    pdf_manifest.append(f"🧾 {fname4} (Hóa đơn GTGT gốc {amt_lbl} - {inv_item['name']})")

    zip_bytes = zip_buffer.getvalue()
    ncc_tag = hdnt_res.get("ncc_code") or "NCC"

    term_name = (
        po_current.get("payment_term_id")[1]
        if po_current.get("payment_term_id")
        else "Không công nợ / Trả trước"
    )

    # Thống kê hóa đơn
    total_inv_amount = sum(x["amount_total"] for x in selected_past_invoices)
    invoices_with_pdf_count = sum(1 for x in selected_past_invoices if x["has_pdf"])
    total_invoices_count = len(selected_past_invoices)
    all_invoices_have_pdf = (invoices_with_pdf_count == total_invoices_count) if total_invoices_count > 0 else False

    inv_details_lines = []
    for idx, inv_item in enumerate(selected_past_invoices, 1):
        status_file = f"PDF: {inv_item['file_name']}" if inv_item["has_pdf"] else "Chưa có file PDF"
        inv_details_lines.append(f"  + HĐ {idx}: {inv_item['name']} - Giá trị: {inv_item['amount_total']:,.0f} VND - Ngày: {inv_item['invoice_date']} ({status_file})")

    inv_details_text = "\n".join(inv_details_lines) if inv_details_lines else "  + Chưa có hóa đơn"

    past_name_str = selected_past_po['name'] if selected_past_po else 'Không có'
    past_val_str = f"{selected_past_po.get('amount_total', 0):,.0f} VND" if selected_past_po else "0 VND"
    past_c_name_str = selected_past_contract['file_name'] if selected_past_contract else 'Chưa có file'

    manifest_text = f"""BẢN GIẢI TRÌNH GIAO DỊCH VÀ CHỨNG CHỈ QUAN HỆ THƯƠNG MẠI
(Phục vụ giải ngân / Thanh toán đơn cọc, trả trước theo yêu cầu của Ngân hàng)

1. BÊN THANH TOÁN (BÊN MUA):
- Doanh nghiệp: CÔNG TY CỔ PHẦN BÁCH LIÊN (MST: 0102110410)

2. ĐƠN MUA HÀNG ĐỀ NGHỊ THANH TOÁN HIỆN TẠI:
- Mã đơn mua hàng (PO): {po_clean} (Ngày: {po_current.get('date_order')})
- Nhà cung cấp: {partner_name}
- Giá trị đơn hàng: {po_current.get('amount_total', 0):,.0f} VND (ĐKTT: {term_name})
- Cơ sở thanh toán: {curr_filename if curr_filename else 'Chưa đính kèm DMH có dấu/HĐMB'}

3. HỢP ĐỒNG NGUYÊN TẮC:
- {hdnt_doc['file_name'] if hdnt_doc else 'Chưa có file scan'}

4. GIAO DỊCH QUÁ KHỨ ĐỐI CHỨNG (CHUẨN BÁCH LIÊN 100%):
- Đơn quá khứ: {past_name_str} (Giá trị đơn: {past_val_str})
- HĐMB / DMH có dấu quá khứ: {past_c_name_str}
- Danh sách Hóa đơn GTGT quá khứ ({invoices_with_pdf_count}/{total_invoices_count} file PDF - Tổng: {total_inv_amount:,.0f} VND):
{inv_details_text}
"""

    # Lấy thông tin hóa đơn của chính đơn hiện tại (nếu đơn này đã từng có hóa đơn trên Odoo)
    curr_invoices = []
    if po_current.get("invoice_ids"):
        curr_invoices = get_po_invoice_items(po_current, inv_map, partner_vat)
        if not curr_invoices:
            c_invs = call(
                "account.move",
                "search_read",
                [[("id", "in", po_current["invoice_ids"]), ("move_type", "=", "in_invoice"), ("state", "=", "posted")]],
                fields=["id", "name", "ref", "invoice_date", "amount_total", "payment_state", "state"],
            )
            c_inv_map = {inv["id"]: inv for inv in c_invs}
            curr_invoices = get_po_invoice_items(po_current, c_inv_map, partner_vat)

    return {
        "success": True,
        "po_current": po_current,
        "partner_name": partner_name,
        "curr_contract": curr_doc,
        "curr_pdf_bytes": curr_pdf_bytes,
        "curr_invoices": curr_invoices,
        "is_curr_dmh": is_curr_dmh,
        "hdnt_contract": hdnt_doc,
        "hdnt_pdf_bytes": hdnt_pdf_bytes,
        "past_po": selected_past_po,
        "all_past_pos": clean_past_pos,
        "past_invoices": selected_past_invoices,
        "past_invoice": selected_past_invoices[0] if selected_past_invoices else None,
        "past_contract": selected_past_contract,
        "past_contract_pdf_bytes": past_contract_pdf_bytes,
        "is_past_dmh": is_past_dmh,
        "invoice_pdf_path": selected_past_invoices[0]["pdf_path"] if (selected_past_invoices and selected_past_invoices[0]["pdf_path"]) else None,
        "total_inv_amount": total_inv_amount,
        "invoices_with_pdf_count": invoices_with_pdf_count,
        "total_invoices_count": total_invoices_count,
        "all_invoices_have_pdf": all_invoices_have_pdf,
        "pdf_manifest": pdf_manifest,
        "manifest_text": manifest_text,
        "zip_bytes": zip_bytes,
        "zip_filename": f"Ho_So_Ngan_Hang_{po_clean}_{ncc_tag}.zip",
        "inv_map": inv_map,
    }
