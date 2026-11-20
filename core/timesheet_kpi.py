# -*- coding: utf-8 -*-
"""Module: Tự động tổng hợp số liệu thanh toán và tạo Báo cáo công việc hằng ngày (Chấm công / KPI) trên Odoo.

1. Quét thư mục D:\\Phiếu Báo Nợ\\dd.mm.yy để đếm số đơn DMH (kể cả các file ghép mã như 105270_102814_102484).
2. Tra cứu Odoo để tính tổng giá trị thanh toán (VND) và tự nhận diện đơn hàng gấp (ghi chú có chữ "gấp").
3. Tạo và submit Báo cáo công việc (hr.timesheet.sheet & account.analytic.line) trực tiếp lên Odoo.
"""
import datetime as dt
import json
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from core import odoo_po, runner

DEFAULT_FOLDER = Path(r"D:\Phiếu Báo Nợ")
PROJECT_ID = 2728  # [PJ2728] Công việc hàng ngày nhóm kế toán thanh toán
TASK_DMH = 22011   # [PT22011] Gửi UNC, trả đơn mua cho pur
TASK_GAP = 22044   # [PT22044] Thanh toán đơn hàng gấp
TASK_KHOP = 22015  # [PT22015] Chốt khớp số dư giữa misa và ngân hàng/quỹ hàng ngày
TASK_OTHER = 22013 # [PT22013] Các công việc khác
PRODUCT_HOURS_ID = 114  # [KPI114] Số giờ làm việc

CACHE_DIR = Path(__file__).resolve().parent.parent / ".cache"
CACHE_FILE = CACHE_DIR / "pbn_cache.json"

_disk_cache_parsed: Optional[Dict[str, Any]] = None
_disk_cache_mtime: float = 0.0


def _load_disk_cache() -> Dict[str, Any]:
    global _disk_cache_parsed, _disk_cache_mtime
    if not CACHE_FILE.exists():
        _disk_cache_parsed = {}
        _disk_cache_mtime = 0.0
        return _disk_cache_parsed
    try:
        cur_mtime = CACHE_FILE.stat().st_mtime
        if _disk_cache_parsed is not None and cur_mtime == _disk_cache_mtime:
            return _disk_cache_parsed
        _disk_cache_parsed = json.loads(CACHE_FILE.read_text(encoding="utf-8"))
        _disk_cache_mtime = cur_mtime
        return _disk_cache_parsed
    except Exception:
        return _disk_cache_parsed if _disk_cache_parsed is not None else {}


def _save_disk_cache(data: Dict[str, Any]) -> None:
    global _disk_cache_parsed, _disk_cache_mtime
    try:
        CACHE_DIR.mkdir(exist_ok=True)
        CACHE_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        _disk_cache_parsed = data
        _disk_cache_mtime = CACHE_FILE.stat().st_mtime
    except Exception:
        pass


def format_folder_date(target_date: dt.date) -> str:
    """Format ngày sang định dạng tên thư mục: dd.mm.yy (ví dụ: 22.10.26)."""
    return target_date.strftime("%d.%m.") + target_date.strftime("%y")


# Cache in-memory để tối ưu tốc độ load lại trang Streamlit
_daily_cache: Dict[Tuple[str, int, float], Dict[str, Any]] = {}


def parse_pdf_transaction(file_path: Path) -> Dict[str, Any]:
    """Trích xuất tài khoản nguồn, pháp nhân và số tiền thực chi chính xác từ file PDF phiếu báo nợ ngân hàng."""
    try:
        from pypdf import PdfReader
        reader = PdfReader(file_path)
        if not reader.pages:
            return {"account": "030-MSB", "account_name": "TK 030 (MSB)", "entity": "BLIEN", "amount": 0.0}
        txt = reader.pages[0].extract_text() or ""
        txt_up = txt.upper()

        # 1. Nhận diện tài khoản ngân hàng & Pháp nhân
        account = "030-MSB"
        account_name = "TK 030 (MSB)"
        entity = "BLIEN"

        if "03001010124882" in txt:
            account = "030-MSB"
            account_name = "TK 030 (MSB)"
            entity = "BLIEN"
        elif "19029393616996" in txt or "ANH DUC GLASS" in txt_up or "ANH ĐỨC GLASS" in txt_up:
            account = "ADG-TCB"
            account_name = "ADG (Techcombank)"
            entity = "ADG"
        elif "19029780266669" in txt or "19129780266019" in txt or "HTECH" in txt_up:
            account = "HTECH-TCB"
            account_name = "HTECH (Techcombank)"
            entity = "HTECH"
        elif "951486868" in txt or "MBBANK" in txt_up or "QUÂN ĐỘI" in txt_up:
            account = "MBBANK"
            account_name = "MBBank"
            entity = "BLIEN"
        elif "13820587297015" in txt:
            account = "BLIEN-TCB"
            account_name = "Bách Liên (Techcombank)"
            entity = "BLIEN"

        # 2. Trích xuất số tiền thực chi trên phiếu báo nợ
        amt = 0.0
        # Format MSB: Tổng số tiền GHI NỢ/Total Debit Amount: 1,782,000
        m_msb = re.search(r"Tổng số tiền GHI NỢ/Total Debit Amount:\s*([0-9,.]+)", txt)
        if m_msb:
            amt = float(m_msb.group(1).replace(",", ""))
        else:
            # Format Techcombank: - 4,158,000 0 - 4,158,000
            m_tcb = re.search(r"-\s*([0-9,.]+)\s+[0-9,.]+\s+-\s*([0-9,.]+)", txt)
            if m_tcb:
                amt = float(m_tcb.group(1).replace(",", ""))
            else:
                m_tcb2 = re.search(r"-\s*([0-9,.]+)\s*VND", txt)
                if m_tcb2:
                    amt = float(m_tcb2.group(1).replace(",", ""))
                else:
                    # Format MBBank: 1,410,000 VND
                    m_mb = re.search(r"([0-9,.]+)\s*VND", txt)
                    if m_mb:
                        amt = float(m_mb.group(1).replace(",", ""))

        return {
            "account": account,
            "account_name": account_name,
            "entity": entity,
            "amount": amt,
        }
    except Exception:
        return {"account": "030-MSB", "account_name": "TK 030 (MSB)", "entity": "BLIEN", "amount": 0.0}


def detect_pdf_entity(file_path: Path) -> str:
    """Đọc trang đầu của file PDF phiếu báo nợ để nhận diện pháp nhân thanh toán."""
    return parse_pdf_transaction(file_path)["entity"]


def extract_dmh_details(folder_path: Path) -> Dict[str, Any]:
    """Quét thư mục ngày và trích xuất chi tiết:
    - Danh sách mã DMH (kể cả file ghép mã)
    - Phân loại đơn Sáng (trước 12h) và Chiều (từ 12h trở đi)
    - Trích xuất chính xác số tiền thực chi và tài khoản trích nợ từ từng phiếu báo nợ PDF
    - Nhận diện pháp nhân thanh toán (Bách Liên, Anh Đức Glass [ADG], HTECH).
    """
    if not folder_path.exists() or not folder_path.is_dir():
        return {
            "file_count": 0,
            "all_codes": [],
            "unique_codes": [],
            "morning_count": 0,
            "afternoon_count": 0,
            "morning_codes": [],
            "afternoon_codes": [],
            "code_metadata": {},
            "entity_counts": {"BLIEN": 0, "ADG": 0, "HTECH": 0},
            "total_payment_amount": 0.0,
            "entity_payment_amounts": {"BLIEN": 0.0, "ADG": 0.0, "HTECH": 0.0},
            "account_payment_amounts": {},
            "account_counts": {},
        }

    files = [folder_path / f for f in os.listdir(folder_path) if f.lower().endswith(".pdf")]
    if not files:
        return {
            "file_count": 0,
            "all_codes": [],
            "unique_codes": [],
            "morning_count": 0,
            "afternoon_count": 0,
            "morning_codes": [],
            "afternoon_codes": [],
            "code_metadata": {},
            "entity_counts": {"BLIEN": 0, "ADG": 0, "HTECH": 0},
            "total_payment_amount": 0.0,
            "entity_payment_amounts": {"BLIEN": 0.0, "ADG": 0.0, "HTECH": 0.0},
            "account_payment_amounts": {},
            "account_counts": {},
        }

    latest_mtime = max(f.stat().st_mtime for f in files)
    folder_name = folder_path.name
    cache_key = (str(folder_path), len(files), latest_mtime)

    # 1. Kiểm tra cache RAM
    if cache_key in _daily_cache:
        return _daily_cache[cache_key]

    # 2. Kiểm tra cache lưu đĩa (chạy cực nhanh, không đọc lại file PDF cũ)
    disk_data = _load_disk_cache()
    if folder_name in disk_data:
        cached_entry = disk_data[folder_name]
        if cached_entry.get("file_count") == len(files) and abs(cached_entry.get("latest_mtime", 0) - latest_mtime) < 1.0:
            _daily_cache[cache_key] = cached_entry
            return cached_entry

    all_codes: List[str] = []
    morning_codes: List[str] = []
    afternoon_codes: List[str] = []
    code_metadata: Dict[str, Dict[str, Any]] = {}
    entity_counts: Dict[str, int] = {"BLIEN": 0, "ADG": 0, "HTECH": 0}
    total_payment_amount = 0.0
    entity_payment_amounts: Dict[str, float] = {"BLIEN": 0.0, "ADG": 0.0, "HTECH": 0.0}
    account_payment_amounts: Dict[str, float] = {}
    account_counts: Dict[str, int] = {}

    for f in files:
        mtime = dt.datetime.fromtimestamp(f.stat().st_mtime)
        is_morning = mtime.time() < dt.time(12, 0)
        session = "sang" if is_morning else "chieu"

        # Trích xuất dữ liệu chi tiết từ phiếu báo nợ PDF
        tx = parse_pdf_transaction(f)
        entity = tx["entity"]
        account = tx["account"]
        account_name = tx["account_name"]
        file_amount = tx["amount"]

        total_payment_amount += file_amount
        entity_payment_amounts[entity] = entity_payment_amounts.get(entity, 0.0) + file_amount
        account_payment_amounts[account] = account_payment_amounts.get(account, 0.0) + file_amount
        account_counts[account] = account_counts.get(account, 0) + 1

        stem = f.stem
        file_codes: List[str] = []
        for part in stem.split("_"):
            m = re.search(r"\b(?:DMH)?(\d{5,7})\b", part, re.IGNORECASE)
            if m:
                code = m.group(1)
                if len(code) == 7:
                    code = code[:6]
                file_codes.append(code)

        num_codes_in_file = len(file_codes) or 1
        per_code_amount = file_amount / num_codes_in_file

        for code in file_codes:
            all_codes.append(code)
            if is_morning:
                morning_codes.append(code)
            else:
                afternoon_codes.append(code)

            code_metadata[code] = {
                "session": session,
                "session_label": "☀️ Sáng" if is_morning else "🌙 Chiều",
                "entity": entity,
                "account": account,
                "account_name": account_name,
                "amount": per_code_amount,
                "file_amount": file_amount,
                "file_name": f.name,
                "mtime": mtime,
            }
            entity_counts[entity] = entity_counts.get(entity, 0) + 1

    unique_codes = sorted(list(set(all_codes)))
    res = {
        "file_count": len(files),
        "all_codes": all_codes,
        "unique_codes": unique_codes,
        "morning_count": len(morning_codes),
        "afternoon_count": len(afternoon_codes),
        "morning_codes": morning_codes,
        "afternoon_codes": afternoon_codes,
        "code_metadata": code_metadata,
        "entity_counts": entity_counts,
        "total_payment_amount": total_payment_amount,
        "entity_payment_amounts": entity_payment_amounts,
        "account_payment_amounts": account_payment_amounts,
        "account_counts": account_counts,
    }
    _daily_cache[cache_key] = res
    disk_data[folder_name] = res
    _save_disk_cache(disk_data)
    return res


def extract_dmh_codes(folder_path: Path) -> Tuple[int, List[str], List[str]]:
    """Quét thư mục ngày và trích xuất toàn bộ mã DMH từ tên các file PDF (hỗ trợ tương thích ngược)."""
    details = extract_dmh_details(folder_path)
    return details["file_count"], details["all_codes"], details["unique_codes"]


def get_daily_pbn_summary(target_date: dt.date, base_dir: Path = DEFAULT_FOLDER) -> Dict[str, Any]:
    """Lấy thống kê số phiếu báo nợ trong ngày từ ổ đĩa: số lượng đơn, sáng/chiều, số tiền thực chi và pháp nhân."""
    folder_name = format_folder_date(target_date)
    target_folder = base_dir / folder_name

    details = extract_dmh_details(target_folder)
    return {
        "folder_name": folder_name,
        "folder_path": str(target_folder),
        "exists": target_folder.exists(),
        "file_count": details["file_count"],
        "total_dmh_count": len(details["all_codes"]),
        "unique_codes": details["unique_codes"],
        "morning_count": details["morning_count"],
        "afternoon_count": details["afternoon_count"],
        "morning_codes": details["morning_codes"],
        "afternoon_codes": details["afternoon_codes"],
        "code_metadata": details["code_metadata"],
        "entity_counts": details["entity_counts"],
        "total_payment_amount": details["total_payment_amount"],
        "entity_payment_amounts": details["entity_payment_amounts"],
        "account_payment_amounts": details["account_payment_amounts"],
        "account_counts": details["account_counts"],
    }


def get_all_time_averages(cfg: runner.OdooCfg, base_dir: Path = DEFAULT_FOLDER) -> Dict[str, Any]:
    """Tính số liệu DMH trung bình (tổng, sáng, chiều) và số tiền thanh toán thực tế trung bình từ phiếu báo nợ."""
    empty_res = {
        "total_days": 0,
        "total_dmh_all": 0,
        "avg_dmh_per_day": 0.0,
        "total_morning_all": 0,
        "total_afternoon_all": 0,
        "avg_morning_per_day": 0.0,
        "avg_afternoon_per_day": 0.0,
        "total_amount_all": 0.0,
        "avg_amount_per_day": 0.0,
    }
    if not base_dir.exists() or not base_dir.is_dir():
        return empty_res

    folders = [f for f in sorted(os.listdir(base_dir)) if re.match(r"^\d{2}\.\d{2}\.\d{2}$", f)]
    if not folders:
        return empty_res

    total_dmh = 0
    total_sang = 0
    total_chieu = 0
    total_payment_all = 0.0

    for f in folders:
        fldr = base_dir / f
        # Sử dụng extract_dmh_details để tận dụng cache
        det = extract_dmh_details(fldr)
        total_dmh += len(det["all_codes"])
        total_sang += det["morning_count"]
        total_chieu += det["afternoon_count"]
        total_payment_all += det["total_payment_amount"]

    num_days = len(folders)
    avg_dmh = total_dmh / num_days if num_days else 0.0
    avg_sang = total_sang / num_days if num_days else 0.0
    avg_chieu = total_chieu / num_days if num_days else 0.0
    avg_payment = total_payment_all / num_days if num_days else 0.0

    return {
        "total_days": num_days,
        "total_dmh_all": total_dmh,
        "avg_dmh_per_day": avg_dmh,
        "total_morning_all": total_sang,
        "total_afternoon_all": total_chieu,
        "avg_morning_per_day": avg_sang,
        "avg_afternoon_per_day": avg_chieu,
        "total_amount_all": total_payment_all,
        "avg_amount_per_day": avg_payment,
    }


def fetch_odoo_po_details(cfg: runner.OdooCfg, dmh_codes: List[str], code_metadata: Optional[Dict[str, Dict[str, Any]]] = None) -> Dict[str, Any]:
    """Tra cứu chi tiết các đơn PO trên Odoo: đối chiếu số tiền thanh toán thực tế, lọc đơn gấp và pháp nhân."""
    code_meta = code_metadata or {}
    if not dmh_codes:
        return {
            "total_amount": 0.0,
            "urgent_pos": [],
            "urgent_count": 0,
            "found_count": 0,
            "pos": [],
            "entity_counts": {"BLIEN": 0, "ADG": 0, "HTECH": 0},
            "entity_amounts": {"BLIEN": 0.0, "ADG": 0.0, "HTECH": 0.0},
        }

    po_dict = {}
    if cfg.complete:
        try:
            uid, call, _ = odoo_po.connect(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure)
            po_names = [f"DMH{c}" if not c.startswith("DMH") else c for c in dmh_codes]
            pos_raw = call(
                "purchase.order",
                "search_read",
                [[("name", "in", po_names)]],
                fields=["name", "amount_total", "notes", "priority", "state", "partner_id"],
                limit=500,
            )
            for p in pos_raw:
                c = p.get("name", "").replace("DMH", "")
                po_dict[c] = p
        except Exception:
            po_dict = {}

    urgent: List[str] = []
    total_amount = 0.0
    entity_counts: Dict[str, int] = {"BLIEN": 0, "ADG": 0, "HTECH": 0}
    entity_amounts: Dict[str, float] = {"BLIEN": 0.0, "ADG": 0.0, "HTECH": 0.0}
    pos = []

    for raw_code in dmh_codes:
        meta = code_meta.get(raw_code, {})
        po = po_dict.get(raw_code, {})

        # Số tiền thực chi từ phiếu báo nợ ngân hàng
        pay_amt = float(meta.get("amount", 0.0))
        if pay_amt <= 0 and po.get("amount_total"):
            pay_amt = float(po.get("amount_total", 0.0))

        total_amount += pay_amt

        note = (po.get("notes") or "").lower()
        prio = po.get("priority")
        partner_name = po.get("partner_id", ["", ""])[1] if isinstance(po.get("partner_id"), (list, tuple)) else ""
        p_lower = partner_name.lower()

        # 1. Nhận diện đơn gấp
        is_gap = "gấp" in note or "gap" in note or "khẩn" in note or "khan" in note or prio == "1"
        if is_gap:
            urgent.append(raw_code)

        # 2. Nhận diện pháp nhân
        ent = meta.get("entity", "BLIEN")
        if ent == "BLIEN":
            if any(k in note for k in ["adg", "anh đức glass", "anh duc glass", "ck adg"]) or any(k in p_lower for k in ["anh đức glass", "anh duc glass"]):
                ent = "ADG"
            elif any(k in note for k in ["htech", "h-tech", "tờ khai htech", "hóa đơn htech"]) or "công ty cổ phần htech" in p_lower:
                ent = "HTECH"

        entity_label = "ADG" if ent == "ADG" else ("HTECH" if ent == "HTECH" else "Bách Liên")
        session_label = meta.get("session_label", "🌙 Chiều")
        account_name = meta.get("account_name", "TK 030 (MSB)")

        entity_counts[ent] = entity_counts.get(ent, 0) + 1
        entity_amounts[ent] = entity_amounts.get(ent, 0.0) + pay_amt

        pos.append({
            "name": f"DMH{raw_code}",
            "code": raw_code,
            "payment_amount": pay_amt,
            "po_contract_amount": po.get("amount_total", 0.0),
            "account_name": account_name,
            "partner_name": partner_name,
            "partner_id": po.get("partner_id"),
            "notes": po.get("notes", ""),
            "priority": prio,
            "is_gap": is_gap,
            "entity": ent,
            "entity_label": entity_label,
            "session": meta.get("session", "chieu"),
            "session_label": session_label,
        })

    return {
        "total_amount": total_amount,
        "urgent_pos": urgent,
        "urgent_count": len(urgent),
        "found_count": len(po_dict),
        "pos": pos,
        "entity_counts": entity_counts,
        "entity_amounts": entity_amounts,
    }


def get_existing_sheet(cfg: runner.OdooCfg, target_date: dt.date) -> Optional[Dict[str, Any]]:
    """Kiểm tra xem ngày này đã tạo báo cáo giờ công trên Odoo chưa."""
    if not cfg.complete:
        return None
    try:
        uid, call, _ = odoo_po.connect(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure)
        date_str = target_date.strftime("%Y-%m-%d")
        sheets = call(
            "hr.timesheet.sheet",
            "search_read",
            [[("user_id", "=", uid), ("date", "=", date_str)]],
            fields=["id", "display_name", "date", "state", "total_hours", "approver_id", "time_line_ids"],
            limit=1,
        )
        if not sheets:
            return None
        sheet = sheets[0]
        if sheet.get("time_line_ids"):
            lines = call(
                "account.analytic.line",
                "read",
                [sheet["time_line_ids"]],
                fields=["project_id", "task_id", "name", "unit_amount", "task_uom_name"],
            )
            sheet["lines"] = lines
        else:
            sheet["lines"] = []
        return sheet
    except Exception:
        return None


def submit_timesheet(cfg: runner.OdooCfg, target_date: dt.date, tasks_data: List[Dict[str, Any]]) -> Tuple[bool, str]:
    """Tạo hoặc cập nhật Báo cáo công việc hằng ngày (hr.timesheet.sheet) và các dòng giờ công trên Odoo."""
    if not cfg.complete:
        return False, "Chưa có thông tin kết nối Odoo."

    try:
        uid, call, _ = odoo_po.connect(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure)
        date_str = target_date.strftime("%Y-%m-%d")

        # 1. Tìm thông tin employee của user
        emps = call("hr.employee", "search_read", [[("user_id", "=", uid)]], fields=["id", "name", "parent_id"], limit=1)
        if not emps:
            return False, f"Không tìm thấy hồ sơ nhân viên ứng với tài khoản Odoo (UID: {uid})."
        emp_id = emps[0]["id"]

        # 2. Chuẩn bị các dòng giờ công (time_line_ids)
        lines_commands = []
        for t in tasks_data:
            hours = float(t.get("hours", 0.0))
            if hours <= 0 and not t.get("force_zero"):
                continue
            lines_commands.append((0, 0, {
                "project_id": t.get("project_id", PROJECT_ID),
                "task_id": t.get("task_id"),
                "name": t.get("description", "").strip() or "Báo cáo công việc",
                "unit_amount": hours,
                "product_id": PRODUCT_HOURS_ID,
                "amount": 0.0,
                "date": date_str,
                "employee_id": emp_id,
                "user_id": uid,
                "timesheet_kind": "time",
            }))

        if not lines_commands:
            return False, "Không có dòng công việc nào có số giờ lớn hơn 0."

        # 3. Kiểm tra xem đã có sheet ngày này chưa
        existing = call("hr.timesheet.sheet", "search_read", [[("user_id", "=", uid), ("date", "=", date_str)]], fields=["id", "time_line_ids"], limit=1)

        if existing:
            sheet_id = existing[0]["id"]
            # Xóa các dòng cũ và thêm các dòng mới
            unlink_cmds = [(2, lid, 0) for lid in existing[0].get("time_line_ids", [])]
            call("hr.timesheet.sheet", "write", [[sheet_id], {
                "time_line_ids": unlink_cmds + lines_commands,
                "state": "confirm",
            }])
            msg = f"Đã cập nhật thành công Báo cáo công việc ngày {target_date.strftime('%d/%m/%Y')} (ID: {sheet_id}) ở trạng thái Chờ duyệt."
        else:
            # Tạo mới sheet
            sheet_id = call("hr.timesheet.sheet", "create", [{
                "date": date_str,
                "employee_id": emp_id,
                "state": "confirm",
                "time_line_ids": lines_commands,
            }])
            msg = f"Đã tạo thành công Báo cáo công việc ngày {target_date.strftime('%d/%m/%Y')} (ID: {sheet_id}) ở trạng thái Chờ duyệt."

        return True, msg
    except Exception as e:
        return False, f"Lỗi khi gửi lên Odoo: {str(e)}"
