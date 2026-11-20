# -*- coding: utf-8 -*-
"""Doc PO va note cua team mua hang tu Odoo qua XML-RPC.

CHI DOC: module nay khong ghi, khong hoan tat hoat dong, khong sua gi tren Odoo.
"""
import html
import re
import ssl
import unicodedata
import xmlrpc.client
from datetime import datetime, timedelta

MAX_NOTE_CHARS = 1500
MAX_NOTES_PER_PO = 8
KEYWORD = "Đề nghị thanh toán"   # chỉ hoàn tất hoạt động có cụm này, gán cho chính bạn


class OdooError(Exception):
    """Loi co thong bao tieng Viet de hien thang cho nguoi dung."""


def fold(s):
    """Bo dau + chu thuong, de so khop ten truong 'Phan loai' bat ke dau/hoa-thuong."""
    s = unicodedata.normalize("NFD", s or "")
    s = "".join(c for c in s if not unicodedata.combining(c))
    return s.replace("đ", "d").replace("Đ", "D").lower()


def strip_html(s):
    s = re.sub(r"<[^>]+>", " ", s or "")
    return re.sub(r"\s+", " ", html.unescape(s)).strip()


def short_code(po):
    return re.sub(r"^DMH", "", po)


def parse_po_codes(text):
    """Tach ma PO tu o nhap: moi dong 1 ma hoac cach nhau dau phay / khoang trang.

    Tra ve (danh sach ma da chuan hoa theo dung thu tu nhap, ma khong hop le, so ma trung).
    Chi go so (104730) thi tu them tien to DMH.
    """
    codes, invalid, dup = [], [], 0
    for tok in re.split(r"[,\s;]+", (text or "").strip()):
        if not tok:
            continue
        t = tok.upper()
        if not re.fullmatch(r"(DMH)?\d+", t):
            invalid.append(tok)
            continue
        if not t.startswith("DMH"):
            t = "DMH" + t
        if t in codes:
            dup += 1
        else:
            codes.append(t)
    return codes, invalid, dup


def connect(url, db, user, key, insecure=False):
    """Dang nhap. Tra ve (uid, call, phien_ban_odoo)."""
    if not (url and db and user and key):
        raise OdooError("Thiếu thông tin kết nối Odoo (địa chỉ, database, email hoặc API key).")
    url = url.strip().rstrip("/")
    ctx = ssl._create_unverified_context() if insecure else None
    try:
        common = xmlrpc.client.ServerProxy(url + "/xmlrpc/2/common", context=ctx)
        version = (common.version() or {}).get("server_version", "?")
        uid = common.authenticate(db, user, key, {})
        if not uid:
            raise OdooError("Đăng nhập Odoo thất bại, kiểm tra lại database, email và API key.")
        models = xmlrpc.client.ServerProxy(url + "/xmlrpc/2/object", context=ctx, allow_none=True)
    except OdooError:
        raise
    except xmlrpc.client.Fault as e:
        raise OdooError("Odoo báo lỗi khi đăng nhập: " + str(e.faultString).strip().splitlines()[-1])
    except (OSError, xmlrpc.client.ProtocolError) as e:
        raise OdooError(f"Không kết nối được tới Odoo ({e}). Kiểm tra địa chỉ, mạng hoặc VPN.")

    def call(model, method, args, **kw):
        try:
            return models.execute_kw(db, uid, key, model, method, args, kw)
        except xmlrpc.client.Fault as e:
            raise OdooError("Odoo báo lỗi: " + str(e.faultString).strip().splitlines()[-1])
        except (OSError, xmlrpc.client.ProtocolError) as e:
            raise OdooError(f"Mất kết nối tới Odoo ({e}).")

    return uid, call, version


def _norm_dt(d):
    if isinstance(d, xmlrpc.client.DateTime):
        d = d.value
    d = str(d or "")
    if re.match(r"^\d{8}T", d):
        d = datetime.strptime(d, "%Y%m%dT%H:%M:%S").strftime("%Y-%m-%d %H:%M:%S")
    return d


def _local_time(utc_str):
    """Odoo luu gio UTC; hien thi theo gio Viet Nam (UTC+7)."""
    try:
        dt = datetime.strptime(utc_str, "%Y-%m-%d %H:%M:%S") + timedelta(hours=7)
        return dt.strftime("%d/%m %H:%M")
    except ValueError:
        return ""


def lookup(call, uid, codes):
    """Tra cuu tung ma theo dung thu tu nhap.

    Moi phan tu: {"code", "found", "phan_loai", "notes": [{"author","when","kind","text"}]}
    Note = tin (Gui tin / Ghi chu) cua nguoi KHAC tren PO, kem noi dung ghi chu trong hoat dong.
    Tin do chinh tai khoan dang nhap viet (vd 'ok') va cac dong tu dong (doi nguoi giao,
    ngay giao...) khong tinh la note.
    """
    fields = call("purchase.order", "fields_get", [], attributes=["string", "type", "relation"])
    cls = next((k for k, v in fields.items()
                if fold(v.get("string") or "").strip() == "phan loai"), None)
    orders = call("purchase.order", "search_read", [[("name", "in", codes)]],
                  fields=["name"] + ([cls] if cls else []))
    by_name = {o["name"]: o for o in orders}

    tag_names = {}
    if cls and fields[cls]["type"] in ("many2many", "one2many"):
        ids = sorted({i for o in orders for i in (o[cls] or [])})
        if ids:
            for r in call(fields[cls]["relation"], "read", [ids], fields=["display_name"]):
                tag_names[r["id"]] = r["display_name"]

    def cls_text(o):
        v = o.get(cls) if cls else None
        if not v:
            return ""
        t = fields[cls]["type"]
        if t == "many2one":
            return v[1]
        if t in ("many2many", "one2many"):
            return ", ".join(tag_names.get(i, str(i)) for i in v)
        return str(v)

    oids = [o["id"] for o in orders]
    notes = {}
    my_acts = {}      # PO -> id các hoạt động "Đề nghị thanh toán" gán cho chính bạn

    if oids:
        me = call("res.users", "read", [[uid]], fields=["partner_id"])[0]["partner_id"][0]
        msgs = call("mail.message", "search_read",
                    [[("model", "=", "purchase.order"), ("res_id", "in", oids),
                      ("message_type", "=", "comment")]],
                    fields=["res_id", "body", "author_id", "date", "subtype_id"], order="date asc")
        for m in msgs:
            if m["author_id"] and m["author_id"][0] == me:
                continue
            text = strip_html(m["body"])
            if not text:
                continue
            sub = fold(m["subtype_id"][1]) if m.get("subtype_id") else ""
            notes.setdefault(m["res_id"], []).append({
                "author": m["author_id"][1] if m["author_id"] else "?",
                "when": _local_time(_norm_dt(m["date"])),
                "kind": "Ghi chú" if sub in ("note", "ghi chu") else "Gửi tin",
                "text": text,
            })

        acts = call("mail.activity", "search_read",
                    [[("res_model", "=", "purchase.order"), ("res_id", "in", oids)]],
                    fields=["res_id", "summary", "note", "user_id"])
        for x in acts:
            text = strip_html(x.get("note") or "")
            owner = x["user_id"][0] if x.get("user_id") else None
            if owner == uid and fold(KEYWORD) in fold((x.get("summary") or "") + " " + text):
                my_acts.setdefault(x["res_id"], []).append(x["id"])
            if text and fold(text) != fold(x.get("summary") or ""):
                notes.setdefault(x["res_id"], []).append({
                    "author": "Hoạt động" + (f" “{x['summary']}”" if x.get("summary") else ""),
                    "when": "", "kind": "Hoạt động", "text": text})

    out = []
    for code in codes:
        o = by_name.get(code)
        if not o:
            out.append({"code": code, "found": False, "phan_loai": "", "notes": []})
            continue
        ns = notes.get(o["id"], [])[-MAX_NOTES_PER_PO:]
        for n in ns:
            if len(n["text"]) > MAX_NOTE_CHARS:
                n["text"] = n["text"][:MAX_NOTE_CHARS] + "…"
        out.append({"code": code, "found": True, "phan_loai": cls_text(o), "notes": ns,
                    "oid": o["id"], "act_ids": my_acts.get(o["id"], [])})
    return out


def complete(call, rows, feedback="ok", note="ok"):
    """Hoàn tất lô trên Odoo (GHI dữ liệu), giống thao tác tay trước đây:

    - PO có hoạt động "Đề nghị thanh toán" gán cho bạn: bấm Hoàn tất với phản hồi `feedback`
      (không phải "Hoàn tất & lên lịch tiếp theo").
    - PO không có hoạt động chờ như vậy (chưa được gán cho bạn, hoặc đã bấm Hoàn tất từ trước):
      luôn ghi một Ghi chú (log note) nội dung `note`, vì có thể là đơn thanh toán lần 2.
    Hoạt động đã hoàn tất rồi thì không bấm lại.
    Mỗi PO xử lý độc lập: một PO lỗi không làm dừng các PO còn lại.
    Tra ve [{"code", "status", "done"}] theo dung thu tu.
    """
    results = []
    for r in rows:
        code = r["code"]
        if not r["found"]:
            results.append({"code": code, "status": "Không tìm thấy trên Odoo - bỏ qua", "done": False})
            continue
        try:
            if r["act_ids"]:
                call("mail.activity", "action_feedback", [r["act_ids"]], feedback=feedback)
                status, done = f"Đã hoàn tất (phản hồi “{feedback}”)", True
            else:
                call("purchase.order", "message_post", [[r["oid"]]], body=html.escape(note),
                     message_type="comment", subtype_xmlid="mail.mt_note")
                status, done = f"Không có hoạt động chờ hoàn tất - đã ghi chú “{note}”", True
        except OdooError as e:
            status, done = f"LỖI: {e}", False
        results.append({"code": code, "status": status, "done": done})
    return results
