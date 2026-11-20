"""
Lấy giao dịch ngân hàng từ Odoo qua API (XML-RPC), phân trang theo lô nên lấy được hàng nghìn dòng.

Chuẩn bị (PowerShell, chạy 1 lần trong phiên làm việc; KHÔNG ghi API key vào code):
    $env:ODOO_URL  = "http://<địa-chỉ-nội-bộ-odoo>:8069"
    $env:ODOO_DB   = "<tên database>"
    $env:ODOO_USER = "<email đăng nhập Odoo>"
    $env:ODOO_API_KEY = "<API key vừa tạo>"
    pip install pandas openpyxl

Bước 1 - tìm đúng model/trường của module sync ngân hàng (chạy 1 lần):
    python odoo_lay_giaodich.py --inspect               # liệt kê các model có chữ 'bank'
    python odoo_lay_giaodich.py --fields-of account.bank.statement.line

Bước 2 - lấy dữ liệu:
    python odoo_lay_giaodich.py --date 2026-10-09
    python odoo_lay_giaodich.py --from 2026-10-01 --to 2026-10-09 --journal MSB
    python odoo_lay_giaodich.py --date 2026-10-09 --model <tên model> --fields date,payment_ref,amount,journal_id

Lấy giao dịch ngân hàng (model MISA) - bản dễ đọc, nhiều ngân hàng, có tóm tắt (KHUYÊN DÙNG):
    python odoo_lay_giaodich.py --model account.misa.bank.transaction --date 2026-10-09
    (thêm --raw nếu muốn kèm sheet chứa tất cả trường)

Xem bản ghi mẫu để biết trường nào chứa số UNC, mã FT... (ví dụ phiếu chi MISA trong Odoo):
    python odoo_lay_giaodich.py --peek account.payment --find UNC65591
    python odoo_lay_giaodich.py --peek account.misa.payment.line --date 2026-10-09

Nếu lấy được 0 dòng:
    python odoo_lay_giaodich.py --diag --date 2026-10-09

Kết quả: file Excel odoo_giaodich_<từ>_<đến>.xlsx + tóm tắt số dòng/tổng tiền theo sổ nhật ký (ngân hàng).
"""
import argparse
import json
import os
import re
import ssl
import sys
if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
import xmlrpc.client
from datetime import date, datetime, timedelta

# Bổ sung đường dẫn thư mục gốc để import core.* khi chạy CLI từ thư mục tools/
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

DEFAULT_MODEL = "account.bank.statement.line"
DEFAULT_FIELDS = "date,payment_ref,amount,partner_id,journal_id,ref"
BATCH = 500


def connect(insecure=False):
    cfg = {k: os.environ.get(k) for k in ("ODOO_URL", "ODOO_DB", "ODOO_USER", "ODOO_API_KEY")}
    missing = [k for k, v in cfg.items() if not v]
    if missing:
        sys.exit("Thiếu biến môi trường: " + ", ".join(missing) + "  (xem hướng dẫn đầu file)")
    ctx = ssl._create_unverified_context() if insecure else None
    url = cfg["ODOO_URL"].rstrip("/")
    kw = {"allow_none": True}
    if ctx and url.startswith("https"):
        kw["context"] = ctx
    common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common", **kw)
    try:
        uid = common.authenticate(cfg["ODOO_DB"], cfg["ODOO_USER"], cfg["ODOO_API_KEY"], {})
    except Exception as e:  # lỗi mạng / sai URL
        sys.exit(f"Không kết nối được tới Odoo ({e}). Kiểm tra URL và bạn đang ở trong mạng nội bộ/VPN.")
    if not uid:
        sys.exit("Đăng nhập thất bại: kiểm tra ODOO_DB, ODOO_USER và API key.")
    models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object", **kw)
    ctx_odoo = {}
    try:  # nhiều công ty: mặc định API chỉ thấy công ty chính -> bật tất cả công ty user được phép
        u = models.execute_kw(cfg["ODOO_DB"], uid, cfg["ODOO_API_KEY"], "res.users", "read",
                              [[uid]], {"fields": ["company_ids", "company_id"]})[0]
        ctx_odoo = {"allowed_company_ids": u["company_ids"]}
    except Exception:
        pass
    return cfg["ODOO_DB"], uid, cfg["ODOO_API_KEY"], models, ctx_odoo


def call(conn, model, method, args, kwargs=None, use_ctx=True):
    db, uid, key, models, ctx = conn
    kwargs = dict(kwargs or {})
    if use_ctx and ctx:
        kwargs["context"] = ctx
    return models.execute_kw(db, uid, key, model, method, args, kwargs)


def inspect_models(conn, keyword="bank"):
    try:
        rows = call(conn, "ir.model", "search_read", [[("model", "ilike", keyword)]], {"fields": ["model", "name"]})
    except Exception as e:
        sys.exit(f"Tài khoản không đọc được danh sách model ({e}). Mở Developer mode > bấm 🐞 trên một giao dịch để xem tên model.")
    for r in sorted(rows, key=lambda r: r["model"]):
        print(f"{r['model']:<45} {r['name']}")


def inspect_fields(conn, model):
    fields = call(conn, model, "fields_get", [], {"attributes": ["string", "type", "relation"]})
    for name, f in sorted(fields.items()):
        rel = f"-> {f['relation']}" if f.get("relation") else ""
        print(f"{name:<30} {f['type']:<12} {f['string']:<35} {rel}")


def diagnose(conn, models_to_check, date_field, day):
    """In ra vì sao truy vấn trả về 0 dòng: quyền, công ty, ngày mới nhất, model khác."""
    db, uid, key, models, ctx = conn
    u = call(conn, "res.users", "read", [[uid]], {"fields": ["name", "login", "company_id", "company_ids"]}, use_ctx=False)[0]
    print(f"User: {u['name']} ({u['login']})  | công ty chính: {u['company_id']}  | công ty được phép: {u['company_ids']}")
    print(f"Context đang dùng: {ctx}\n")
    for m in models_to_check:
        print(f"=== {m} ===")
        try:
            fields = call(conn, m, "fields_get", [], {"attributes": ["type"]})
            total = call(conn, m, "search_count", [[]])
            print(f"Tổng số bản ghi user này thấy được: {total:,}")
            df = date_field if date_field in fields else next((f for f in fields if "date" in f and fields[f]["type"] in ("date", "datetime")), None)
            if df is None:
                print("Không tìm thấy trường ngày"); continue
            want = [f for f in (df, "journal_id", "company_id", "payment_ref", "amount") if f in fields]
            last = call(conn, m, "search_read", [[]], {"fields": want, "limit": 5, "order": f"{df} desc, id desc"})
            print(f"5 bản ghi mới nhất theo '{df}':")
            for r in flatten(last):
                print("  ", r)
            n_day = call(conn, m, "search_count", [[(df, ">=", day), (df, "<=", day + " 23:59:59")]])
            print(f"Số bản ghi có '{df}' trong ngày {day}: {n_day:,}")
        except Exception as e:
            print("Lỗi:", str(e)[:300])
        print()


SKIP_PREFIX = ("message_", "activity_", "my_activity", "website_message", "rating_", "access_")
SKIP_TYPES = ("binary", "one2many", "many2many")


def all_fields(existing):
    return [f for f, d in existing.items()
            if d["type"] not in SKIP_TYPES and not f.startswith(SKIP_PREFIX) and f not in ("display_name", "__last_update")]


def pick_date_field(existing, requested):
    if requested in existing and existing[requested]["type"] in ("date", "datetime"):
        return requested
    cands = [f for f, d in existing.items() if d["type"] in ("date", "datetime") and f not in ("create_date", "write_date")]
    if not cands:
        sys.exit(f"Model không có trường ngày nào. Dùng --date-field <tên>.")
    pref = [f for f in cands if any(k in f for k in ("trans", "time", "tx_"))] or [f for f in cands if "date" in f] or cands
    print(f"Trường ngày '{requested}' không có. Các trường ngày: " +
          ", ".join(f"{f} ({existing[f]['string']})" for f in cands))
    print(f"-> tạm dùng '{pref[0]}'. Nếu sai, chạy lại với --date-field <tên đúng>.\n")
    return pref[0]


def day_domain(field, ftype, d_from, d_to, tz_offset):
    if ftype == "date":
        return [(field, ">=", d_from), (field, "<=", d_to)]
    # datetime: Odoo lưu UTC; ngày giờ VN = UTC + tz_offset
    start = datetime.fromisoformat(d_from) - timedelta(hours=tz_offset)
    end = datetime.fromisoformat(d_to) + timedelta(hours=24 - tz_offset) - timedelta(seconds=1)
    fmt = "%Y-%m-%d %H:%M:%S"
    return [(field, ">=", start.strftime(fmt)), (field, "<=", end.strftime(fmt))]


MISA_MODEL = "account.misa.bank.transaction"
PAYMENT_MODEL = "account.payment"  # phiếu thu/chi MISA đã sync vào Odoo (UNC, NTTK...)
PAYMENT_FIELDS = ["name", "date", "payment_type", "amount", "ref", "partner_id", "mi_bank_account_id",
                  "mi_sync_date", "mi_modified_date", "state", "is_posted_management", "flow_category"]
# Các trường kỹ thuật cần cho bản xuất "dễ đọc" của model giao dịch ngân hàng MISA
PRETTY_FIELDS = [
    "trans_time", "bank_account_desc", "trans_serial", "dc_sign", "debit_amount", "credit_amount",
    "pre_balance_amount", "beneficiary_acct_name", "beneficiary_acct_no", "beneficiary_acct_bank",
    "remark", "flow_category", "match_state", "matched_payment_ref", "matched_payment_ref_date",
    "matched_partner_id", "match_note", "needs_review", "ai_flag", "ai_memo", "tran_key",
]
STATUS_COLORS = {"matched": "E2EFDA", "no_voucher": "FFE699", "multi": "F8CBAD", "unmatched": "F4B084"}


def bank_code(desc):
    """'03001010124882-BLIEN_MSB_TT' -> 'MSB' (suy ra từ tên sổ; không có thì để nguyên)."""
    m = re.search(r"_([A-Z0-9]+)_[A-Z]{2}", str(desc or ""))
    return m.group(1) if m else ""


def build_pretty(df, existing, tz_offset):
    """Chọn cột, đổi tên tiếng Việt, đổi UTC -> giờ VN, dịch nhãn selection, ẩn số 0."""
    d = df.copy()

    def label(col):
        sel = (existing.get(col) or {}).get("selection") or []
        mp = {k: v for k, v in sel}
        return d[col].map(lambda x: mp.get(x, x))

    out = pd.DataFrame(index=d.index)
    t = pd.to_datetime(d["trans_time"], errors="coerce") + pd.to_timedelta(tz_offset, unit="h")
    out["Ngày giờ (VN)"] = t
    out["Ngân hàng"] = d["bank_account_desc"].map(bank_code)
    out["Tài khoản (sổ)"] = d["bank_account_desc"]
    out["Mã giao dịch"] = d["trans_serial"]
    out["Chiều"] = d["dc_sign"].map({"C": "Có (tiền vào)", "D": "Nợ (tiền ra)"}).fillna(d["dc_sign"])
    # Lưu ý: nhãn trên giao diện Odoo đang ngược (debit_amount hiện là 'Ghi có'); theo dc_sign thì
    # debit_amount = tiền ra (Nợ), credit_amount = tiền vào (Có).
    out["Ghi nợ (tiền ra)"] = pd.to_numeric(d["debit_amount"]).replace(0, None)
    out["Ghi có (tiền vào)"] = pd.to_numeric(d["credit_amount"]).replace(0, None)
    out["Số dư"] = pd.to_numeric(d["pre_balance_amount"])
    # Phân loại luồng thu (NCC hoàn tiền vs Khách hàng thanh toán)
    try:
        from core.partner_classifier import classify_receipt, load_partner_directory
        p_dir = load_partner_directory()
    except Exception:
        classify_receipt, p_dir = None, None

    luong_list = []
    cancu_list = []
    payee_list = []
    for _, r in d.iterrows():
        is_credit = (r.get("dc_sign") == "C") or ((pd.to_numeric(r.get("credit_amount"), errors="coerce") or 0) > 0)
        orig_payee = r.get("beneficiary_acct_name")
        orig_payee_str = str(orig_payee).strip() if orig_payee is not None and not pd.isna(orig_payee) else ""
        if orig_payee_str in ("False", "None"):
            orig_payee_str = ""

        if is_credit and classify_receipt:
            c_res = classify_receipt(
                beneficiary_acct_no=r.get("beneficiary_acct_no"),
                beneficiary_acct_name=orig_payee_str,
                remark=r.get("remark"),
                amount=float(pd.to_numeric(r.get("credit_amount"), errors="coerce") or 0.0),
                matched_partner_id=r.get("matched_partner_id"),
                flow_category=r.get("flow_category"),
                directory=p_dir
            )
            luong_list.append(c_res["luong_thu"])
            cancu_list.append(c_res["can_cu"])
            if not orig_payee_str and c_res.get("doi_tac"):
                payee_list.append(c_res["doi_tac"])
            else:
                payee_list.append(orig_payee_str)
        else:
            luong_list.append("")
            cancu_list.append("")
            payee_list.append(orig_payee_str)

    out["Luồng thu"] = luong_list
    out["Căn cứ nhận diện"] = cancu_list
    out["Người thụ hưởng / chuyển"] = payee_list
    out["TK đối tác"] = d["beneficiary_acct_no"]
    out["NH đối tác"] = d["beneficiary_acct_bank"]
    out["Diễn giải"] = d["remark"]
    out["Loại thu/chi"] = label("flow_category")
    out["Đối chiếu phiếu"] = label("match_state")
    out["Phiếu MISA"] = d["matched_payment_ref"]
    out["Ngày phiếu"] = pd.to_datetime(d["matched_payment_ref_date"].replace("", None), errors="coerce")
    out["Đối tác (Odoo)"] = d["matched_partner_id"]
    out["Ghi chú đối chiếu"] = d["match_note"]
    out["Cần soát"] = d["needs_review"].map(lambda x: "x" if x is True else "")
    out["AI đánh giá"] = label("ai_flag")
    out["Ghi chú AI"] = d["ai_memo"]
    out["Khóa giao dịch"] = d["tran_key"]
    out["_state"] = d["match_state"]
    out = out.sort_values(["Tài khoản (sổ)", "Ngày giờ (VN)"], ascending=[True, False]).reset_index(drop=True)
    return out


def summarize(pretty):
    g = pretty.groupby(["Ngân hàng", "Tài khoản (sổ)"], dropna=False)
    s = g.agg(**{"Số giao dịch": ("Chiều", "size"),
                 "Tổng ghi có (vào)": ("Ghi có (tiền vào)", "sum"),
                 "Tổng ghi nợ (ra)": ("Ghi nợ (tiền ra)", "sum")}).reset_index()
    pend = pretty[pretty["_state"] != "matched"].groupby("Tài khoản (sổ)").agg(
        **{"Chưa khớp phiếu (dòng)": ("Chiều", "size")})
    s = s.merge(pend, on="Tài khoản (sổ)", how="left").fillna({"Chưa khớp phiếu (dòng)": 0})
    s["Chưa khớp phiếu (dòng)"] = s["Chưa khớp phiếu (dòng)"].astype(int)
    tot = {"Ngân hàng": "TỔNG", "Tài khoản (sổ)": "", "Số giao dịch": s["Số giao dịch"].sum(),
           "Tổng ghi có (vào)": s["Tổng ghi có (vào)"].sum(), "Tổng ghi nợ (ra)": s["Tổng ghi nợ (ra)"].sum(),
           "Chưa khớp phiếu (dòng)": s["Chưa khớp phiếu (dòng)"].sum()}
    return pd.concat([s, pd.DataFrame([tot])], ignore_index=True)


WIDTHS = {"Ngày giờ (VN)": 17, "Ngân hàng": 10, "Tài khoản (sổ)": 30, "Mã giao dịch": 20, "Chiều": 14,
          "Ghi nợ (tiền ra)": 16, "Ghi có (tiền vào)": 16, "Luồng thu": 20, "Căn cứ nhận diện": 36, "Số dư": 16, "Người thụ hưởng / chuyển": 34,
          "TK đối tác": 22, "NH đối tác": 28, "Diễn giải": 70, "Loại thu/chi": 20, "Đối chiếu phiếu": 16,
          "Phiếu MISA": 14, "Ngày phiếu": 12, "Đối tác (Odoo)": 24, "Ghi chú đối chiếu": 36, "Cần soát": 9,
          "AI đánh giá": 14, "Ghi chú AI": 30, "Khóa giao dịch": 20}
MONEY = ("Ghi nợ", "Ghi có", "Số dư", "Tổng")


def style_sheet(ws, df, state_col=None, states=None):
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for j, col in enumerate(df.columns, 1):
        letter = get_column_letter(j)
        ws.column_dimensions[letter].width = WIDTHS.get(col, 18)
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(r, j)
            if any(k in col for k in MONEY) or col in ("Số giao dịch", "Chưa khớp phiếu (dòng)"):
                cell.number_format = "#,##0"
            elif col.startswith("Ngày giờ"):
                cell.number_format = "dd/mm/yyyy hh:mm:ss"
            elif col == "Ngày phiếu":
                cell.number_format = "dd/mm/yyyy"
            elif col in ("TK đối tác", "Khóa giao dịch", "Mã giao dịch"):
                cell.number_format = "@"
    if state_col and states is not None and state_col in df.columns:
        j = list(df.columns).index(state_col) + 1
        for i, stv in enumerate(states, 2):
            color = STATUS_COLORS.get(stv)
            if color:
                ws.cell(i, j).fill = PatternFill("solid", fgColor=color)


def write_pretty(path, pretty, summary, raw_df=None):
    show = pretty.drop(columns="_state")
    pend = pretty[pretty["_state"] != "matched"]
    with pd.ExcelWriter(path, engine="openpyxl", datetime_format="dd/mm/yyyy hh:mm:ss") as w:
        summary.to_excel(w, sheet_name="Tóm tắt", index=False)
        show.to_excel(w, sheet_name="Giao dịch", index=False)
        pend.drop(columns="_state").to_excel(w, sheet_name="Chưa khớp phiếu", index=False)
        if raw_df is not None:
            raw_df.to_excel(w, sheet_name="Raw (tất cả trường)", index=False)
        style_sheet(w.sheets["Tóm tắt"], summary)
        style_sheet(w.sheets["Giao dịch"], show, "Đối chiếu phiếu", pretty["_state"].tolist())
        style_sheet(w.sheets["Chưa khớp phiếu"], pend.drop(columns="_state"), "Đối chiếu phiếu", pend["_state"].tolist())
        ws = w.sheets["Tóm tắt"]
        ws.cell(ws.max_row + 2, 1, "Giờ đã đổi từ UTC sang giờ VN. 'Ghi nợ' = tiền ra, 'Ghi có' = tiền vào (theo dc_sign; "
                                   "nhãn Ghi nợ/Ghi có trên giao diện Odoo đang bị đảo).")
        last = ws.max_row - 2
        for c in ws[last]:
            c.font = Font(bold=True)


def peek(conn, model, find, limit, day, tz_offset):
    """Xem vài bản ghi mẫu của một model: chỉ in các trường CÓ dữ liệu (để biết trường nào chứa số UNC, mã FT...)."""
    existing = call(conn, model, "fields_get", [], {"attributes": ["type", "string"]})
    domain = []
    if find:
        cols = [f for f in ("name", "ref", "memo", "payment_reference", "display_name", "communication")
                if f in existing and existing[f]["type"] == "char"]
        if not cols:
            sys.exit("Model không có trường text nào để tìm (name/ref/memo...). Bỏ --find và dùng --date.")
        domain = ["|"] * (len(cols) - 1) + [(c, "ilike", find) for c in cols]
    elif day:
        df = pick_date_field(existing, "date")
        domain = day_domain(df, existing[df]["type"], day, day, tz_offset)
    fields = all_fields(existing)
    rows = call(conn, model, "search_read", [domain], {"fields": fields, "limit": limit, "order": "id desc"})
    if not rows:
        sys.exit("Không có bản ghi nào khớp.")
    for n, r in enumerate(flatten(rows), 1):
        print(f"\n===== {model} - bản ghi {n} (chỉ hiện trường có dữ liệu) =====")
        for k, v in r.items():
            if v in ("", None, 0, 0.0):
                continue
            print(f"{k:<34} {str(v)[:110]}")


def write_payments(out, df):
    """Xuất phiếu thu/chi MISA đã sync vào Odoo + in tóm tắt và độ mới của dữ liệu sync."""
    df = df.copy()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="Data", index=False)
        style_sheet(w.sheets["Data"], df)
    print(f"\nĐã xuất {len(df):,} phiếu -> {out}")
    if "payment_type" in df.columns:
        t = df.groupby("payment_type")["amount"].agg(["count", "sum"])
        t["sum"] = t["sum"].map("{:,.0f}".format)
        print("\nTheo loại phiếu (outbound = chi, inbound = thu):")
        print(t.to_string())
    if "state" in df.columns and (df["state"] != "posted").any():
        print("\nLưu ý: có phiếu chưa ở trạng thái 'posted':", df.loc[df["state"] != "posted", "state"].value_counts().to_dict())
    if "mi_sync_date" in df.columns:
        last = pd.to_datetime(df["mi_sync_date"], errors="coerce").max()
        if pd.notna(last):  # mi_sync_date lưu UTC
            print(f"\nLần sync MISA -> Odoo mới nhất của các phiếu này: {last + pd.Timedelta(hours=7):%d/%m/%Y %H:%M} (giờ VN)."
                  " Phiếu nhập trên MISA sau thời điểm này chưa có trên Odoo.")
    if "mi_bank_account_id" in df.columns:
        print("Số tài khoản NH khác nhau (mã MISA):", df["mi_bank_account_id"].nunique())


def fetch(conn, model, fields, domain):
    total = call(conn, model, "search_count", [domain])
    print(f"Tìm thấy {total:,} bản ghi, lấy theo lô {BATCH}...")
    out, offset = [], 0
    while offset < total:
        batch = call(conn, model, "search_read", [domain],
                     {"fields": fields, "limit": BATCH, "offset": offset, "order": "id asc"})
        if not batch:
            break
        out.extend(batch)
        offset += len(batch)
        print(f"  {len(out):,}/{total:,}")
    return out


def flatten(rows):
    """many2one của Odoo trả về [id, 'Tên'] -> lấy tên."""
    for r in rows:
        for k, v in r.items():
            if isinstance(v, (list, tuple)) and len(v) == 2 and isinstance(v[0], int) and isinstance(v[1], str):
                r[k] = v[1]
            elif isinstance(v, (dict, list, tuple)):
                r[k] = json.dumps(v, ensure_ascii=False)  # json/one2many/many2many -> chuỗi để ghi được vào Excel
            elif v is False:
                r[k] = ""
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--inspect", nargs="?", const="bank", metavar="TỪ_KHÓA",
                    help="liệt kê model có chứa từ khóa (mặc định 'bank'), ví dụ --inspect misa")
    ap.add_argument("--fields-of", metavar="MODEL", help="liệt kê trường của một model")
    ap.add_argument("--peek", metavar="MODEL", help="xem vài bản ghi mẫu của model (chỉ trường có dữ liệu)")
    ap.add_argument("--find", help="với --peek: tìm theo số chứng từ/nội dung, ví dụ UNC65591")
    ap.add_argument("--limit", type=int, default=2, help="với --peek: số bản ghi (mặc định 2)")
    ap.add_argument("--model", default=DEFAULT_MODEL)
    ap.add_argument("--fields", default=DEFAULT_FIELDS)
    ap.add_argument("--date-field", default="date")
    ap.add_argument("--date", help="một ngày YYYY-MM-DD")
    ap.add_argument("--from", dest="d_from")
    ap.add_argument("--to", dest="d_to")
    ap.add_argument("--journal", help="lọc theo tên sổ nhật ký/ngân hàng (chứa chuỗi này)")
    ap.add_argument("--journal-field", default="journal_id")
    ap.add_argument("--raw", action="store_true", help="thêm sheet 'Raw' với tất cả trường (model MISA mặc định chỉ xuất bản dễ đọc)")
    ap.add_argument("--tz-offset", type=float, default=7, help="múi giờ so với UTC cho trường datetime (VN = 7)")
    ap.add_argument("--out", help="tên file xuất (mặc định tự đặt)")
    ap.add_argument("--diag", action="store_true", help="chẩn đoán khi lấy được 0 dòng")
    ap.add_argument("--insecure", action="store_true", help="bỏ kiểm tra chứng chỉ HTTPS (chỉ dùng cho mạng nội bộ)")
    a = ap.parse_args()

    conn = connect(a.insecure)
    if a.inspect:
        return inspect_models(conn, a.inspect)
    if a.fields_of:
        return inspect_fields(conn, a.fields_of)
    if a.peek:
        return peek(conn, a.peek, a.find, a.limit, a.date, a.tz_offset)

    if a.diag:
        day = a.date or date.today().isoformat()
        return diagnose(conn, [a.model, "account.misa.bank.transaction"], a.date_field, day)

    d_from = a.date or a.d_from or date.today().isoformat()
    d_to = a.date or a.d_to or d_from

    existing = call(conn, a.model, "fields_get", [], {"attributes": ["type", "string", "selection"]})
    df_name = pick_date_field(existing, a.date_field)
    domain = day_domain(df_name, existing[df_name]["type"], d_from, d_to, a.tz_offset)
    if a.journal:
        domain.append((f"{a.journal_field}.name", "ilike", a.journal))

    pretty_mode = a.model == MISA_MODEL and a.fields in ("", DEFAULT_FIELDS, "pretty")
    pay_mode = a.model == PAYMENT_MODEL and a.fields in ("", DEFAULT_FIELDS, "pretty")
    if pay_mode:
        wanted = [f for f in PAYMENT_FIELDS if f in existing]
        miss = [f for f in PAYMENT_FIELDS if f not in existing]
        if miss:
            print("Cảnh báo - model không có trường:", ", ".join(miss))
    elif a.fields.strip().lower() == "all" or (pretty_mode and a.raw):
        wanted = all_fields(existing)
        print(f"Lấy tất cả {len(wanted)} trường lưu trữ của model {a.model}")
    elif pretty_mode:
        wanted = [f for f in PRETTY_FIELDS if f in existing]
        miss = [f for f in PRETTY_FIELDS if f not in existing]
        if miss:
            print("Cảnh báo - model không có trường:", ", ".join(miss))
    else:
        wanted = [f.strip() for f in a.fields.split(",") if f.strip()]
        bad = [f for f in wanted if f not in existing]
        if bad:
            sys.exit(f"Model {a.model} không có trường: {', '.join(bad)}. Chạy --fields-of {a.model} để xem tên đúng.")

    rows = flatten(fetch(conn, a.model, wanted, domain))
    if not rows:
        sys.exit("Không có giao dịch nào trong khoảng ngày này. Chạy thêm --diag để xem nguyên nhân.")
    df = pd.DataFrame(rows)
    out = a.out or (f"odoo_phieu_{d_from}_{d_to}.xlsx" if pay_mode else f"odoo_giaodich_{d_from}_{d_to}.xlsx")

    if pretty_mode:
        for f in PRETTY_FIELDS:  # trường thiếu -> cột rỗng để build_pretty không lỗi
            if f not in df.columns:
                df[f] = ""
        pretty = build_pretty(df, existing, a.tz_offset)
        summary = summarize(pretty)
        write_pretty(out, pretty, summary, raw_df=df if a.raw else None)
        print(f"\nĐã xuất {len(pretty):,} dòng -> {out}\n")
        print(summary.to_string(index=False, formatters={c: "{:,.0f}".format for c in summary.columns if "Tổng" in c}))
        return

    if pay_mode:
        write_payments(out, df)
        return
    # --- model khác / chọn trường thủ công: xuất bảng thô, có sheet tên trường
    names = pd.DataFrame([(f, existing[f]["string"], existing[f]["type"]) for f in df.columns if f in existing],
                         columns=["Tên kỹ thuật", "Tên hiển thị", "Kiểu"])
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="Data", index=False)
        names.to_excel(w, sheet_name="Ten truong", index=False)
        style_sheet(w.sheets["Data"], df)

    print(f"\nĐã xuất {len(df):,} dòng -> {out}")
    if df_name in df.columns:
        print(f"Trường ngày dùng để lọc: '{df_name}' | sớm nhất {df[df_name].min()} | muộn nhất {df[df_name].max()}")
    if a.journal_field in df.columns and "amount" in df.columns:
        s = df.groupby(a.journal_field)["amount"].agg(["count", "sum"])
        s["sum"] = s["sum"].map("{:,.0f}".format)
        print("\nTheo ngân hàng/sổ nhật ký:")
        print(s.to_string())

if __name__ == "__main__":
    main()
