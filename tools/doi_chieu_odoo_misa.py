"""
Đối chiếu giao dịch ngân hàng trên Odoo (nhiều ngân hàng) với danh sách Thu/Chi tiền xuất từ MISA.

Cách dùng:
    pip install pandas openpyxl
    python doi_chieu_odoo_misa.py                       # tự lấy file mới nhất trong thư mục hiện tại
    python doi_chieu_odoo_misa.py --dir "D:\\Downloads"
    python doi_chieu_odoo_misa.py ODOO.xlsx MISA.xlsx
    python doi_chieu_odoo_misa.py --no-clip             # không cắt 2 file về khoảng ngày chung

Đầu vào:
    - File Odoo do odoo_lay_giaodich.py xuất (sheet "Giao dịch" hoặc "Data"), mẫu tên odoo_giaodich*.xlsx
    - Phía MISA: file "Thu, chi tiền" xuất tay (Thu*chi*tien*.xlsx) HOẶC file odoo_phieu*.xlsx (phiếu MISA đã sync vào
      Odoo, lấy bằng python odoo_lay_giaodich.py --model account.payment --date 2026-10-09)
    - Cột "Số tài khoản NH" của MISA phải trùng tên sổ bên Odoo (tool gộp theo SỐ tài khoản nên không cần trùng hậu tố).
Đầu ra: file Excel trong thư mục con "ĐỐI CHIẾU" + tóm tắt in ra màn hình.

Quy trình xử lý:
  0. Gộp các nhãn cùng số tài khoản (vd '13820587297015' và '13820587297015-BLIEN_TCB_TT') về 1 nhãn chuẩn.
  1. Cắt 2 file về khoảng ngày chung (tránh báo lệch giả khi MISA xuất rộng hơn Odoo, hoặc ngược lại).
  2. Loại giao dịch trùng của Odoo: cùng mã + số tiền + chiều, trùng ngay trong 1 tài khoản nhưng khác nhãn gốc
     (bản nhãn không hậu tố bị loại, liệt kê ở sheet "Loại trùng"). Cùng mã ở 2 tài khoản khác nhau chỉ cảnh báo.
  3. Phiếu CHUYỂN TIỀN NỘI BỘ (MISA không có số tài khoản): ghép với 1 giao dịch Nợ + 1 giao dịch Có trên Odoo
     theo mã trong diễn giải; thiếu thì thử theo số tiền + ngày.
  4. CHI (UNC <-> giao dịch Nợ), theo từng tài khoản, ưu tiên từ trên xuống:
       a. Mã giao dịch (đầu "Diễn giải" MISA, ví dụ "FT26282B0GMV; Chi cho ...")
       b. Số N trong nội dung chuyển khoản = số UNC, cùng số tiền
       a2. Nhiều UNC cùng mã khế ước vay (vd <LD2611810490-04>, -04 là 1 tập của LD2611810490) = các giao dịch
           Nợ "Thu goc/lai khe uoc LD2611810490" cộng lại; ghi chú cho biết cấu thành gốc/lãi
       a3. UNC hải quan ghi "tờ khai số ..." = các giao dịch Nợ có "TK<số tờ khai>" (thuế + phí 20.000...)
       c. Cùng số tiền, cùng ngày (±DATE_TOL), mỗi phía chỉ còn đúng 1 dòng          (cần xem lại)
       d. 1 UNC = tổng 2-4 giao dịch Nợ (chi + phí)                                  (cần xem lại)
       e. Nhiều UNC = 1 giao dịch Nợ (chi lô)                                        (cần xem lại)
     Tài khoản ngoại tệ chỉ ghép theo mã, không so số tiền. Tài khoản thẻ tín dụng Shinhan (_VS)
     hiện đã được tự động hóa hạch toán chi tiết từng dòng qua Web Portal nên đối chiếu từng dòng như bình thường.
     Tài khoản chỉ có ở MISA (vd tài khoản trung gian) được đánh dấu "không so được".
  5. THU (Có): ghép theo số tiền + ngày trong cùng tài khoản; khoản Có chưa có phiếu thu chỉ để tham khảo.
  6. Phân rã chênh lệch theo nguyên nhân (sheet "Phân rã nguyên nhân") và bảng theo ngày (sheet "Theo ngày",
     "Theo ngày - TK"). Chênh lệch luôn tính MISA trừ Odoo (dương = MISA nhiều hơn).
"""
import argparse
import glob
import json
import os
import re
import sys
import unicodedata
from datetime import datetime
from itertools import combinations

if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
if sys.stderr and hasattr(sys.stderr, "reconfigure"):
    try:
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

try:
    from core.partner_classifier import classify_receipt, load_partner_directory
except Exception:
    try:
        sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
        from core.partner_classifier import classify_receipt, load_partner_directory
    except Exception:
        classify_receipt, load_partner_directory = None, None

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

ODOO_PATTERN = "odoo_giaodich*.xlsx"
MISA_PATTERN = "Thu*chi*tien*.xlsx"
PHIEU_PATTERN = "odoo_phieu*.xlsx"   # phiếu thu/chi MISA lấy từ Odoo (account.payment), thay cho file MISA xuất tay
OUT_SUBDIR = "ĐỐI CHIẾU"  # file kết quả được xuất vào thư mục con này (nằm trong thư mục chứa file Odoo)
GUID_MAP_FILE = "guid_taikhoan.json"  # mã tài khoản NH của MISA -> tên sổ bên Odoo (tự học, sửa tay được)
TOL = 0.5
TZ_OFFSET = 7  # file raw của Odoo lưu giờ UTC
ROUND_TOL = 1000  # lệch tối đa ngần này đồng vẫn coi là "lệch nhỏ do làm tròn" khi ghép
DATE_TOL = 1   # khi phải ghép theo số tiền, chỉ chấp nhận ngày MISA và ngày Odoo lệch tối đa ngần này ngày
# Trước đây CARD_SUFFIXES = ("_VS",). Hiện tại nghiệp vụ hạch toán thẻ tín dụng Shinhan (_VS)
# đã được tự động hóa qua tab 'Hạch toán thẻ Shinhan' trên Web Portal, tạo chi tiết từng chứng từ
# nên hệ thống đối chiếu chi tiết từng dòng phát sinh bình thường.
CARD_SUFFIXES = ()  # Để rỗng để đối chiếu chi tiết từng dòng; nếu có sổ thẻ nào ghi gộp thì thêm vào đây
FX_PATTERN = re.compile(r"_(USD|EUR|JPY|GBP|CNY|AUD|SGD|KRW|THB)(?:_|$)", re.I)  # tài khoản ngoại tệ

# các nhóm kết quả cần người dùng xử lý (các nhóm còn lại: đã khớp, hoặc là trường hợp đặc thù đã giải thích)
NEED_GROUPS = {"Lệch ngày hạch toán (Cần sửa ngày MISA)", "Lệch tiền", "NCC hoàn tiền chưa có phiếu thu", "Khớp - cần xem lại", "UNC không có mã GD", "MISA có – Odoo không có",
               "Odoo có – MISA không có", "Ngoại tệ - chưa ghép", "Chuyển nội bộ - cần xem lại",
               "Chuyển nội bộ - thiếu 1 phía", "Chuyển nội bộ - không thấy",
               "Thuế/hải quan chưa có UNC", "Khế ước vay chưa có UNC"}


EDGE = (None, None)  # (ngày đầu, ngày cuối) của khoảng đối chiếu, main() gán sau khi cắt ngày


# nhóm không phải lỗi chắc chắn nhưng cần theo dõi (đặc thù nghiệp vụ / chờ chứng từ)
WATCH_GROUPS = {"Phí ngân hàng", "Thẻ - ghi gộp", "TK chỉ có ở MISA", "Ngoại tệ",
                "Có chưa có phiếu thu (tham khảo)", "Hạch toán thừa trên MISA (vẫn đúng)", "Bù trừ nội bộ (đã có CTNB)",
                "Chi lương (phân hệ Lương MISA)",
                "Chi TK DHP (hạch toán tab Quỹ MISA)",
                "Phiếu chi Quỹ tiền mặt (không qua ngân hàng)",
                "Phiếu thu Quỹ tiền mặt (không qua ngân hàng)",
                "Lãi vay ngân hàng (trích nợ tự động định kỳ)",
                "Chi phí lãi vay gom tháng (đối chiếu tổng)",
                "Chưa ghi sổ (Chưa hạch toán trên MISA)"}


def is_dhp(label):
    """Tài khoản DHP (Đỗ Hoài Phương - Techcombank 19077100539016): hạch toán qua phân hệ Quỹ và Ngân hàng MISA."""
    s = str(label).upper()
    return "DHP" in s or "19077100539016" in s


def to_day(s):
    """Chuyển cột ngày (datetime hoặc chuỗi) thành ngày; chuỗi dạng 09/10/2026 được hiểu là ngày/tháng/năm."""
    if pd.api.types.is_datetime64_any_dtype(s):
        return s.dt.normalize()
    s = s.astype(str).str.strip()
    iso = s.str.match(r"^\d{4}-\d{2}-\d{2}")
    out = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")
    if iso.any():
        out[iso] = pd.to_datetime(s[iso], errors="coerce")
    if (~iso).any():
        out[~iso] = pd.to_datetime(s[~iso], dayfirst=True, errors="coerce")
    return out.dt.normalize()


# ---------------------------------------------------------------- đọc file
def _header_row(path, sheet, key):
    raw = pd.read_excel(path, sheet_name=sheet, header=None, nrows=40, dtype=object)
    for i, row in raw.iterrows():
        if any(isinstance(c, str) and key in c for c in row.values):
            return i
    raise ValueError(f"Không thấy dòng tiêu đề chứa '{key}' trong {os.path.basename(path)}")


def is_unposted_color(color) -> bool:
    """Kiểm tra màu của font hoặc fill có phải là dấu hiệu chứng từ chưa ghi sổ trên MISA không.
    Trên MISA (SME / AMIS), chứng từ chưa ghi sổ (bỏ ghi / nháp) hiển thị bằng chữ MÀU XANH
    (bao gồm cả xanh lá FF008000 và xanh lam 000070C0 / 0000FF / Theme 4).
    Chứng từ đã ghi sổ bình thường luôn có chữ màu ĐEN.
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
    """Quét các dòng Excel có chữ hoặc nền màu xanh (dấu hiệu chứng từ chưa ghi sổ trên MISA).
    Trả về set các số thứ tự dòng Excel (1-based row index) bắt đầu từ sau header_row.
    """
    unposted_rows = set()
    if not path_or_source:
        return unposted_rows
    try:
        import io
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

        wb = load_workbook(src, read_only=True, data_only=True)
        sheets = wb.sheetnames
        if isinstance(sheet_idx, int):
            ws = wb[sheets[sheet_idx]]
        else:
            ws = wb[sheet_idx] if sheet_idx in sheets else wb.active

        start_r = header_row + 2
        for r_idx, row in enumerate(ws.iter_rows(min_row=start_r), start=start_r):
            is_unposted = False
            for cell in row[:20]:
                if cell.font and is_unposted_color(cell.font.color):
                    is_unposted = True
                    break
                if cell.fill and getattr(cell.fill, "fill_type", None):
                    if is_unposted_color(getattr(cell.fill, "start_color", None)) or is_unposted_color(getattr(cell.fill, "end_color", None)):
                        is_unposted = True
                        break
            if is_unposted:
                unposted_rows.add(r_idx)
        wb.close()
    except Exception:
        pass
    return unposted_rows


def read_odoo(path):
    xls = pd.ExcelFile(path)
    sheets = xls.sheet_names
    if "Giao dịch" in sheets:  # bản dễ đọc
        d = pd.read_excel(xls, sheet_name="Giao dịch", dtype=str)
        num = lambda c: pd.to_numeric(d[c], errors="coerce").fillna(0)
        partner_col = d["Đối tác (Odoo)"] if "Đối tác (Odoo)" in d.columns else ""
        acc_no_col = d["TK đối tác"] if "TK đối tác" in d.columns else ""
        flow_cat_col = d["Loại thu/chi"] if "Loại thu/chi" in d.columns else ""
        luong_col = d["Luồng thu"] if "Luồng thu" in d.columns else ""
        cancu_col = d["Căn cứ nhận diện"] if "Căn cứ nhận diện" in d.columns else ""
        out = pd.DataFrame({
            "acct": d["Tài khoản (sổ)"], "code": d["Mã giao dịch"],
            "time": pd.to_datetime(d["Ngày giờ (VN)"], errors="coerce"),
            "debit": num("Ghi nợ (tiền ra)"), "credit": num("Ghi có (tiền vào)"),
            "payee": d["Người thụ hưởng / chuyển"], "desc": d["Diễn giải"], "key": d["Khóa giao dịch"],
            "o_state": d["Đối chiếu phiếu"], "o_phieu": d["Phiếu MISA"], "partner": partner_col,
            "partner_acc": acc_no_col, "flow_cat": flow_cat_col, "luong_thu": luong_col, "can_cu": cancu_col,
            "src_row": d.index + 2,
        })
    elif "Data" in sheets:  # bản raw (nhiều trường)
        d = pd.read_excel(xls, sheet_name="Data", dtype=str)
        num = lambda c: pd.to_numeric(d[c], errors="coerce").fillna(0)
        partner_col = d["matched_partner_id"] if "matched_partner_id" in d.columns else ""
        acc_no_col = d["beneficiary_acct_no"] if "beneficiary_acct_no" in d.columns else ""
        flow_cat_col = d["flow_category"] if "flow_category" in d.columns else ""
        out = pd.DataFrame({
            "acct": d["bank_account_desc"], "code": d["trans_serial"],
            "time": pd.to_datetime(d["trans_time"], errors="coerce") + pd.Timedelta(hours=TZ_OFFSET),
            "debit": num("debit_amount"), "credit": num("credit_amount"),
            "payee": d["beneficiary_acct_name"], "desc": d["remark"], "key": d["tran_key"],
            "o_state": d["match_state"], "o_phieu": d["matched_payment_ref"], "partner": partner_col,
            "partner_acc": acc_no_col, "flow_cat": flow_cat_col, "luong_thu": "", "can_cu": "",
            "src_row": d.index + 2,
        })
    else:
        sys.exit("File Odoo không có sheet 'Giao dịch' hoặc 'Data'.")
    for c in ("acct", "code", "payee", "desc", "key", "o_state", "o_phieu", "partner", "partner_acc", "flow_cat", "luong_thu", "can_cu"):
        out[c] = out[c].where(out[c].notna(), "").astype(str).str.strip()
    out["code"] = out["code"].str.upper()
    out["n_no"] = out["desc"].str.extract(r"\bN(\d{4,7})\b", expand=False)
    out["ref"] = out["code"].where(out["code"] != "", out["key"])  # giao dịch thẻ không có mã -> dùng khóa giao dịch
    out["date"] = out["time"].dt.normalize()
    # mã khế ước vay MB (vd 'Thu goc khe uoc LD2611970229') hoặc STK vay MSB (vd 'STK vay 30000395952') nằm trong diễn giải/mã
    loan_re = r"\b(LD\d{9,}|30000\d{6})\b"
    ext_loan_d = out["desc"].str.upper().str.extract(loan_re, expand=False)
    ext_loan_c = out["code"].fillna("").astype(str).str.upper().str.extract(loan_re, expand=False)
    out["ref_base"] = ext_loan_d.fillna(ext_loan_c).fillna(out["code"])
    # số tờ khai hải quan: 'HQDT+...+TK30901593 501+NDK...' (diễn giải ngân hàng có thể bị xuống dòng, chèn khoảng trắng giữa số)
    out["tk"] = out["desc"].str.upper().str.replace(r"\s+", "", regex=True).str.extract(r"TK(\d{9,12})", expand=False)
    return out.reset_index(drop=True)


def _finish_misa(d):
    d = d.copy()
    d["amt"] = pd.to_numeric(d["Số tiền"], errors="coerce").fillna(0)
    d["acct"] = d["Số tài khoản NH"].fillna("").astype(str).str.strip()
    d["Diễn giải"] = d["Diễn giải"].fillna("").astype(str)
    first = d["Diễn giải"].str.extract(r"^\s*([A-Za-z0-9]{6,})\s*(?:;|\s+-\s+)", expand=False)
    ft = d["Diễn giải"].str.extract(r"\b(FT[A-Z0-9]{8,})", expand=False)
    d["code"] = first.fillna(ft).str.upper()
    d["unc_no"] = d["Số chứng từ"].str.extract(r"UNC(\d+)", expand=False)
    loai = d["Loại chứng từ"].fillna("")
    d["is_ctnb"] = loai.str.contains(r"nội\s*bộ|noi\s*bo", case=False, regex=True)  # phiếu chuyển tiền nội bộ
    d["is_thu"] = loai.str.contains("Thu", case=False) & ~d["is_ctnb"]
    d["date"] = to_day(d["Ngày chứng từ"])
    d["tk_tokens"] = d["Diễn giải"].str.findall(r"\d{10,13}")
    d["ref_base"] = d["Diễn giải"].str.upper().str.extract(r"\b([A-Z]{2}\d{9,}|30000\d{6})", expand=False)  # vd LD2611810490-04 -> LD2611810490, 30000390819-01 -> 30000390819
    d["is_unposted"] = d["is_unposted"].fillna(False).astype(bool) if "is_unposted" in d.columns else False
    return d.reset_index(drop=True)


def is_payment_file(path):
    try:
        cols = pd.read_excel(path, sheet_name="Data", nrows=0).columns
    except Exception:
        return False
    return "mi_bank_account_id" in cols and "payment_type" in cols


def learn_guid_map(pay, odoo, map_path):
    """Học mã tài khoản MISA -> tên sổ Odoo: nạp danh mục guid_taikhoan.json và tự học bổ sung từ các phiếu đã ghép."""
    saved = {}
    base_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), GUID_MAP_FILE)
    if os.path.exists(base_file):
        try:
            with open(base_file, encoding="utf-8") as f:
                saved = json.load(f)
        except (Exception, SystemExit):
            pass
    if os.path.exists(map_path) and os.path.abspath(map_path) != os.path.abspath(base_file):
        try:
            with open(map_path, encoding="utf-8") as f:
                saved.update(json.load(f))
        except (Exception, SystemExit):
            pass
    o = odoo[odoo.o_phieu != ""].copy()
    o["phieu"] = o.o_phieu.str.extract(r"([A-Za-z]{2,}\d+)", expand=False)
    o = o.dropna(subset=["phieu"]).drop_duplicates(["phieu", "acct"])
    pm = pay.merge(o[["phieu", "acct"]].rename(columns={"acct": "acct_o"}), left_on="Số chứng từ", right_on="phieu", how="left")
    learned, warn = {}, []
    for g, grp in pm.groupby("mi_bank_account_id"):
        votes = grp["acct_o"].dropna().value_counts()
        if len(votes):
            learned[g] = votes.index[0]
            share = votes.iloc[0] / votes.sum()
            if share < 0.8:
                warn.append(f"  {g}: các phiếu trỏ về nhiều tài khoản {dict(votes)}, đang lấy '{votes.index[0]}' - kiểm tra lại")
    final = {**learned, **{k: v for k, v in saved.items() if v}}  # giá trị trong file json / base_file được ưu tiên
    for g in pay["mi_bank_account_id"].dropna().unique():
        final.setdefault(g, "")
    try:
        with open(map_path, "w", encoding="utf-8") as f:
            json.dump(final, f, ensure_ascii=False, indent=2)
        if os.path.exists(base_file) and os.path.abspath(map_path) != os.path.abspath(base_file):
            with open(base_file, "w", encoding="utf-8") as f:
                json.dump(final, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return final, warn


def read_payments(path, odoo):
    """Phiếu thu/chi từ account.payment (file do odoo_lay_giaodich.py --model account.payment xuất) -> cùng cột như file MISA xuất tay."""
    p = pd.read_excel(path, sheet_name="Data", dtype=str)
    p["src_row"] = p.index + 2  # số dòng trong file (dòng 1 là tiêu đề)
    n0 = len(p)
    if "state" in p.columns:
        p = p[p["state"].fillna("posted") == "posted"]
    p = p.rename(columns={"name": "Số chứng từ"}).copy()
    p["Số chứng từ"] = p["Số chứng từ"].fillna("").astype(str).str.strip()
    folder = os.path.dirname(os.path.abspath(path))
    gmap, warn = learn_guid_map(p, odoo, os.path.join(folder, GUID_MAP_FILE))
    p["Số tài khoản NH"] = p["mi_bank_account_id"].map(lambda g: gmap.get(g) or f"(chưa rõ TK) {str(g)[:8]}")
    d = pd.DataFrame({
        "Số chứng từ": p["Số chứng từ"], "Ngày chứng từ": p["date"],
        "Loại chứng từ": p["payment_type"].map({"inbound": "Thu tiền gửi", "outbound": "Chi tiền gửi"}).fillna(""),
        "Số tài khoản NH": p["Số tài khoản NH"], "Số tiền": p["amount"],
        "Diễn giải": p["ref"], "Đối tượng": p["partner_id"].fillna("") if "partner_id" in p.columns else "",
        "src_row": p["src_row"],
    })
    print(f"Phiếu từ Odoo: {len(d)} phiếu posted" + (f" (bỏ {n0 - len(p)} phiếu chưa posted)" if n0 != len(p) else ""))
    if "mi_sync_date" in p.columns:
        last = pd.to_datetime(p["mi_sync_date"], errors="coerce").max()
        if pd.notna(last):
            print(f"Sync MISA -> Odoo mới nhất: {last + pd.Timedelta(hours=TZ_OFFSET):%d/%m/%Y %H:%M} (giờ VN). Phiếu nhập trên MISA sau mốc này chưa có.")
    print("Tài khoản NH của phiếu (mã MISA -> sổ Odoo):")
    for g, v in gmap.items():
        print(f"  {g[:8]}... -> {v or '(CHƯA BIẾT - điền vào ' + GUID_MAP_FILE + ')'}")
    for w in warn:
        print(w)
    return _finish_misa(d)


def read_misa_quy(path):
    """Nạp file MISA tab Quỹ (phân hệ tiền mặt / DHP). Gán tài khoản mặc định và tiền tố Q cho dòng gốc."""
    if not path or not os.path.exists(path):
        return None
    h = _header_row(path, 0, "Số chứng từ")
    d = pd.read_excel(path, header=h, dtype={"Số chứng từ": str, "Số tiền": object})
    d = d[d["Số chứng từ"].notna() & d["Ngày chứng từ"].notna()].copy()
    d["src_row"] = [f"Q{i + h + 2}" for i in d.index]
    d["Số tài khoản NH"] = "19077100539016-BLIEN@DHP_TCB_TT"
    if "Loại chứng từ" not in d.columns:
        d["Loại chứng từ"] = d["Số chứng từ"].map(lambda s: "Chi tiền" if str(s).startswith("PC") else ("Thu tiền" if str(s).startswith("PT") else ""))
    else:
        d["Loại chứng từ"] = d["Loại chứng từ"].fillna("").replace("", None).fillna(
            d["Số chứng từ"].map(lambda s: "Chi tiền" if str(s).startswith("PC") else ("Thu tiền" if str(s).startswith("PT") else ""))
        )

    # Nhận diện các bút toán chưa ghi sổ (chữ màu xanh lá / xanh lam / bỏ ghi trên MISA)
    unposted_rows = get_unposted_excel_rows(path, sheet_idx=0, header_row=h)
    excel_rows = d.index + h + 2
    is_unp = excel_rows.isin(unposted_rows) | d.apply(lambda r: is_unposted_row_by_col(r, d.columns), axis=1)
    d["is_unposted"] = is_unp.fillna(False).astype(bool)
    if is_unp.any():
        dropped = d[is_unp]
        unc_list = [str(x) for x in dropped["Số chứng từ"].dropna().unique() if str(x).strip()]
        unc_preview = ", ".join(unc_list[:8]) + ("..." if len(unc_list) > 8 else "")
        print(f"Nhận diện {len(dropped)} bút toán MISA Quỹ chưa ghi sổ (chữ màu xanh / chưa hạch toán): {unc_preview}")

    return _finish_misa(d)


def read_misa(path, odoo=None):
    if is_payment_file(path):
        if odoo is None:
            sys.exit("Cần dữ liệu Odoo để nhận diện tài khoản ngân hàng của phiếu.")
        return read_payments(path, odoo)
    h = _header_row(path, 0, "Số chứng từ")
    d = pd.read_excel(path, header=h, dtype={"Số tài khoản NH": str, "Số chứng từ": str})
    d["src_row"] = d.index + h + 2  # số dòng trong file Excel (để tìm lại dòng gốc)
    d = d[d["Số chứng từ"].notna() & d["Ngày chứng từ"].notna()].copy()  # bỏ dòng tổng cuối file

    # Nhận diện các bút toán chưa ghi sổ (chữ màu xanh lá / xanh lam / bỏ ghi trên MISA)
    unposted_rows = get_unposted_excel_rows(path, sheet_idx=0, header_row=h)
    excel_rows = d.index + h + 2
    is_unp = excel_rows.isin(unposted_rows) | d.apply(lambda r: is_unposted_row_by_col(r, d.columns), axis=1)
    d["is_unposted"] = is_unp.fillna(False).astype(bool)
    if is_unp.any():
        dropped = d[is_unp]
        unc_list = [str(x) for x in dropped["Số chứng từ"].dropna().unique() if str(x).strip()]
        unc_preview = ", ".join(unc_list[:8]) + ("..." if len(unc_list) > 8 else "")
        print(f"Nhận diện {len(dropped)} bút toán MISA chưa ghi sổ (chữ màu xanh / chưa hạch toán): {unc_preview}")

    return _finish_misa(d)


# ---------------------------------------------------------------- chuẩn hóa tài khoản, cắt ngày, loại trùng
def acct_key(label):
    """Khóa của tài khoản = dãy số đứng đầu nhãn ('13820587297015-BLIEN_TCB_TT' -> '13820587297015')."""
    m = re.match(r"^\s*(\d{6,})", str(label or ""))
    return m.group(1) if m else str(label or "").strip()


def is_fx(label):
    return bool(FX_PATTERN.search(str(label or "")))


def is_card(label):
    return bool(CARD_SUFFIXES) and str(label or "").upper().endswith(tuple(CARD_SUFFIXES))


def unify_accounts(odoo, misa):
    """Gộp các nhãn cùng 1 số tài khoản về 1 nhãn chuẩn (ưu tiên nhãn có hậu tố '-TÊN_SỔ', rồi nhãn nhiều dòng nhất)."""
    labels = pd.concat([odoo.acct, misa.acct]).astype(str).str.strip()
    labels = labels[(labels != "") & ~labels.str.startswith("(chưa rõ")]
    cnt = labels.value_counts()
    best = {}
    for lab, n in cnt.items():
        k = acct_key(lab)
        cand = ("-" in lab, int(n), len(lab))
        if k not in best or cand > best[k][0]:
            best[k] = (cand, lab)
    canon = {k: v[1] for k, v in best.items()}

    def f(lab):
        lab_s = str(lab).strip()
        if not lab_s or lab_s.startswith("(chưa rõ"):
            return lab
        return canon.get(acct_key(lab_s), lab)

    notes = []
    for lab in cnt.index:
        c = f(lab)
        if c != lab:
            notes.append(f"Gộp nhãn tài khoản '{lab}' -> '{c}' (Odoo {int((odoo.acct == lab).sum())} dòng, "
                         f"MISA {int((misa.acct == lab).sum())} dòng)")
    odoo, misa = odoo.copy(), misa.copy()
    odoo["acct_orig"] = odoo.acct
    odoo["acct"] = odoo.acct.map(f)
    misa["acct"] = misa.acct.map(f)
    return odoo, misa, notes


def clip_dates(misa, odoo):
    """Chỉ đối chiếu trong khoảng ngày chung của 2 file để không báo lệch giả ở phần chỉ có 1 phía."""
    notes = []
    od, md = odoo.date.dropna(), misa.date.dropna()
    if od.empty or md.empty:
        return misa, odoo, notes
    lo, hi = max(od.min(), md.min()), min(od.max(), md.max())
    if lo > hi:
        notes.append("CẢNH BÁO: khoảng ngày của file Odoo và file MISA không giao nhau, không cắt.")
        return misa, odoo, notes
    if (od.min(), od.max()) != (md.min(), md.max()):
        out_o = (odoo.date < lo) | (odoo.date > hi)
        out_m = (misa.date < lo) | (misa.date > hi)
        notes.append(f"Hai file khác khoảng ngày (Odoo {od.min():%d/%m/%Y}-{od.max():%d/%m/%Y}, MISA {md.min():%d/%m/%Y}-"
                     f"{md.max():%d/%m/%Y}) -> chỉ đối chiếu {lo:%d/%m/%Y}-{hi:%d/%m/%Y}; bỏ {int(out_o.sum())} dòng Odoo, "
                     f"{int(out_m.sum())} dòng MISA nằm ngoài khoảng.")
        odoo, misa = odoo[~out_o], misa[~out_m]
    return misa.reset_index(drop=True), odoo.reset_index(drop=True), notes


REMOVED_COLS = ["Mã giao dịch", "Tài khoản", "Chiều", "Số tiền", "Ngày", "Giờ bị loại (VN)", "Nhãn gốc bị loại",
                "Dòng bị loại (file Odoo)", "Dòng giữ lại (file Odoo)", "Giờ giữ lại (VN)", "Lý do"]


def dedupe_odoo(odoo):
    """Loại giao dịch trùng: cùng mã + số tiền + chiều, cùng tài khoản (sau khi gộp nhãn) nhưng khác nhãn gốc.
    Giữ dòng có nhãn gốc đầy đủ; cùng mã ở 2 tài khoản khác nhau, hoặc trùng ngay trong 1 nhãn gốc thì chỉ cảnh báo."""
    o = odoo.copy()
    o["dir"] = (o.debit > 0).map({True: "N", False: "C"})
    o["amt_abs"] = o.debit + o.credit
    drop, rec, warns = [], [], []
    sub = o[o.code != ""]
    for (code, amt, d), grp in sub.groupby(["code", "amt_abs", "dir"]):
        if len(grp) < 2:
            continue
        accts = list(grp.acct.unique())
        rows_txt = ", ".join(str(x) for x in grp.src_row)
        if len(accts) > 1:
            warns.append(f"Cùng mã {code}, số tiền {amt:,.0f}, cùng chiều nhưng ở {len(accts)} tài khoản khác nhau "
                         f"({' | '.join(accts)}; dòng {rows_txt} trong file Odoo) - KHÔNG tự loại, cần kiểm tra.")
            continue
        keep = grp[grp.acct_orig == grp.acct]
        if keep.empty:
            keep = grp.iloc[[0]]
        extra = grp.drop(index=keep.index)
        if len(keep) > 1:
            warns.append(f"Cùng mã {code}, số tiền {amt:,.0f}, cùng chiều xuất hiện {len(keep)} lần trong cùng tài khoản "
                         f"{accts[0]} (dòng {rows_txt}) - giữ nguyên, cần kiểm tra.")
        k0 = keep.iloc[0]
        for i, r in extra.iterrows():
            drop.append(i)
            rec.append({"Mã giao dịch": code, "Tài khoản": r.acct, "Chiều": "Nợ" if d == "N" else "Có", "Số tiền": amt,
                        "Ngày": r.date, "Giờ bị loại (VN)": r.time, "Nhãn gốc bị loại": r.acct_orig,
                        "Dòng bị loại (file Odoo)": int(r.src_row), "Dòng giữ lại (file Odoo)": int(k0.src_row),
                        "Giờ giữ lại (VN)": k0.time,
                        "Lý do": "Cùng mã, số tiền, chiều; khác nhãn tài khoản gốc (nhãn thiếu hậu tố)"})
    # Loại trùng kỹ thuật STAN: cùng tài khoản STAN, cùng ngày, cùng số tiền Nợ
    # Nếu có 2 dòng cùng chứa mã tham chiếu ngân hàng Q\d{7} trong diễn giải: giữ dòng có tên NCC (payee) và giờ thật, loại dòng chung chung
    stan_mask = o.acct.str.contains("STAN", case=False, na=False) & (o.debit > 0)
    stan_sub = o[stan_mask & (~o.index.isin(drop))]
    stan_q = stan_sub["desc"].str.extract(r"\b(Q\d{7})\b", expand=False)
    for q_code, grp in stan_sub[stan_q.notna()].groupby(stan_q):
        if len(grp) >= 2:
            for (amt, dt), sub_grp in grp.groupby(["amt_abs", "date"]):
                if len(sub_grp) >= 2:
                    with_payee = sub_grp[sub_grp.payee.str.strip() != ""]
                    keep = with_payee.iloc[[0]] if not with_payee.empty else sub_grp.iloc[[0]]
                    extra = sub_grp.drop(index=keep.index)
                    k0 = keep.iloc[0]
                    for i, r in extra.iterrows():
                        if i not in drop:
                            drop.append(i)
                            rec.append({"Mã giao dịch": r.code, "Tài khoản": r.acct, "Chiều": "Nợ", "Số tiền": amt,
                                        "Ngày": r.date, "Giờ bị loại (VN)": r.time, "Nhãn gốc bị loại": r.acct_orig,
                                        "Dòng bị loại (file Odoo)": int(r.src_row), "Dòng giữ lại (file Odoo)": int(k0.src_row),
                                        "Giờ giữ lại (VN)": k0.time,
                                        "Lý do": f"Trùng mã tham chiếu ngân hàng {q_code} (General Posting); giữ dòng có tên NCC"})
    removed_rows = o.loc[drop].drop(columns=["dir", "amt_abs"])
    clean = o.drop(index=drop).drop(columns=["dir", "amt_abs"]).reset_index(drop=True)
    return clean, removed_rows, pd.DataFrame(rec, columns=REMOVED_COLS), warns


# ---------------------------------------------------------------- ghép
ROW_COLS = ["Trạng thái", "Nhóm", "Luồng thu", "Căn cứ nhận diện", "Cách ghép", "Ngày", "Tài khoản", "Số chứng từ MISA", "Đối tượng MISA", "Diễn giải MISA",
            "Số tiền MISA", "Mã GD Odoo", "Giờ GD (VN)", "Người hưởng/chuyển (Odoo)", "Diễn giải Odoo", "Số tiền Odoo",
            "Chênh lệch (MISA - Odoo)", "Chênh ngày (Odoo - MISA)", "Odoo đang ghép phiếu", "So với Odoo", "Ghi chú",
            "Dòng MISA (file)", "Dòng Odoo (file)"]
NB_COLS = ["Trạng thái", "Nhóm", "Cách ghép", "Ngày", "Số chứng từ MISA", "Diễn giải MISA", "Số tiền MISA",
           "TK chuyển đi (Nợ)", "Mã GD Nợ", "Giờ Nợ (VN)", "Số tiền Nợ", "TK nhận (Có)", "Mã GD Có", "Giờ Có (VN)",
           "Số tiền Có", "Diễn giải Nợ (Odoo)", "Diễn giải Có (Odoo)", "Đối tượng MISA", "Ghi chú", "Dòng MISA (file)",
           "Dòng Nợ (file Odoo)", "Dòng Có (file Odoo)"]


def _src(v):
    """Số dòng nguồn -> chuỗi ('' nếu thiếu)."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    return v if isinstance(v, str) else str(int(v))


def _near(d1, d2):
    """True nếu 2 ngày lệch nhau không quá DATE_TOL (thiếu ngày thì coi như gần)."""
    return pd.isna(d1) or pd.isna(d2) or abs((d1 - d2).days) <= DATE_TOL


def _merge_m(rows):
    """Gộp nhiều dòng MISA (chi lô) thành 1 dòng giả để đưa vào _row."""
    return pd.Series({"Số chứng từ": ", ".join(rows["Số chứng từ"].astype(str)),
                      "Đối tượng": ", ".join(dict.fromkeys(rows["Đối tượng"].fillna("").astype(str))),
                      "Diễn giải": " | ".join(rows["Diễn giải"].astype(str)),
                      "amt": rows["amt"].sum(), "date": rows["date"].min(),
                      "src_row": ", ".join(_src(x) for x in rows["src_row"])})


def _row(status, how, acct, m, o_rows, note="", group=None, luong_thu="", can_cu="", doi_tac_override=""):
    """m: dòng MISA (Series|None); o_rows: DataFrame các dòng Odoo đã ghép (có thể rỗng)."""
    has_m, has_o = m is not None, o_rows is not None and len(o_rows) > 0
    m_amt = float(m["amt"]) if has_m else None
    o_amt = float(o_rows["debit"].sum() + o_rows["credit"].sum()) if has_o else None
    diff = (m_amt - o_amt) if (has_m and has_o) else (m_amt if has_m else (-o_amt if has_o else None))
    if group == "Chưa ghi sổ (Chưa hạch toán trên MISA)" or status == "Chưa ghi sổ":
        diff = None
    j = lambda col: ", ".join(o_rows[col].astype(str)) if has_o else ""
    d_m = m["date"] if has_m else pd.NaT
    d_o = o_rows["date"].min() if has_o else pd.NaT
    lech = int((d_o - d_m).days) if (pd.notna(d_m) and pd.notna(d_o)) else None
    ph = ", ".join(x for x in o_rows["o_phieu"].astype(str) if x) if has_o else ""
    cmp_odoo = ""
    if group == "Chưa ghi sổ (Chưa hạch toán trên MISA)" or status == "Chưa ghi sổ":
        cmp_odoo = "MISA chưa ghi sổ"
    elif has_m and has_o:
        nums = [x for x in str(m["Số chứng từ"]).split(", ") if x]
        if not ph:
            cmp_odoo = "Odoo chưa ghép phiếu"
        elif not any(n in ph for n in nums):
            cmp_odoo = "Odoo ghép phiếu khác"
    if lech:
        note = (note + "; " if note else "") + f"Lệch ngày {lech:+d}"
    # Tự động nhận diện Luồng thu nếu là giao dịch Thu (Có) mà chưa được gán sẵn
    doi_tac_traced = ""
    if not luong_thu and ((has_o and o_rows["credit"].sum() > 0) or (has_m and getattr(m, "is_thu", False))):
        if classify_receipt:
            try:
                p_dir = load_partner_directory()
                b_acc = o_rows.iloc[0].get("partner_acc", "") if has_o and "partner_acc" in o_rows.columns else ""
                b_name = o_rows.iloc[0].get("payee", "") if has_o else ""
                if str(b_name).strip() in ("False", "None"):
                    b_name = ""
                rem = o_rows.iloc[0].get("desc", "") if has_o else (m.get("Diễn giải", "") if has_m else "")
                p_m = o_rows.iloc[0].get("partner", "") if has_o else ""
                f_cat = o_rows.iloc[0].get("flow_cat", "") if has_o else ""
                m_p = m.get("Đối tượng", "") if has_m else ""
                amt_val = o_rows["credit"].sum() if has_o else (m.get("amt", 0) if has_m else 0)
                res = classify_receipt(
                    beneficiary_acct_no=b_acc, beneficiary_acct_name=b_name, remark=rem,
                    amount=amt_val, matched_partner_id=p_m, flow_category=f_cat,
                    misa_partner=m_p, directory=p_dir
                )
                luong_thu = res.get("luong_thu", "")
                can_cu = res.get("can_cu", "")
                doi_tac_traced = res.get("doi_tac", "")
            except (Exception, SystemExit):
                luong_thu = "Khách hàng thanh toán"
                can_cu = ""
        else:
            luong_thu = "Khách hàng thanh toán"
            can_cu = ""

    payee_display = j("payee")
    if not payee_display or payee_display.strip() in ("", "False", "None"):
        if doi_tac_override:
            payee_display = doi_tac_override
        elif doi_tac_traced:
            payee_display = doi_tac_traced

    default_group = {"Khớp": "Khớp", "Khớp - cần xem lại": "Khớp - cần xem lại", "Lệch tiền": "Lệch tiền"}
    return {
        "Trạng thái": status, "Nhóm": group or default_group.get(status, status),
        "Luồng thu": luong_thu, "Căn cứ nhận diện": can_cu, "Cách ghép": how,
        "Ngày": d_m if pd.notna(d_m) else d_o, "Tài khoản": acct,
        "Số chứng từ MISA": m["Số chứng từ"] if has_m else "",
        "Đối tượng MISA": m["Đối tượng"] if has_m else "",
        "Diễn giải MISA": m["Diễn giải"] if has_m else "",
        "Số tiền MISA": m_amt,
        "Mã GD Odoo": j("ref"),
        "Giờ GD (VN)": o_rows["time"].min() if has_o else pd.NaT,
        "Người hưởng/chuyển (Odoo)": payee_display,
        "Diễn giải Odoo": " | ".join(o_rows["desc"].astype(str)) if has_o else "",
        "Số tiền Odoo": o_amt,
        "Chênh lệch (MISA - Odoo)": diff,
        "Chênh ngày (Odoo - MISA)": lech,
        "Odoo đang ghép phiếu": ", ".join(x for x in (o_rows["o_phieu"].where(o_rows["o_phieu"] != "", o_rows["o_state"])).astype(str)) if has_o else "",
        "So với Odoo": cmp_odoo,
        "Ghi chú": note,
        "Dòng MISA (file)": _src(m.get("src_row")) if has_m else "",
        "Dòng Odoo (file)": ", ".join(_src(x) for x in o_rows["src_row"]) if has_o else "",
    }


TIGHT_SECONDS = 15  # cặp Nợ/Có lệch giờ không quá ngần này giây được chọn dù còn cặp khác trong PAIR_SECONDS...
MARGIN_SECONDS = 30  # ...miễn là mọi cặp cạnh tranh lệch giờ >= max(MARGIN_SECONDS, 5 x độ lệch của cặp được chọn)
PAIR_SECONDS = 120  # 2 vế Nợ/Có của cùng 1 lệnh chuyển nội bộ hiện trên Odoo cách nhau tối đa ngần này giây


def _has_time(ts):
    """Có giờ thật (không phải mốc 00:00 UTC - nguồn chỉ có ngày)."""
    if pd.isna(ts):
        return False
    tod = ts - ts.normalize()
    return tod not in (pd.Timedelta(0), pd.Timedelta(hours=TZ_OFFSET))  # 00:00 hoặc 07:00 = nguồn chỉ có ngày


def _dsec(a, b):
    """Độ lệch giờ giữa 2 giao dịch (giây); None nếu một bên chỉ có ngày."""
    return abs((a - b).total_seconds()) if _has_time(a) and _has_time(b) else None


def _pick_leg(cand, t_ref):
    """Chọn vế còn thiếu trong các ứng viên cùng số tiền: duy nhất thì nhận; nhiều ứng viên thì nhận vế lệch giờ ít nhất
    so với vế đã có, miễn là sát giờ (<= PAIR_SECONDS) và không có ứng viên thứ 2 cũng sát giờ."""
    if cand.empty:
        return None, ""
    if len(cand) == 1:
        return cand.index[0], "Số tiền + ngày (cần xem lại)"
    dt = cand.time.map(lambda t: _dsec(t, t_ref))
    if dt.isna().any():
        return None, ""
    dt = dt.sort_values(kind="stable")
    if dt.iloc[0] > PAIR_SECONDS or dt.iloc[1] <= PAIR_SECONDS:
        return None, ""
    return dt.index[0], "Số tiền + giờ gần nhau (cần xem lại)"


def _parse_num_flexible(s):
    """Phân tích chuỗi số linh hoạt theo chuẩn VN/QT:
    '17.000' -> [17000.0, 17.0], '10880.6' -> [10880.6], '10,880.60' -> [10880.6]"""
    s = s.strip()
    if not s:
        return []
    res = []
    if "," in s and "." in s:
        if s.rfind(".") > s.rfind(","):
            s_clean = s.replace(",", "")
        else:
            s_clean = s.replace(".", "").replace(",", ".")
        try:
            res.append(float(s_clean))
        except ValueError:
            pass
    elif "." in s:
        parts = s.split(".")
        if len(parts) == 2 and len(parts[1]) == 3:
            try:
                res.append(float(s.replace(".", "")))
            except ValueError:
                pass
        try:
            res.append(float(s))
        except ValueError:
            pass
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) == 3:
            try:
                res.append(float(s.replace(",", "")))
            except ValueError:
                pass
        try:
            res.append(float(s.replace(",", ".")))
        except ValueError:
            pass
    else:
        try:
            res.append(float(s))
        except ValueError:
            pass
    return res


def _extract_ctnb_codes(desc_s):
    s = str(desc_s).upper()
    # 1. Các mã giao dịch ngân hàng chuẩn: FT..., FX..., LD..., chuỗi chữ số dài
    ft_fx = set(re.findall(r"\b(FT[A-Z0-9]{6,}|FX[A-Z0-9]{6,}|LD\d{9,}|[A-Z]{2,}\d{6,}|\d{12,})\b", s))
    # 2. Các token >= 4 ký tự trước dấu ';'
    first_part = s.split(";")[0].strip()
    toks = set(re.findall(r"[A-Z0-9]{4,}", first_part))
    all_c = ft_fx | toks
    STOPWORDS = {"CHUYEN", "TIEN", "KHOAN", "THANH", "TOAN", "NOIBO", "NGOAITE", "NGOAI", "BAN_NGOAITE"}
    return {c for c in all_c if c not in STOPWORDS}


def match_ctnb(nb, odoo):
    """Phiếu chuyển tiền nội bộ của MISA (không có số tài khoản): mỗi phiếu = 1 giao dịch Nợ (TK chuyển đi) +
    1 giao dịch Có (TK nhận) trên Odoo. Trả về (bảng kết quả, tập chỉ số dòng Odoo đã dùng)."""
    used, found, extra = set(), {}, {}
    tok = lambda s_: set(re.findall(r"[A-Z0-9]{4,}", str(s_).upper().split(";")[0]))
    od = odoo.copy()
    od["amt"] = od.debit + od.credit
    # 1) theo mã nằm trong diễn giải phiếu
    for vi, v in nb.iterrows():
        t = _extract_ctnb_codes(v["Diễn giải"])
        t_long = {x for x in t if len(x) >= 6}
        cand = od[(od.code.isin(t) | od.desc.str.upper().apply(lambda d: any(x in d for x in t_long)))
                  & (~od.index.isin(used)) & ((od.amt - v["amt"]).abs() <= TOL)]
        for side, col in (("N", "debit"), ("C", "credit")):
            c = cand[(cand[col] > 0) & (~cand.index.isin(used))]
            if len(c):
                found.setdefault(vi, {})[side] = (c.index[0], "Mã giao dịch")
                used.add(c.index[0])

        # 1b) Nếu chưa tìm thấy vế nào nhưng có mã thuộc giao dịch ngoại tệ (FX)
        if not found.get(vi):
            cand_fx = od[(od.code.isin(t)) & (~od.index.isin(used)) & od.acct.map(is_fx)]
            for side, col in (("N", "debit"), ("C", "credit")):
                c = cand_fx[(cand_fx[col] > 0) & (~cand_fx.index.isin(used))]
                if len(c):
                    found.setdefault(vi, {})[side] = (c.index[0], "Bán ngoại tệ (FX)")
                    used.add(c.index[0])
                    break

    for vi in nb.index:
        found.setdefault(vi, {})
    # 2a) phiếu đã có 1 vế (theo mã): vế còn lại = cùng số tiền, khác tài khoản, gần ngày, lệch giờ ít nhất so với vế đã có
    for vi, v in nb.iterrows():
        f = found[vi]
        if len(f) != 1:
            continue
        have = next(iter(f))
        ref = od.loc[f[have][0]]
        side, col = ("C", "credit") if have == "N" else ("N", "debit")
        cand = od[(od[col] > 0) & (~od.index.isin(used)) & ((od.amt - v["amt"]).abs() <= TOL) & (od.acct != ref.acct)]
        if len(cand):
            cand = cand[cand.date.map(lambda x: _near(x, v["date"]))]
        pick, how = _pick_leg(cand, ref.time)

        # Hỗ trợ ghép giao dịch Mua / Bán ngoại tệ (FX): Số tiền 2 vế khác nhau do tỷ giá hạch toán
        if pick is None:
            desc_v = str(v.get("Diễn giải") or "").lower()
            codes_v = _extract_ctnb_codes(v.get("Diễn giải") or "")
            is_fx_kw = any(k in desc_v for k in ["ngoại tệ", "usd", "eur", "bán", "fx"]) or is_fx(ref.acct)
            fx_cand = od[(od[col] > 0) & (~od.index.isin(used)) & (od.acct != ref.acct)]
            if len(fx_cand):
                fx_cand = fx_cand[fx_cand.date.map(lambda x: _near(x, v["date"]))]
            matched_fx = pd.DataFrame()

            # 1. Mã giao dịch của vế còn lại nằm ngay trong diễn giải phiếu MISA (VD: FT26310258744834)
            if not fx_cand.empty and codes_v:
                matched_fx = fx_cand[fx_cand.code.isin(codes_v)]
            # 2. Cùng mã giao dịch ngân hàng / Odoo (VD: FX2630907763)
            if matched_fx.empty and pd.notna(ref.code) and str(ref.code).strip():
                matched_fx = fx_cand[fx_cand.code == ref.code]
            # 3. Hoặc trích xuất số tiền ngoại tệ từ diễn giải MISA (VD: 17.000USD -> 17000; 10880.6USD -> 10880.6)
            if matched_fx.empty and is_fx_kw:
                fx_amts_raw = re.findall(r"([\d\.,]+)\s*(?:usd|eur|ngoại tệ)", desc_v)
                extracted_amts = []
                for fa in fx_amts_raw:
                    extracted_amts.extend(_parse_num_flexible(fa))
                if extracted_amts:
                    matched_fx = fx_cand[fx_cand.amt.apply(lambda a: any(abs(a - ea) <= 0.05 for ea in extracted_amts))]
                if matched_fx.empty:
                    # Trùng token diễn giải (VD: ICA500AEBA34)
                    t_ref = _extract_ctnb_codes(ref.desc)
                    if t_ref:
                        matched_fx = fx_cand[fx_cand.desc.str.upper().apply(lambda d: any(x in d for x in t_ref if len(x) >= 6))]
                if matched_fx.empty and hasattr(ref, "partner_acc") and ref.partner_acc:
                    # Đối tác tài khoản (partner_acc) trỏ đến tài khoản của nhau
                    matched_fx = fx_cand[fx_cand.acct.str.contains(str(ref.partner_acc), na=False)]
            if not matched_fx.empty:
                pick, how = _pick_leg(matched_fx, ref.time)
                if pick is not None:
                    how = "Bán ngoại tệ (FX)"

        if pick is not None:
            f[side] = (pick, how)
            used.add(pick)

    # 2b_fx) Với các phiếu FX còn sót lại chưa ghép được ở bước 1/2a
    pending_fx = [vi for vi in nb.index if not found[vi] and any(k in str(nb.loc[vi, "Diễn giải"]).lower() for k in ["ngoại tệ", "usd", "eur", "bán", "fx"])]
    for vi in pending_fx:
        v = nb.loc[vi]
        amt = v["amt"]
        c_cand = od[(od.credit > 0) & (~od.index.isin(used)) & ((od.amt - amt).abs() <= TOL) & (~od.acct.map(is_fx))]
        if len(c_cand):
            c_cand = c_cand[c_cand.date.map(lambda x: _near(x, v["date"]))]
        n_cand = od[(od.debit > 0) & (~od.index.isin(used)) & od.acct.map(is_fx)]
        if len(n_cand):
            n_cand = n_cand[n_cand.date.map(lambda x: _near(x, v["date"]))]

        fx_amts_raw = re.findall(r"([\d\.,]+)\s*(?:usd|eur|ngoại tệ)", str(v["Diễn giải"]).lower())
        ext_amts = []
        for fa in fx_amts_raw:
            ext_amts.extend(_parse_num_flexible(fa))
        if ext_amts and not n_cand.empty:
            n_matched = n_cand[n_cand.amt.apply(lambda a: any(abs(a - ea) <= 0.05 for ea in ext_amts))]
            if not n_matched.empty:
                n_cand = n_matched

        if len(c_cand) == 1 and len(n_cand) == 1:
            c_i, n_i = c_cand.index[0], n_cand.index[0]
            found[vi]["C"] = (c_i, "Bán ngoại tệ (FX)")
            found[vi]["N"] = (n_i, "Bán ngoại tệ (FX)")
            used.update((c_i, n_i))
    # 2b) phiếu chưa có vế nào: ghép cặp Nợ-Có cùng số tiền, khác tài khoản, lệch giờ <= PAIR_SECONDS.
    #     Nhiều phiếu cùng số tiền thì gán lần lượt (phiếu xếp theo ngày, số chứng từ; cặp xếp theo giờ).
    pending = [vi for vi in nb.index if not found[vi]]
    groups = {}
    for vi in pending:
        groups.setdefault(round(float(nb.loc[vi, "amt"])), []).append(vi)
    for amt, vis in groups.items():
        vis = sorted(vis, key=lambda x: (nb.loc[x, "date"], str(nb.loc[x, "Số chứng từ"])))
        ok_date = lambda d: any(_near(d, nb.loc[x, "date"]) for x in vis)
        N = od[(od.debit > 0) & (~od.index.isin(used)) & ((od.amt - amt).abs() <= TOL)]
        C = od[(od.credit > 0) & (~od.index.isin(used)) & ((od.amt - amt).abs() <= TOL)]
        if not len(N) or not len(C):
            continue
        N, C = N[N.date.map(ok_date)], C[C.date.map(ok_date)]
        if not len(N) or not len(C):
            continue
        # cặp Nợ-Có khả dĩ: khác tài khoản, cả 2 vế có giờ thật, lệch <= PAIR_SECONDS
        left = {}
        n_items = [(n_i, n_r["time"], n_r["acct"]) for n_i, n_r in N[["time", "acct"]].iterrows()]
        c_items = [(c_i, c_r["time"], c_r["acct"]) for c_i, c_r in C[["time", "acct"]].iterrows()]
        for n_i, n_time, n_acct in n_items:
            for c_i, c_time, c_acct in c_items:
                if n_acct != c_acct:
                    dt = _dsec(n_time, c_time)
                    if dt is not None and dt <= PAIR_SECONDS:
                        left[(n_i, c_i)] = dt
        has_pairs = bool(left)
        sel = []  # (giờ vế Nợ, chỉ số Nợ, chỉ số Có, cách ghép)
        while left:
            best = None
            for (n_i, c_i), dt in sorted(left.items(), key=lambda kv: kv[1]):
                comp = [d for (a_, b_), d in left.items() if (a_, b_) != (n_i, c_i) and (a_ == n_i or b_ == c_i)]
                if not comp:  # mỗi vế chỉ có đúng 1 đối tác sát giờ
                    best = (n_i, c_i, "Số tiền + giờ gần nhau (cần xem lại)")
                    break
                if dt <= TIGHT_SECONDS and min(comp) >= max(MARGIN_SECONDS, 5 * dt):  # sát giờ rõ rệt so với mọi cặp khác
                    best = (n_i, c_i, "Số tiền + giờ sát nhau (cần xem lại)")
                    break
            if best is None:
                break
            sel.append((od.loc[best[0], "time"], best[0], best[1], best[2]))
            left = {k: v for k, v in left.items() if k[0] != best[0] and k[1] != best[1]}
        # còn đúng 1 phiếu, 1 vế Nợ, 1 vế Có chưa ghép và 1 trong 2 vế không có giờ: ghép theo loại trừ
        if sel and len(vis) - len(sel) == 1:
            used_n, used_c = {x[1] for x in sel}, {x[2] for x in sel}
            rem_n, rem_c = [i for i in N.index if i not in used_n], [i for i in C.index if i not in used_c]
            if len(rem_n) == 1 and len(rem_c) == 1 and od.acct[rem_n[0]] != od.acct[rem_c[0]] \
                    and _dsec(od.time[rem_n[0]], od.time[rem_c[0]]) is None:
                sel.append((od.time[rem_n[0]], rem_n[0], rem_c[0], "Số tiền + loại trừ, 1 vế không có giờ (cần xem lại)"))
        sel.sort(key=lambda x: x[0])
        if len(sel) > len(vis):  # nhiều lệnh hơn số phiếu: không biết phiếu nào ứng với lệnh nào
            continue
        if not sel and not has_pairs and len(vis) == 1 and len(N) == 1 and len(C) == 1 and N.iloc[0].acct != C.iloc[0].acct:
            sel = [(N.iloc[0].time, N.index[0], C.index[0], "Số tiền + ngày (cần xem lại)")]  # không có giờ để so: mỗi chiều chỉ có đúng 1 ứng viên
        for vi, (_, n_i, c_i, how) in zip(vis, sel):
            found[vi]["N"], found[vi]["C"] = (n_i, how), (c_i, how)
            used.update((n_i, c_i))
            if len(vis) > 1:
                extra[vi] = f"{len(vis)} phiếu cùng số tiền: gán theo thứ tự giờ, cần xem lại"
    rows = []
    for vi, v in nb.iterrows():
        f = found.get(vi, {})
        n = od.loc[f["N"][0]] if "N" in f else None
        c = od.loc[f["C"][0]] if "C" in f else None
        hows = sorted({h for _, h in f.values()})
        note = extra.get(vi, "")
        if n is not None and c is not None:
            is_clean = all(h in ("Mã giao dịch", "Bán ngoại tệ (FX)") for h in hows)
            if not is_clean:
                dt_nc = _dsec(n.time, c.time)
                n_toks = set(re.findall(r"[A-Z0-9]{6,}", str(n.desc).upper()))
                c_toks = set(re.findall(r"[A-Z0-9]{6,}", str(c.desc).upper()))
                common_toks = n_toks.intersection(c_toks)
                has_noibo = ("NOI BO" in str(n.desc).upper() or "NỘI BỘ" in str(n.desc).upper()) and \
                            ("NOI BO" in str(c.desc).upper() or "NỘI BỘ" in str(c.desc).upper())
                if common_toks or (dt_nc is not None and dt_nc <= 60 and has_noibo):
                    is_clean = True
                    hows.append("Khớp mã tham chiếu liên ngân hàng" if common_toks else "Khớp nội bộ tức thời")
            status = "Khớp" if is_clean else "Khớp - cần xem lại"
            group = "Chuyển nội bộ" if status == "Khớp" else "Chuyển nội bộ - cần xem lại"
            if n.acct == c.acct:
                note = (note + "; " if note else "") + "Cả 2 giao dịch cùng 1 tài khoản"
        elif n is not None or c is not None:
            status, group = "Chỉ thấy 1 phía", "Chuyển nội bộ - thiếu 1 phía"
            note = "Chưa thấy giao dịch Có tương ứng" if c is None else "Chưa thấy giao dịch Nợ tương ứng"
        else:
            status, group = "MISA có – Odoo không có", "Chuyển nội bộ - không thấy"
            note = "Không thấy giao dịch Nợ/Có nào của phiếu này trên Odoo"
        rows.append({
            "Trạng thái": status, "Nhóm": group, "Cách ghép": ", ".join(hows), "Ngày": v["date"],
            "Số chứng từ MISA": v["Số chứng từ"], "Diễn giải MISA": v["Diễn giải"], "Số tiền MISA": float(v["amt"]),
            "TK chuyển đi (Nợ)": n.acct if n is not None else "", "Mã GD Nợ": n.ref if n is not None else "",
            "Giờ Nợ (VN)": n.time if n is not None else pd.NaT, "Số tiền Nợ": float(n.debit) if n is not None else None,
            "TK nhận (Có)": c.acct if c is not None else "", "Mã GD Có": c.ref if c is not None else "",
            "Giờ Có (VN)": c.time if c is not None else pd.NaT, "Số tiền Có": float(c.credit) if c is not None else None,
            "Diễn giải Nợ (Odoo)": n.desc if n is not None else "", "Diễn giải Có (Odoo)": c.desc if c is not None else "",
            "Đối tượng MISA": v.get("Đối tượng", "") if hasattr(v, "get") else "", "Ghi chú": note, "Dòng MISA (file)": _src(v.get("src_row")),
            "Dòng Nợ (file Odoo)": _src(n.src_row) if n is not None else "",
            "Dòng Có (file Odoo)": _src(c.src_row) if c is not None else ""})
    # 3) Tự động ghép các cặp Nợ-Có chuyển tiền nội bộ trên Odoo (đặc biệt khi lấy chứng từ từ Odoo không có CTNB)
    PAT_NB = re.compile(r"chuyen.*noi bo|ck.*noi bo|chuyen khoan noi bo|internal|ibft.*noi bo", re.I)
    od_rem = od[~od.index.isin(used)]
    n_rem = od_rem[(od_rem.debit > 0) & od_rem.desc.str.contains(PAT_NB, regex=True)]
    c_rem = od_rem[(od_rem.credit > 0) & od_rem.desc.str.contains(PAT_NB, regex=True)]
    for n_i, n_r in n_rem.iterrows():
        if n_i in used:
            continue
        c_cand = c_rem[(~c_rem.index.isin(used)) & (c_rem.acct != n_r.acct) & ((c_rem.credit - n_r.debit).abs() <= TOL)]
        matched_c, how = None, ""
        for c_i, c_r in c_cand.iterrows():
            if (n_r.code and len(n_r.code) >= 6 and n_r.code in c_r.desc) or                (c_r.code and len(c_r.code) >= 6 and c_r.code in n_r.desc):
                matched_c, how = c_i, "Mã giao dịch"
                break
            dt = _dsec(n_r.time, c_r.time)
            if dt is not None and dt <= PAIR_SECONDS:
                matched_c, how = c_i, "Thời gian sát nhau"
                break
            if n_r.date == c_r.date:
                matched_c, how = c_i, "Cùng ngày, cùng số tiền"
                break
        if matched_c is not None:
            c_r = od.loc[matched_c]
            used.add(n_i)
            used.add(matched_c)
            rows.append({
                "Trạng thái": "Khớp - chuyển nội bộ",
                "Nhóm": "Chuyển nội bộ",
                "Cách ghép": how or "Tự động ghép Nợ-Có Odoo",
                "Ngày": n_r.date,
                "Số chứng từ MISA": "(Tự ghép nội bộ Odoo)",
                "Diễn giải MISA": f"Chuyển nội bộ {n_r.acct} -> {c_r.acct}",
                "Số tiền MISA": float(n_r.debit),
                "TK chuyển đi (Nợ)": n_r.acct,
                "Mã GD Nợ": n_r.ref,
                "Giờ Nợ (VN)": n_r.time,
                "Số tiền Nợ": float(n_r.debit),
                "TK nhận (Có)": c_r.acct,
                "Mã GD Có": c_r.ref,
                "Giờ Có (VN)": c_r.time,
                "Số tiền Có": float(c_r.credit),
                "Diễn giải Nợ (Odoo)": n_r.desc,
                "Diễn giải Có (Odoo)": c_r.desc,
                "Đối tượng MISA": "Nội bộ công ty",
                "Ghi chú": f"Tự động ghép nội bộ từ sao kê Odoo ({how})",
                "Dòng MISA (file)": "",
                "Dòng Nợ (file Odoo)": _src(n_r.src_row),
                "Dòng Có (file Odoo)": _src(c_r.src_row)
            })
    return pd.DataFrame(rows, columns=NB_COLS), used


def _find_subset(amts, target, kmin, kmax):
    """Tìm tập 2..kmax phần tử có tổng = target (số tiền VND nguyên). k=2,3 dùng bảng băm nên pool lớn vẫn nhanh."""
    ints = [int(round(a)) for a in amts]
    t, n = int(round(target)), len(ints)
    pos = {}
    for i, a in enumerate(ints):
        pos.setdefault(a, []).append(i)
    if kmin <= 2 <= kmax and n >= 2:
        for i, a in enumerate(ints):
            for j in pos.get(t - a, []):
                if j > i:
                    return (i, j)
    if kmin <= 3 <= kmax and 3 <= n <= 300:
        for i in range(n):
            for j in range(i + 1, n):
                for k in pos.get(t - ints[i] - ints[j], []):
                    if k > j:
                        return (i, j, k)
    for kk, limit in ((4, 40), (5, 20)):
        if kmin <= kk <= kmax and kk <= n <= limit:
            for combo in combinations(range(n), kk):
                if sum(ints[i] for i in combo) == t:
                    return combo
    return None


def _ld_note(o_rows):
    """Mô tả cấu thành của giao dịch Nợ khế ước: gốc / lãi."""
    d = o_rows["desc"].astype(str).str.upper()
    g, l = o_rows[d.str.contains(r"THU\s+GOC")], o_rows[d.str.contains(r"THU\s+LAI")]
    parts = []
    if len(g):
        parts.append(f"gốc {g.debit.sum():,.0f} ({len(g)} dòng)")
    if len(l):
        parts.append(f"lãi {l.debit.sum():,.0f} ({len(l)} dòng)")
    rest = len(o_rows) - len(g) - len(l)
    if rest:
        parts.append(f"khác {o_rows.debit.sum() - g.debit.sum() - l.debit.sum():,.0f} ({rest} dòng)")
    return "Odoo: " + ", ".join(parts) if parts else ""


def _pick_exact(ids, amts, target):
    """Từ danh sách giao dịch ứng viên, chọn tập có tổng = target: lấy tất cả, hoặc bỏ bớt 1-2 dòng."""
    if abs(sum(amts) - target) <= TOL:
        return list(ids)
    n = len(ids)
    for k in (1, 2):
        if n > k:
            for drop in combinations(range(n), k):
                if abs(sum(a for i, a in enumerate(amts) if i not in drop) - target) <= TOL:
                    return [x for i, x in enumerate(ids) if i not in drop]
    return None



def match_date_mismatch(mc, oc, used_m, used_o, acct, is_thu=False):
    """Bắt cặp các giao dịch cùng số tiền, cùng đối tác (hoặc số tiền độc nhất) nhưng bị lệch ngày hạch toán (2..45 ngày)."""
    rows = []
    rem_m = mc[~mc.index.isin(used_m)].sort_values("amt", ascending=False)
    rem_o = oc[~oc.index.isin(used_o)]
    if rem_m.empty or rem_o.empty:
        return rows

    fx = is_fx(acct)
    col_amt = "credit" if is_thu else "debit"

    for mi in rem_m.index:
        if mi in used_m:
            continue
        m_r = mc.loc[mi]
        m_amt = float(m_r["amt"])
        if m_amt < 100_000:
            continue
        m_d = m_r["date"]
        if pd.isna(m_d):
            continue
        ent_m = _ent(m_r, "M")

        cand = []
        for oi in rem_o.index:
            if oi in used_o:
                continue
            o_r = rem_o.loc[oi]
            o_d = o_r["date"]
            if pd.isna(o_d):
                continue
            diff_days = int((o_d - m_d).days)
            if abs(diff_days) < 2 or abs(diff_days) > 45:
                continue

            o_amt = float(o_r[col_amt])
            diff_amt = abs(o_amt - m_amt)

            is_amt_match = diff_amt <= TOL
            is_fx_match = False
            if not is_amt_match and ("STAN" in acct.upper() or fx or re.search(r"\bUSD\b|\bEUR\b|\bCNY\b", str(m_r.get("Diễn giải", "")).upper())):
                if (diff_amt / m_amt) <= 0.02 and diff_amt <= 5_000_000 and 0 <= diff_days <= 10:
                    is_fx_match = True

            if not (is_amt_match or is_fx_match):
                continue

            ent_o = _ent(o_r, "O")
            sim = entity_sim(ent_m, ent_o)

            dmh_m = re.findall(r"\bDMH\d+\b", str(m_r.get("Diễn giải", "")).upper())
            dmh_o = re.findall(r"\bDMH\d+\b", str(o_r.desc).upper())
            has_dmh_match = bool(dmh_m and dmh_o and set(dmh_m) & set(dmh_o))

            score = 0
            if has_dmh_match:
                score += 100
            if sim >= 0.7:
                score += 80
            elif sim >= 0.5:
                score += 50
            elif sim >= 0.3:
                score += 20

            cnt_o = (rem_o[col_amt] == o_amt).sum()
            cnt_m = (rem_m.amt == m_amt).sum()
            if is_amt_match and cnt_o == 1 and cnt_m == 1:
                score += 40

            if is_fx_match and "STAN" in acct.upper() and ("Q0000" in str(o_r.desc) or sim >= 0.3):
                score += 60

            if score >= 40:
                cand.append((oi, score, diff_days, sim, is_amt_match, is_fx_match))

        if not cand:
            continue

        cand.sort(key=lambda x: (-x[1], abs(x[2])))
        best = cand[0]
        oi, score, diff_days, sim, is_amt_match, is_fx_match = best

        o_r = rem_o.loc[oi]
        o_d = o_r["date"]
        diag_tags = []
        if m_d.day == o_d.month and m_d.month == o_d.day:
            diag_tags.append("[Đảo ngày/tháng MM/DD]")
        if m_d.day % 10 == o_d.day % 10 and abs(diff_days) in (10, 20):
            diag_tags.append("[Gõ nhầm hàng chục]")
        if diff_days > 0:
            diag_tags.append(f"[Hạch toán trước Debit Date {diff_days} ngày]")
        else:
            diag_tags.append(f"[Hạch toán sau Debit Date {abs(diff_days)} ngày]")

        diag_str = " ".join(diag_tags)
        action_note = f"MISA ghi {m_d:%d/%m/%Y}, Ngân hàng trừ {o_d:%d/%m/%Y} (lệch {diff_days:+d} ngày). Đề xuất: Sửa ngày MISA thành {o_d:%d/%m/%Y}. Tag: {diag_str}"
        if is_fx_match:
            action_note += f" (Chênh lệch tỷ giá: {abs(o_r[col_amt] - m_amt):,.0f} đ)"

        how = f"Khớp tiền/đối tác - Lệch {diff_days:+d} ngày"
        status = "Nghi ngờ sai ngày hạch toán"
        group = "Lệch ngày hạch toán (Cần sửa ngày MISA)"

        o_rows = oc.loc[[oi]]
        rows.append(_row(status, how, acct, m_r, o_rows, action_note, group))
        used_m.add(mi)
        used_o.add(oi)

    return rows


def match_chi(acct, misa, odoo, nb_debits=None):
    mc = misa[(misa.acct == acct) & (~misa.is_thu)]
    oc = odoo[(odoo.acct == acct) & (odoo.debit > 0)]
    is_unp = mc["is_unposted"].fillna(False) if "is_unposted" in mc.columns else pd.Series(False, index=mc.index)
    mc_unp = mc[is_unp]
    mc = mc[~is_unp]
    fx, card = is_fx(acct), is_card(acct)
    rows, used_m, used_o = [], set(), set()
    nb_debits = nb_debits or set()
    matched_codes = set()

    # Khoản chi TK DHP: nếu không có bất kỳ chứng từ MISA nào (chưa nạp file Quỹ) thì báo lưu ý
    if is_dhp(acct) and mc.empty and mc_unp.empty:
        for oi in oc.index:
            rows.append(_row("Chi TK DHP (tab Quỹ MISA)", "TK DHP hạch toán Quỹ MISA", acct, None, oc.loc[[oi]],
                             "Khoản chi TK DHP được hạch toán ở phân hệ/tab Quỹ trong MISA, chưa nạp file MISA Quỹ",
                             "Chi TK DHP (hạch toán tab Quỹ MISA)"))
            used_o.add(oi)
        return rows

    def pair(mi, oi_list, how):
        o_rows = oc.loc[list(oi_list)]
        diff = mc.loc[mi, "amt"] - o_rows.debit.sum()
        if fx:
            status, note, group = "Khớp", "Ngoại tệ: chỉ ghép theo mã, không so số tiền (MISA quy VND, Odoo nguyên tệ)", "Ngoại tệ"
        else:
            ok = abs(diff) <= TOL
            review = how.startswith(("Chỉ trùng", "Tổng"))
            status = "Khớp" if ok and not review else ("Khớp - cần xem lại" if ok else "Lệch tiền")
            note, group = "", None
            m_code = mc.loc[mi, "code"] if "code" in mc.columns else ""
            if isinstance(m_code, str) and m_code and len(o_rows) == 1:
                o_code = str(o_rows.iloc[0].get("code", "")).strip()
                if o_code and m_code != o_code:
                    note = f"Diễn giải MISA ghi mã {m_code}; thực tế ngân hàng là mã {o_code} (ghép theo số tiền và đối tác)"
        rows.append(_row(status, how, acct, mc.loc[mi], o_rows, note, group))
        used_m.add(mi)
        used_o.update(oi_list)
        for oi in oi_list:
            if oc.loc[oi, "code"]:
                matched_codes.add(oc.loc[oi, "code"])

    # a) mã giao dịch (hỗ trợ nhiều dòng cùng mã như gốc+lãi LD hoặc phí+VAT)
    by_code = {}
    for i, r in oc.iterrows():
        if r.code:
            by_code.setdefault(r.code, []).append(i)
            c_lstrip = r.code.lstrip("0")
            if c_lstrip and c_lstrip != r.code:
                by_code.setdefault(c_lstrip, []).append(i)

    # Pass 1: Ưu tiên khớp chính xác số tiền theo mã giao dịch (1-1)
    for mi, r in mc[~mc.index.isin(used_m)].iterrows():
        c = r.code if isinstance(r.code, str) else ""
        c_alt = c.lstrip("0") if c else ""
        m_c = c if c in by_code else (c_alt if c_alt in by_code else None)
        if m_c:
            cand = [i for i in by_code[m_c] if i not in used_o]
            exact = [i for i in cand if abs(oc.loc[i, "debit"] - r.amt) <= TOL]
            if exact:
                pair(mi, [exact[0]], "Mã giao dịch")

    # Pass 1b: Nhiều UNC cùng mã = 1 hoặc nhiều giao dịch Nợ cùng mã (tổng tiền khớp chính xác)
    rem_with_code = mc[(~mc.index.isin(used_m)) & mc.code.notna() & (mc.code != "")]
    for code, grp in rem_with_code.groupby("code"):
        c_alt = code.lstrip("0") if isinstance(code, str) else ""
        m_c = code if code in by_code else (c_alt if c_alt in by_code else None)
        if m_c:
            cand_o = [i for i in by_code[m_c] if i not in used_o]
            free_m = [mi for mi in grp.index if mi not in used_m]
            if cand_o and free_m and (len(free_m) > 1 or len(cand_o) > 1):
                diff = mc.loc[free_m, "amt"].sum() - oc.loc[cand_o, "debit"].sum()
                if abs(diff) <= TOL:
                    m_ = _merge_m(mc.loc[free_m]) if len(free_m) > 1 else mc.loc[free_m[0]]
                    how_lbl = f"Nhiều UNC = 1 giao dịch Nợ (cùng mã {code})" if len(free_m) > 1 else "Mã giao dịch (tổng Nợ)"
                    rows.append(_row("Khớp", how_lbl, acct, m_, oc.loc[cand_o]))
                    used_m.update(free_m)
                    used_o.update(cand_o)
                    matched_codes.add(code)

    # Pass 2: Tổng các giao dịch cùng mã khớp số tiền (vd phí + VAT)
    for mi, r in mc[~mc.index.isin(used_m)].iterrows():
        c = r.code if isinstance(r.code, str) else ""
        c_alt = c.lstrip("0") if c else ""
        m_c = c if c in by_code else (c_alt if c_alt in by_code else None)
        if m_c:
            cand = [i for i in by_code[m_c] if i not in used_o]
            if len(cand) > 1 and abs(oc.loc[cand, "debit"].sum() - r.amt) <= TOL:
                pair(mi, cand, "Mã giao dịch (tổng các khoản cùng mã)")

    # Pass 3: Còn lại nếu chỉ có 1 ứng viên cùng mã
    for mi, r in mc[~mc.index.isin(used_m)].iterrows():
        c = r.code if isinstance(r.code, str) else ""
        c_alt = c.lstrip("0") if c else ""
        m_c = c if c in by_code else (c_alt if c_alt in by_code else None)
        if m_c:
            cand = [i for i in by_code[m_c] if i not in used_o]
            if len(cand) == 1:
                pair(mi, [cand[0]], "Mã giao dịch")

    # Pass 3b: Khớp theo trường 'o_phieu' (Phiếu MISA) ghi nhận sẵn trên Odoo
    for oi in oc.index.difference(list(used_o)):
        p_str = oc.loc[oi, "o_phieu"]
        if not p_str or str(p_str).strip() in ("", "nan"):
            continue
        p_list = [p.strip() for p in re.split(r"[;, ]+", str(p_str)) if p.strip()]
        if not p_list:
            continue
        amt_o = oc.loc[oi, "debit"]
        cand_m = [mi for mi in mc.index if mi not in used_m and mc.loc[mi, "Số chứng từ"] in p_list]
        exact_m = [mi for mi in cand_m if abs(mc.loc[mi, "amt"] - amt_o) <= TOL]
        if exact_m:
            mi = exact_m[0]
            rows.append(_row("Khớp", "Theo số phiếu MISA trên Odoo", acct, mc.loc[mi], oc.loc[[oi]]))
            used_m.add(mi)
            used_o.add(oi)
    if fx:
        # ngoại tệ không mã: ghép nếu đúng 1 giao dịch gần ngày với tỷ giá MISA/Odoo là số tròn (vd 26.100)
        for mi in mc[~mc.index.isin(used_m)].index:
            amt, cand = mc.loc[mi, "amt"], []
            for i in oc.index:
                d = oc.loc[i, "debit"]
                if i in used_o or not d or not _near(oc.loc[i, "date"], mc.loc[mi, "date"]):
                    continue
                rate = amt / d
                if 10_000 <= rate <= 40_000 and abs(rate / 10 - round(rate / 10)) < 1e-9:
                    cand.append((i, rate))
            if len(cand) == 1:
                i, rate = cand[0]
                rows.append(_row("Khớp - cần xem lại", f"Ngoại tệ - tỷ giá ngầm định {rate:,.0f}", acct, mc.loc[mi],
                                 oc.loc[[i]], "Ghép theo tỷ giá tròn, cần xác nhận tỷ giá thực tế", "Ngoại tệ"))
                used_m.add(mi)
                used_o.add(i)
    if not fx:
        # a2) nhiều UNC cùng 1 mã tham chiếu (vd khế ước vay MB LD..., STK vay MSB 30000...) = giao dịch Nợ mang mã đó
        rem = mc[(~mc.index.isin(used_m)) & mc.ref_base.notna()]
        for base, grp in rem.groupby("ref_base"):
            o_ix = [i for i in oc.index if i not in used_o and oc.loc[i, "ref_base"] == base]
            if not o_ix:
                continue
            m_ = _merge_m(mc.loc[grp.index]) if len(grp) > 1 else mc.loc[grp.index[0]]
            target_amt = m_["amt"]
            # 1. Toàn bộ tổng khớp
            if abs(target_amt - oc.loc[o_ix, "debit"].sum()) <= TOL:
                use_o = o_ix
            else:
                # 2. Thử tìm 1 dòng Odoo khớp đúng số tiền của cụm UNC (vd dòng gốc riêng, dòng lãi riêng)
                exact = [i for i in o_ix if abs(oc.loc[i, "debit"] - target_amt) <= TOL]
                if exact:
                    use_o = [exact[0]]
                else:
                    # 3. Thử tìm tập con của o_ix khớp số tiền
                    pick = _pick_exact(o_ix, [oc.loc[i, "debit"] for i in o_ix], target_amt)
                    use_o = pick if pick is not None else o_ix
            o_rows = oc.loc[use_o]
            ok = abs(target_amt - o_rows.debit.sum()) <= TOL
            how = f"Nhiều UNC = 1 giao dịch Nợ (cùng mã {base})" if len(grp) > 1 else "Mã tham chiếu"
            ldn = _ld_note(o_rows) if str(base).startswith("LD") else ""
            note = ldn if ok else ("Tổng UNC khác tổng giao dịch Nợ cùng mã" + (f". {ldn}" if ldn else ""))
            rows.append(_row("Khớp" if ok else "Lệch tiền", how, acct, m_, o_rows, note))
            used_m.update(grp.index)
            used_o.update(use_o)
        # a3) chi hải quan: UNC ghi số tờ khai; Odoo có từng dòng (thuế/phí) mang 'TK<số tờ khai>'
        for mi in mc[~mc.index.isin(used_m)].index:
            toks = mc.loc[mi, "tk_tokens"]
            if not isinstance(toks, list) or not toks:
                continue
            cand = [i for i in oc.index if i not in used_o and isinstance(oc.loc[i, "tk"], str)
                    and any(t.startswith(oc.loc[i, "tk"]) for t in toks)]
            if not cand:
                continue
            target = mc.loc[mi, "amt"]
            pick = _pick_exact(cand, [oc.loc[i, "debit"] for i in cand], target)
            use = pick or cand
            o_rows = oc.loc[use]
            ok = pick is not None
            note = "" if ok else (f"Tìm thấy {len(cand)} giao dịch theo số tờ khai, tổng {oc.loc[cand, 'debit'].sum():,.0f} "
                                  f"khác số tiền UNC")
            rows.append(_row("Khớp" if ok else "Lệch tiền", f"Số tờ khai ({len(use)} giao dịch)", acct, mc.loc[mi], o_rows, note))
            used_m.add(mi)
            used_o.update(use)
        # a3b) Lệ phí hải quan gom lô (vd UNC 500k = 25 dòng 20k):
        # Do giới hạn ký tự trường Nội dung TT trên MISA không điền hết các mã tờ khai,
        # kế toán ghi "Chi tiền lệ phí theo tờ khai" và gom N tờ khai vào 1 UNC.
        for mi in mc[~mc.index.isin(used_m)].index:
            target = mc.loc[mi, "amt"]
            if target < 20000 or (target % 20000) > TOL:
                continue
            m_r = mc.loc[mi]
            m_text = (str(m_r.get("Diễn giải", "")) + " " + str(m_r.get("Đối tượng", "")) + " " +
                      str(m_r.get("desc", "")) + " " + str(m_r.get("payee", "")) + " " +
                      str(m_r.get("Mã đối tượng", ""))).lower()
            is_hq_misa = any(k in m_text for k in ("hải quan", "hai quan", "lệ phí", "kho bạc", "kho bac", "tờ khai", "to khai", "2663", "ncc1516"))
            if not is_hq_misa:
                continue
            d0 = m_r.get("date")
            n_needed = int(round(target / 20000))

            # Tìm các giao dịch 20k lệ phí hải quan trên Odoo
            hq_cand = []
            for oi in oc.index:
                if oi in used_o:
                    continue
                o_r = oc.loc[oi]
                if abs(o_r.debit - 20000) > TOL:
                    continue
                if pd.notna(d0) and not _near(o_r.date, d0):
                    continue
                o_text = (str(o_r.desc) + " " + str(o_r.payee)).upper()
                if any(k in o_text for k in ("HQDT", "TM2663", "T20000", "KHO BAC", "HAI QUAN")):
                    hq_cand.append(oi)

            if len(hq_cand) < n_needed:
                continue

            # Gom theo mã chi cục hải quan / số lô ngân hàng nếu có
            chosen = None
            if len(hq_cand) == n_needed:
                chosen = hq_cand
            else:
                sub_groups = {}
                for oi in hq_cand:
                    desc_s = str(oc.loc[oi, "desc"])
                    m_code = re.search(r"\+HQ([A-Z0-9]{4})-", desc_s)
                    m_batch = re.search(r"\+HQ[A-Z0-9]{4}-[A-Z0-9]{4}-(\d+)", desc_s)
                    k_grp = (m_code.group(1) if m_code else "") + "_" + (m_batch.group(1) if m_batch else "")
                    sub_groups.setdefault(k_grp, []).append(oi)

                for k_grp, g_items in sub_groups.items():
                    if len(g_items) == n_needed:
                        chosen = g_items
                        break
                    elif len(g_items) >= n_needed:
                        chosen = g_items[:n_needed]
                        break
                if not chosen:
                    chosen = hq_cand[:n_needed]

            if chosen and len(chosen) == n_needed:
                o_rows = oc.loc[chosen]
                rows.append(_row("Khớp", f"Lệ phí hải quan (gom {n_needed} GD 20k)", acct, m_r, o_rows,
                                 f"Tự động gom {n_needed} giao dịch lệ phí 20.000 đ"))
                used_m.add(mi)
                used_o.update(chosen)
        # a3c) Gom lãi vay giải ngân ngân hàng (MSB, MB...): ngân hàng tự động trừ hàng chục khoản nợ lãi
        # vào ngày 25-26, kế toán hạch toán 1 UNC tổng trên MISA
        PAT_LOAN = re.compile(r"Thu no vay|vayTo Account|Thu lai khe uoc|Thu lai kh[eế] [uư][oơ]c", re.I)
        loan_cand = [i for i in oc.index if i not in used_o and PAT_LOAN.search(str(oc.loc[i, "desc"]))]
        if loan_cand:
            loan_by_date = {}
            for i in loan_cand:
                loan_by_date.setdefault(oc.loc[i, "date"], []).append(i)
            for d_bank, o_grp in loan_by_date.items():
                if len(o_grp) < 2:
                    continue
                sum_debit = oc.loc[o_grp, "debit"].sum()
                m_cand = [mi for mi in mc.index if mi not in used_m
                          and pd.notna(mc.loc[mi, "date"]) and abs((mc.loc[mi, "date"] - d_bank).days) <= 2
                          and abs(mc.loc[mi, "amt"] - sum_debit) <= TOL]
                if len(m_cand) == 1:
                    pair(m_cand[0], o_grp, f"Gom lãi giải ngân ({len(o_grp)} GD lãi)")
                elif len(m_cand) > 1:
                    m_prior = [mi for mi in m_cand if re.search(r"lãi giải ngân|lai giai ngan|thu lai|lãi vay|lai vay|bank|ngân hàng",
                                                                 str(mc.loc[mi, "Diễn giải"]) + " " + str(mc.loc[mi, "Đối tượng"]), re.I)]
                    if m_prior:
                        pair(m_prior[0], o_grp, f"Gom lãi giải ngân ({len(o_grp)} GD lãi)")
        # b) số N = số UNC + cùng số tiền
        for mi, r in mc.iterrows():
            if mi in used_m or not isinstance(r.unc_no, str):
                continue
            c = oc[(oc.n_no == r.unc_no) & (~oc.index.isin(used_o)) & ((oc.debit - r.amt).abs() <= TOL)]
            if len(c) == 1:
                pair(mi, [c.index[0]], "Số N = UNC + số tiền")
        # c) cùng số tiền (+ cùng ngày), duy nhất (kèm partner-aware matching cho nhiều dòng cùng số tiền)
        for mi, r in mc[~mc.index.isin(used_m)].iterrows():
            if mi in used_m:
                continue
            left_m = mc[(~mc.index.isin(used_m)) & ((mc.amt - r.amt).abs() <= TOL) & mc.date.map(lambda x: _near(x, r["date"]))]
            left_o = oc[(~oc.index.isin(used_o)) & ((oc.debit - r.amt).abs() <= TOL) & oc.date.map(lambda x: _near(x, r["date"]))]
            if len(left_m) == 1 and len(left_o) == 1:
                oi = left_o.index[0]
                sim = entity_sim(_ent(r, "M"), _ent(oc.loc[oi], "O"))
                how = "Trùng số tiền + đối tác" if sim >= 0.55 else "Chỉ trùng số tiền"
                pair(mi, [oi], how)
            elif len(left_m) >= 1 and len(left_o) >= 1:
                ent_m = _ent(r, "M")
                matched_oi = [oi_ for oi_ in left_o.index if entity_sim(ent_m, _ent(oc.loc[oi_], "O")) >= 0.55]
                if len(matched_oi) == 1:
                    oi_best = matched_oi[0]
                    ent_o = _ent(oc.loc[oi_best], "O")
                    matched_mi = [mi_ for mi_ in left_m.index if entity_sim(_ent(mc.loc[mi_], "M"), ent_o) >= 0.55]
                    if len(matched_mi) == 1 and matched_mi[0] == mi:
                        pair(mi, [oi_best], "Trùng số tiền + đối tác")
        # c2) nhiều dòng giống hệt nhau (cùng số tiền, cùng ngày) và số lượng 2 phía bằng nhau -> ghép lần lượt
        rm = mc[~mc.index.isin(used_m)]
        ro = oc[~oc.index.isin(used_o)]
        gm = rm.groupby([rm.amt.round(), rm.date.fillna(pd.Timestamp(0))]).groups
        go = ro.groupby([ro.debit.round(), ro.date.fillna(pd.Timestamp(0))]).groups
        for k_, mi_list in gm.items():
            oi_list = go.get(k_, [])
            if len(mi_list) >= 2 and len(mi_list) == len(oi_list):
                for mi, oi in zip(sorted(mi_list), sorted(oi_list)):
                    sim = entity_sim(_ent(mc.loc[mi], "M"), _ent(oc.loc[oi], "O"))
                    how_s = "Trùng số tiền + đối tác (nhiều dòng)" if sim >= 0.55 else "Chỉ trùng số tiền (nhiều dòng giống nhau)"
                    pair(mi, [oi], how_s)
        # d) 1 UNC = tổng 2-4 giao dịch Nợ (chi + phí)
        for mi in mc[~mc.index.isin(used_m)].sort_values("amt", ascending=False).index:
            d0 = mc.loc[mi, "date"]
            near_pool = [i for i in oc.index if i not in used_o and _near(oc.loc[i, "date"], d0)]
            same_pool = [i for i in near_pool if pd.notna(d0) and oc.loc[i, "date"] == d0]
            for pool in (same_pool, near_pool):
                if len(pool) < 2:
                    continue
                combo = _find_subset([oc.loc[i, "debit"] for i in pool], mc.loc[mi, "amt"], 2, 4)
                if combo:
                    pair(mi, [pool[i] for i in combo], "Tổng nhiều giao dịch Nợ")
                    break
        # e) nhiều UNC = 1 giao dịch Nợ (chi lô)
        for oi in oc[~oc.index.isin(used_o)].sort_values("debit", ascending=False).index:
            d0, target = oc.loc[oi, "date"], oc.loc[oi, "debit"]
            cand = [i for i in mc.index if i not in used_m and mc.loc[i, "amt"] <= target + TOL]
            same = [i for i in cand if pd.notna(d0) and mc.loc[i, "date"] == d0]
            near = [i for i in cand if _near(mc.loc[i, "date"], d0)]
            found = None
            for pool in (same, near):
                if 2 <= len(pool) <= 20:
                    combo = _find_subset([mc.loc[i, "amt"] for i in pool], target, 2, 5)
                    if combo:
                        found = [pool[i] for i in combo]
                        break
            if found:
                rows.append(_row("Khớp - cần xem lại", "Nhiều UNC = 1 giao dịch Nợ (chi lô)", acct,
                                 _merge_m(mc.loc[found]), oc.loc[[oi]]))
                used_m.update(found)
                used_o.add(oi)
        # f) lệch nhỏ do làm tròn (<= ROUND_TOL đồng), cùng ngày, duy nhất mỗi phía -> báo "Lệch tiền"
        for mi in mc[~mc.index.isin(used_m)].index:
            r = mc.loc[mi]
            cand = [i for i in oc.index if i not in used_o and abs(oc.loc[i, "debit"] - r.amt) <= ROUND_TOL
                    and _near(oc.loc[i, "date"], r["date"])]
            if len(cand) == 1:
                back = [k for k in mc.index if k not in used_m and abs(mc.loc[k, "amt"] - oc.loc[cand[0], "debit"]) <= ROUND_TOL]
                if len(back) == 1:
                    pair(mi, [cand[0]], "Lệch nhỏ (làm tròn)")
    # g) Bắt cặp sai ngày hạch toán (Smart Date-Mismatch Pairing)
    rows += match_date_mismatch(mc, oc, used_m, used_o, acct, is_thu=False)

    # còn lại
    for mi in mc.index.difference(list(used_m)):
        r = mc.loc[mi]
        # Bù trừ nội bộ đã qua CTNB
        if isinstance(r.code, str) and r.code.strip() and (r.code in nb_debits or any(r.code in str(c) for c in nb_debits)):
            rows.append(_row("Bù trừ nội bộ", "Đã có phiếu CTNB", acct, r, None,
                             f"Giao dịch mã {r.code} đã được hạch toán bù trừ qua phiếu Chuyển tiền nội bộ",
                             "Bù trừ nội bộ (đã có CTNB)"))
            continue
        # Trùng mã GD với giao dịch Odoo đã khớp (hạch toán thừa MISA)
        if isinstance(r.code, str) and r.code.strip() and (r.code in matched_codes or r.code in {oc.loc[i, "code"] for i in used_o}):
            rows.append(_row("Hạch toán thừa MISA", "Trùng mã GD phiếu đã khớp", acct, r, None,
                             f"Phiếu chi trùng mã GD {r.code} với giao dịch Odoo đã khớp",
                             "Hạch toán thừa trên MISA (vẫn đúng)"))
            continue

        # Nhận diện UNC gom chi phí lãi vay cả tháng của kế toán (Nợ 635 / Có 1121)
        m_desc = str(r["Diễn giải"]).upper()
        if re.search(r"\b(CHI\s+LÃI\s+GIẢI\s+NGÂN|CHI\s+LAI\s+GIAI\s+NGAN|LÃI\s+GIẢI\s+NGÂN|LAI\s+GIAI\s+NGAN|LÃI\s+VAY\s+THÁNG|LAI\s+VAY\s+THANG)\b", m_desc):
            cand_lai_o = [i for i in oc.index if i not in used_o and (
                re.search(r"\b(THU\s+NO\s+VAYTO\s+ACCOUNT|THU\s+LAI\s+THAU\s+CHI|THU\s+LAI\b)", str(oc.loc[i, "desc"]).upper())
                or "30000" in str(oc.loc[i, "desc"])
            )]
            if cand_lai_o and abs(r["amt"] - oc.loc[cand_lai_o, "debit"].sum()) <= TOL:
                rows.append(_row("Khớp", f"1 UNC lãi tổng = {len(cand_lai_o)} khoản trích lãi định kỳ", acct, r, oc.loc[cand_lai_o],
                                 f"Khớp chính xác UNC chi lãi giải ngân với {len(cand_lai_o)} món trích nợ định kỳ của ngân hàng"))
                used_m.add(mi)
                used_o.update(cand_lai_o)
                continue
            else:
                rows.append(_row("Lãi vay gom tháng", "UNC lãi vay gom tháng MISA", acct, r, None,
                                 "UNC gom chi phí lãi vay cả tháng của kế toán (đối chiếu tổng với các món trích nợ lãi lẻ của ngân hàng)",
                                 "Chi phí lãi vay gom tháng (đối chiếu tổng)"))
                continue

        # Nhận diện phiếu chi Quỹ tiền mặt (PC / Q...)
        c_tu = str(r["Số chứng từ"]).upper()
        s_row = str(r.get("src_row", ""))
        if c_tu.startswith("PC") or s_row.startswith("Q"):
            note = "Phiếu chi từ sổ quỹ tiền mặt DHP, không phát sinh giao dịch chuyển khoản ngân hàng"
            group = "Phiếu chi Quỹ tiền mặt (không qua ngân hàng)"
            rows.append(_row("Phiếu chi Quỹ tiền mặt", "Quỹ tiền mặt DHP", acct, r, None, note, group))
            continue

        no_code = not isinstance(r.code, str)
        note = "UNC chưa có mã giao dịch trong Diễn giải" if no_code else "Không thấy giao dịch Nợ tương ứng trên Odoo"
        other = odoo[(odoo.acct != acct) & (odoo.debit > 0) & ((odoo.debit - r.amt).abs() <= TOL)
                     & odoo.date.map(lambda x: _near(x, r["date"]))] if r.amt >= 100_000 and not fx else odoo.iloc[0:0]
        if len(other):
            note += f"; có giao dịch Nợ cùng số tiền ở tài khoản {other.iloc[0].acct} - kiểm tra có chọn nhầm tài khoản không"
        if isinstance(r.ref_base, str) and r.ref_base.startswith("LD") and not fx:
            note = f"UNC tất toán khế ước {r.ref_base} nhưng chưa thấy ngân hàng trừ gốc/lãi mã này"
        group = "Ngoại tệ - chưa ghép" if fx else ("UNC không có mã GD" if no_code else "MISA có – Odoo không có")
        if EDGE[1] is not None and EDGE[0] != EDGE[1] and r["date"] == EDGE[1]:
            note += "; ngày cuối khoảng đối chiếu: ngân hàng có thể trừ tiền sau ngày này"
        rows.append(_row("MISA có – Odoo không có", "", acct, r, None, note, group))
    linked_unp = {}
    for oi in oc.index.difference(list(used_o)):
        r = oc.loc[[oi]]
        desc = str(r.iloc[0].desc).upper()
        o_code = str(r.iloc[0].get("code", "")).strip().upper() if pd.notna(r.iloc[0].get("code")) else ""
        o_amt = float(r.iloc[0]["debit"])
        o_date = r.iloc[0]["date"]

        # Kiểm tra xem Odoo có giao dịch nhưng MISA đã lập phiếu và CHƯA GHI SỔ không
        matched_unp_mi = None
        if len(mc_unp):
            # 1. Thử khớp theo mã giao dịch
            if o_code:
                cand_unp = [mi for mi in mc_unp.index if mi not in linked_unp and (
                    str(mc_unp.loc[mi, "code"]).strip().upper() == o_code or 
                    o_code in str(mc_unp.loc[mi, "Diễn giải"]).upper()
                )]
                if cand_unp:
                    matched_unp_mi = cand_unp[0]
            # 2. Thử khớp theo số tiền và ngày gần nhau
            if matched_unp_mi is None and not fx:
                cand_unp = [mi for mi in mc_unp.index if mi not in linked_unp and abs(mc_unp.loc[mi, "amt"] - o_amt) <= TOL and _near(mc_unp.loc[mi, "date"], o_date)]
                if len(cand_unp) == 1:
                    matched_unp_mi = cand_unp[0]
                elif len(cand_unp) > 1:
                    o_payee = str(r.iloc[0].get("payee", "")).upper()
                    sub_cand = [mi for mi in cand_unp if any(w in str(mc_unp.loc[mi, "Diễn giải"]).upper() or w in str(mc_unp.loc[mi, "Đối tượng"]).upper() for w in o_payee.split() if len(w) >= 3)]
                    matched_unp_mi = sub_cand[0] if sub_cand else cand_unp[0]

        if matched_unp_mi is not None:
            u_row = mc_unp.loc[matched_unp_mi]
            u_ct = str(u_row.get("Số chứng từ", "")).strip()
            u_amt = float(u_row.get("amt", 0))
            linked_unp[matched_unp_mi] = o_code or f"{o_amt:,.0f} đ"
            note = f"Ngân hàng đã trừ tiền; trên MISA đã lập phiếu {u_ct} ({u_amt:,.0f} đ) nhưng CHƯA GHI SỔ (chữ màu xanh) - Kế toán cần vào MISA bấm Ghi sổ"
            rows.append(_row("Odoo có – MISA chưa ghi sổ", "MISA chưa ghi sổ", acct, None, r, note, "Odoo có – MISA không có"))
            continue

        # Phân loại chi lương ACB
        if "3791881888" in acct and re.search(r"\b(LUONG|BO SUNG LUONG|THANH TOAN LUONG)\b", desc):
            rows.append(_row("Chi lương (phân hệ Lương MISA)", "Chi lương nhân viên ACB", acct, None, r,
                             "Chi lương nhân viên qua ACB - hạch toán ở phân hệ Tiền lương MISA, không nằm trong file Thu, chi tiền này",
                             "Chi lương (phân hệ Lương MISA)"))
            continue
        if fx:
            note, group = "Ngân hàng đã trừ tiền nhưng MISA chưa có UNC (tài khoản ngoại tệ)", "Ngoại tệ - chưa ghép"
        elif card:
            note, group = "Chi thẻ: MISA ghi gộp theo sao kê thẻ, không ghép từng dòng", "Thẻ - ghi gộp"
        elif re.match(r"\s*(HQDT|NTDT)\+", desc) or "KHO BAC" in str(r.iloc[0].payee).upper():
            tk = r.iloc[0].tk if isinstance(r.iloc[0].tk, str) else ""
            note, group = ("Nộp thuế/hải quan đã trừ tiền nhưng chưa thấy UNC" + (f" (tờ khai {tk})" if tk else ""),
                           "Thuế/hải quan chưa có UNC")
        elif re.search(r"THU\s+(GOC|LAI)\s+KHE\s+UOC", desc) or re.search(r"\b(THU\s+NO\s+VAYTO\s+ACCOUNT|THU\s+LAI\s+THAU\s+CHI|THU\s+GOC\s+\d+|THU\s+LAI\s+\d+)\b", desc):
            is_lai = bool(re.search(r"\b(LAI|LÃI|THAU\s+CHI)\b", desc)) or ("30000" in desc and "THU NO VAY" in desc)
            ref_str = str(r.iloc[0].ref_base) if pd.notna(r.iloc[0].ref_base) else ""
            if is_lai:
                note, group = (f"Ngân hàng tự động trích nợ lãi định kỳ khế ước/STK {ref_str} (kế toán gom hạch toán UNC lãi tổng cuối tháng)",
                               "Lãi vay ngân hàng (trích nợ tự động định kỳ)")
                status = "Lãi vay định kỳ"
            else:
                note, group = (f"Trừ nợ gốc khế ước/STK {ref_str} nhưng chưa thấy UNC tất toán khế ước trong MISA",
                               "Khế ước vay chưa có UNC")
                status = "Odoo có – MISA không có"
            rows.append(_row(status, "Trích nợ vay ngân hàng", acct, None, r, note, group))
            continue
        elif re.match(r"\s*THU\s+PHI\b", desc):
            note, group = "Phí ngân hàng chưa có chứng từ trong file MISA này", "Phí ngân hàng"
        elif re.search(r"NOI\s*BO|NỘI\s*BỘ", desc):
            note, group = "Diễn giải có chữ 'nội bộ' nhưng chưa ghép được với phiếu chuyển tiền nội bộ", "Odoo có – MISA không có"
        else:
            note, group = "Ngân hàng đã trừ tiền nhưng MISA chưa có UNC", "Odoo có – MISA không có"
        if EDGE[0] is not None and EDGE[0] != EDGE[1] and r.iloc[0].date == EDGE[0] and group != "Thẻ - ghi gộp":
            note += "; ngày đầu khoảng đối chiếu: UNC có thể lập trước ngày này nên không nằm trong file MISA"
        rows.append(_row("Odoo có – MISA không có", "", acct, None, r, note, group))

    # Xử lý các chứng từ MISA chưa ghi sổ (bỏ ghi / chưa hạch toán): bảo toàn dòng MISA trong bảng Chi
    for mi_u in mc_unp.index:
        r_u = mc_unp.loc[mi_u]
        if mi_u in linked_unp:
            o_ref = linked_unp[mi_u]
            u_note = f"Chứng từ MISA chưa ghi sổ (chữ màu xanh) - tương ứng giao dịch ngân hàng {o_ref} (chưa được ghi sổ vào sổ cái MISA)"
        else:
            u_note = "Chứng từ MISA chưa ghi sổ (chữ màu xanh, tiền chưa đi qua ngân hàng)"
        rows.append(_row("Chưa ghi sổ", "Chưa ghi sổ", acct, r_u, None, u_note, "Chưa ghi sổ (Chưa hạch toán trên MISA)"))

    return rows


def match_thu(acct, misa, odoo, nb_credits=None):
    mt = misa[(misa.acct == acct) & (misa.is_thu)]
    oc = odoo[(odoo.acct == acct) & (odoo.credit > 0)]
    is_unp = mt["is_unposted"].fillna(False) if "is_unposted" in mt.columns else pd.Series(False, index=mt.index)
    mt_unp = mt[is_unp]
    mt = mt[~is_unp]
    rows, used_m, used_o = [], set(), set()
    nb_credits = nb_credits or set()
    matched_codes = set()

    if is_fx(acct):
        for _, r in mt.iterrows():
            rows.append(_row("Ngoại tệ - không so tiền", "", acct, r, None, "Tài khoản ngoại tệ: không so số tiền", "Ngoại tệ"))
        for _, r in mt_unp.iterrows():
            rows.append(_row("Chưa ghi sổ", "Chưa ghi sổ", acct, r, None, "Chứng từ MISA chưa ghi sổ (tài khoản ngoại tệ)", "Chưa ghi sổ (Chưa hạch toán trên MISA)"))
        for oi in oc.index:
            rows.append(_row("Ngoại tệ - không so tiền", "", acct, None, oc.loc[[oi]], "Tài khoản ngoại tệ: không so số tiền", "Ngoại tệ"))
        return rows

        # 0a) Khớp theo Mã giao dịch (FT / H00) xuất hiện ở Diễn giải phiếu MISA (ưu tiên cao nhất)
    rem_with_code = mt[(~mt.index.isin(used_m)) & mt.code.notna() & (mt.code != "")]
    if len(rem_with_code):
        for code, grp in rem_with_code.groupby("code"):
            cand_o = [i for i in oc.index if i not in used_o and (oc.loc[i, "code"] == code or oc.loc[i, "ref"] == code)]
            if not cand_o:
                cand_o = [i for i in oc.index if i not in used_o and code in oc.loc[i, "desc"].upper()]
            if not cand_o:
                continue

            for oi in cand_o:
                if oi in used_o:
                    continue
                target = oc.loc[oi, "credit"]
                free_m = [mi for mi in grp.index if mi not in used_m]
                if not free_m:
                    break

                # 1. Thử khớp chính xác 1-1
                exact = [mi for mi in free_m if abs(mt.loc[mi, "amt"] - target) <= TOL]
                if len(exact) == 1:
                    mi = exact[0]
                    rows.append(_row("Khớp", "Mã giao dịch", acct, mt.loc[mi], oc.loc[[oi]]))
                    used_m.add(mi)
                    used_o.add(oi)
                    matched_codes.add(code)
                    break
                elif len(exact) > 1:
                    # Nhiều phiếu cùng mã và cùng số tiền = target (1 phiếu thật, các phiếu còn lại là hạch toán thừa MISA)
                    mi = exact[0]
                    rows.append(_row("Khớp", "Mã giao dịch", acct, mt.loc[mi], oc.loc[[oi]]))
                    used_m.add(mi)
                    used_o.add(oi)
                    matched_codes.add(code)
                    for extra_mi in exact[1:]:
                        rows.append(_row("Hạch toán thừa MISA", "Trùng mã GD phiếu đã khớp", acct, mt.loc[extra_mi], None,
                                         f"Phiếu hạch toán trùng mã {code} với {mt.loc[mi, 'Số chứng từ']} đã khớp Odoo",
                                         "Hạch toán thừa trên MISA (vẫn đúng)"))
                        used_m.add(extra_mi)
                    break

                # 2. Thử khớp tổng tất cả các phiếu cùng mã = target
                sum_m = mt.loc[free_m, "amt"].sum()
                diff = sum_m - target
                if abs(diff) <= TOL:
                    m_obj = _merge_m(mt.loc[free_m]) if len(free_m) > 1 else mt.loc[free_m[0]]
                    rows.append(_row("Khớp", f"Nhiều phiếu thu = 1 khoản Có (cùng mã {code})", acct, m_obj, oc.loc[[oi]]))
                    used_m.update(free_m)
                    used_o.add(oi)
                    matched_codes.add(code)
                    break
                elif abs(diff) <= ROUND_TOL:
                    m_obj = _merge_m(mt.loc[free_m]) if len(free_m) > 1 else mt.loc[free_m[0]]
                    rows.append(_row("Khớp", f"Nhiều phiếu thu = 1 khoản Có (cùng mã {code}, lệch tròn {diff:+,.0f}đ)", acct, m_obj, oc.loc[[oi]],
                                     f"Khớp theo mã {code}, tổng lệch {diff:+,.0f}đ do làm tròn/phí"))
                    used_m.update(free_m)
                    used_o.add(oi)
                    matched_codes.add(code)
                    break

    # 0b) Khớp theo trường 'o_phieu' (Phiếu MISA) đã ghi nhận sẵn trên Odoo
    for oi in oc[~oc.index.isin(used_o)].index:
        p_str = oc.loc[oi, "o_phieu"]
        if not p_str or str(p_str).strip() in ("", "nan"):
            continue
        p_list = [p.strip() for p in re.split(r"[;, ]+", str(p_str)) if p.strip()]
        if not p_list:
            continue
        m_cands = [mi for mi in mt.index if mi not in used_m and mt.loc[mi, "Số chứng từ"] in p_list]
        if len(m_cands) >= 1 and len(m_cands) == len(p_list):
            target = oc.loc[oi, "credit"]
            sum_m = mt.loc[m_cands, "amt"].sum()
            diff = sum_m - target
            if abs(diff) <= TOL:
                m_obj = _merge_m(mt.loc[m_cands]) if len(m_cands) > 1 else mt.loc[m_cands[0]]
                how = f"Nhiều phiếu thu = 1 khoản Có (theo Odoo: {len(m_cands)} phiếu)" if len(m_cands) > 1 else "Theo phiếu MISA trên Odoo"
                rows.append(_row("Khớp", how, acct, m_obj, oc.loc[[oi]]))
                used_m.update(m_cands)
                used_o.add(oi)
                if oc.loc[oi, "code"]:
                    matched_codes.add(oc.loc[oi, "code"])
                continue
            elif abs(diff) <= ROUND_TOL:
                m_obj = _merge_m(mt.loc[m_cands]) if len(m_cands) > 1 else mt.loc[m_cands[0]]
                rows.append(_row("Khớp", f"Nhiều phiếu thu = 1 khoản Có (lệch tròn {diff:+,.0f}đ)", acct, m_obj, oc.loc[[oi]],
                                 f"Tổng {len(m_cands)} phiếu lệch {diff:+,.0f}đ do làm tròn/phí"))
                used_m.update(m_cands)
                used_o.add(oi)
                if oc.loc[oi, "code"]:
                    matched_codes.add(oc.loc[oi, "code"])
                continue

    # 1) cùng số tiền + gần ngày (logic gốc)
    for mi in mt[~mt.index.isin(used_m)].index:
        r = mt.loc[mi]
        c = oc[(~oc.index.isin(used_o)) & ((oc.credit - r.amt).abs() <= TOL)]
        near = c[c.date.map(lambda x: _near(x, r["date"]))]
        if len(near):
            dd = near.date.map(lambda x: abs((x - r["date"]).days) if pd.notna(x) and pd.notna(r["date"]) else 0)
            idx = dd.sort_values(kind="stable").index[0]
            used_o.add(idx)
            used_m.add(mi)
            rows.append(_row("Khớp", "Số tiền + ngày" + (" (có nhiều ứng viên)" if len(near) > 1 else ""), acct, r, oc.loc[[idx]]))

    # 2) nhiều phiếu thu = 1 khoản Có (khách trả gộp - logic gốc)
    for oi in oc[~oc.index.isin(used_o)].sort_values("credit", ascending=False).index:
        d0, target = oc.loc[oi, "date"], oc.loc[oi, "credit"]
        cand = [i for i in mt.index if i not in used_m and mt.loc[i, "amt"] <= target + TOL]
        same = [i for i in cand if pd.notna(d0) and mt.loc[i, "date"] == d0]
        near_ = [i for i in cand if _near(mt.loc[i, "date"], d0)]
        for pool in (same, near_):
            if 2 <= len(pool) <= 20:
                combo = _find_subset([mt.loc[i, "amt"] for i in pool], target, 2, 5)
                if combo:
                    found = [pool[i] for i in combo]
                    rows.append(_row("Khớp - cần xem lại", "Nhiều phiếu thu = 1 khoản Có", acct,
                                     _merge_m(mt.loc[found]), oc.loc[[oi]]))
                    used_m.update(found)
                    used_o.add(oi)
                    break

    # 3) 1 phiếu thu = tổng 2-4 khoản Có (logic gốc)
    for mi in mt[~mt.index.isin(used_m)].sort_values("amt", ascending=False).index:
        d0 = mt.loc[mi, "date"]
        near_pool = [i for i in oc.index if i not in used_o and _near(oc.loc[i, "date"], d0)]
        same_pool = [i for i in near_pool if pd.notna(d0) and oc.loc[i, "date"] == d0]
        for pool in (same_pool, near_pool):
            if len(pool) < 2:
                continue
            combo = _find_subset([oc.loc[i, "credit"] for i in pool], mt.loc[mi, "amt"], 2, 4)
            if combo:
                ids = [pool[i] for i in combo]
                rows.append(_row("Khớp - cần xem lại", "1 phiếu thu = tổng nhiều khoản Có", acct, mt.loc[mi], oc.loc[ids]))
                used_m.add(mi)
                used_o.update(ids)
                break

    # 4) còn lại
    # Bắt cặp sai ngày thu tiền
    rows += match_date_mismatch(mt, oc, used_m, used_o, acct, is_thu=True)

    for mi in mt.index.difference(list(used_m)):
        r = mt.loc[mi]
        # Bù trừ nội bộ đã qua CTNB
        if isinstance(r.code, str) and r.code.strip() and (r.code in nb_credits or any(r.code in str(c) for c in nb_credits)):
            rows.append(_row("Bù trừ nội bộ", "Đã có phiếu CTNB", acct, r, None,
                             f"Giao dịch mã {r.code} đã được hạch toán bù trừ qua phiếu Chuyển tiền nội bộ",
                             "Bù trừ nội bộ (đã có CTNB)"))
            continue
        # Trùng mã GD với giao dịch Odoo đã khớp (hạch toán thừa MISA)
        if isinstance(r.code, str) and r.code.strip() and (r.code in matched_codes or r.code in {oc.loc[i, "code"] for i in used_o}):
            rows.append(_row("Hạch toán thừa MISA", "Trùng mã GD phiếu đã khớp", acct, r, None,
                             f"Phiếu thu trùng mã GD {r.code} với giao dịch Odoo đã khớp",
                             "Hạch toán thừa trên MISA (vẫn đúng)"))
            continue

        # Nhận diện phiếu thu Quỹ tiền mặt (PT / Q...)
        c_tu = str(r["Số chứng từ"]).upper()
        s_row = str(r.get("src_row", ""))
        if c_tu.startswith("PT") or s_row.startswith("Q"):
            note = "Phiếu thu tiền mặt vào quỹ DHP, không qua tài khoản ngân hàng"
            group = "Phiếu thu Quỹ tiền mặt (không qua ngân hàng)"
            rows.append(_row("Phiếu thu Quỹ tiền mặt", "Quỹ tiền mặt DHP", acct, r, None, note, group))
            continue

        note = "Phiếu thu chưa thấy khoản Có tương ứng"
        c = oc[(~oc.index.isin(used_o)) & ((oc.credit - r.amt).abs() <= TOL)]
        if len(c):
            note += f" (có khoản Có cùng số tiền nhưng lệch ngày quá {DATE_TOL} ngày)"
        other = odoo[(odoo.acct != acct) & (odoo.credit > 0) & ((odoo.credit - r.amt).abs() <= TOL)
                     & odoo.date.map(lambda x: _near(x, r["date"]))] if r.amt >= 100_000 else odoo.iloc[0:0]
        if len(other):
            note += f"; có khoản Có cùng số tiền ở tài khoản {other.iloc[0].acct} - kiểm tra có chọn nhầm tài khoản không"
        rows.append(_row("MISA có – Odoo không có", "", acct, r, None, note, "MISA có – Odoo không có"))

    linked_unp = {}
    for oi in oc.index.difference(list(used_o)):
        r_odoo = oc.loc[[oi]]
        o_code = str(r_odoo.iloc[0].get("code", "")).strip().upper() if pd.notna(r_odoo.iloc[0].get("code")) else ""
        o_amt = float(r_odoo.iloc[0]["credit"])
        o_date = r_odoo.iloc[0]["date"]

        # Kiểm tra xem có phiếu thu MISA chưa ghi sổ không
        matched_unp_mi = None
        if len(mt_unp):
            if o_code:
                cand_unp = [mi for mi in mt_unp.index if mi not in linked_unp and (
                    str(mt_unp.loc[mi, "code"]).strip().upper() == o_code or 
                    o_code in str(mt_unp.loc[mi, "Diễn giải"]).upper()
                )]
                if cand_unp:
                    matched_unp_mi = cand_unp[0]
            if matched_unp_mi is None:
                cand_unp = [mi for mi in mt_unp.index if mi not in linked_unp and abs(mt_unp.loc[mi, "amt"] - o_amt) <= TOL and _near(mt_unp.loc[mi, "date"], o_date)]
                if len(cand_unp) == 1:
                    matched_unp_mi = cand_unp[0]
                elif len(cand_unp) > 1:
                    o_payee = str(r_odoo.iloc[0].get("payee", "")).upper()
                    sub_cand = [mi for mi in cand_unp if any(w in str(mt_unp.loc[mi, "Diễn giải"]).upper() or w in str(mt_unp.loc[mi, "Đối tượng"]).upper() for w in o_payee.split() if len(w) >= 3)]
                    matched_unp_mi = sub_cand[0] if sub_cand else cand_unp[0]

        if matched_unp_mi is not None:
            u_row = mt_unp.loc[matched_unp_mi]
            u_ct = str(u_row.get("Số chứng từ", "")).strip()
            u_amt = float(u_row.get("amt", 0))
            linked_unp[matched_unp_mi] = o_code or f"{o_amt:,.0f} đ"
            note = f"Ngân hàng đã báo Có; trên MISA đã lập phiếu thu {u_ct} ({u_amt:,.0f} đ) nhưng CHƯA GHI SỔ (chữ màu xanh) - Kế toán cần vào MISA bấm Ghi sổ"
            rows.append(_row("Odoo có – MISA chưa ghi sổ", "MISA chưa ghi sổ", acct, None, r_odoo, note, "Có chưa có phiếu thu (tham khảo)"))
            continue

        luong_val, cancu_val, doi_tac_val = "", "", ""
        if classify_receipt:
            try:
                p_dir = load_partner_directory()
                c_res = classify_receipt(
                    beneficiary_acct_no=r_odoo.iloc[0].get("partner_acc", ""),
                    beneficiary_acct_name=r_odoo.iloc[0].get("payee", ""),
                    remark=r_odoo.iloc[0].get("desc", ""),
                    amount=float(r_odoo["credit"].sum()),
                    matched_partner_id=r_odoo.iloc[0].get("partner", ""),
                    flow_category=r_odoo.iloc[0].get("flow_cat", ""),
                    directory=p_dir
                )
                luong_val = c_res.get("luong_thu", "")
                cancu_val = c_res.get("can_cu", "")
                doi_tac_val = c_res.get("doi_tac", "")
            except (Exception, SystemExit):
                pass
        if luong_val == "NCC hoàn tiền":
            rows.append(_row("NCC hoàn tiền chưa có phiếu", "NCC hoàn tiền", acct, None, r_odoo,
                             f"Khoản hoàn tiền từ NCC ({doi_tac_val}) chưa có phiếu thu trên MISA -> Cần hạch toán Nợ 112 / Có 331",
                             "NCC hoàn tiền chưa có phiếu thu",
                             luong_thu=luong_val, can_cu=cancu_val, doi_tac_override=doi_tac_val))
        else:
            note_msg = "Khoản Có chưa có phiếu thu trong file MISA này"
            if doi_tac_val and ("Truy vết" in doi_tac_val or "KH" in doi_tac_val):
                note_msg += f" (Khớp: {doi_tac_val})"
            rows.append(_row("Có chưa có phiếu thu (tham khảo)", "", acct, None, r_odoo,
                             note_msg,
                             "Có chưa có phiếu thu (tham khảo)",
                             luong_thu=luong_val or "Khách hàng thanh toán", can_cu=cancu_val, doi_tac_override=doi_tac_val))

    # Xử lý các chứng từ thu MISA chưa ghi sổ (bỏ ghi / chưa hạch toán): bảo toàn dòng MISA trong bảng Thu
    for mi_u in mt_unp.index:
        r_u = mt_unp.loc[mi_u]
        if mi_u in linked_unp:
            o_ref = linked_unp[mi_u]
            u_note = f"Chứng từ MISA chưa ghi sổ (chữ màu xanh) - tương ứng giao dịch ngân hàng {o_ref} (chưa được ghi sổ vào sổ cái MISA)"
        else:
            u_note = "Chứng từ MISA chưa ghi sổ (chữ màu xanh, tiền chưa vào ngân hàng)"
        rows.append(_row("Chưa ghi sổ", "Chưa ghi sổ", acct, r_u, None, u_note, "Chưa ghi sổ (Chưa hạch toán trên MISA)"))

    return rows


def reconcile(misa, odoo):
    nb, used_nb = match_ctnb(misa[misa.is_ctnb], odoo)
    odoo_rest = odoo.drop(index=list(used_nb))
    misa_core = misa[~misa.is_ctnb]
    all_o = set(odoo.acct)
    accts = list(dict.fromkeys(list(misa_core.acct.unique()) + list(odoo.acct.unique())))

    nb_debits = set(nb["Mã GD Nợ"].dropna().astype(str).str.strip().str.upper()) - {"", "NAN"}
    nb_credits = set(nb["Mã GD Có"].dropna().astype(str).str.strip().str.upper()) - {"", "NAN"}

    chi, thu = [], []
    for a in accts:
        in_m, in_o = (misa_core.acct == a).any(), a in all_o
        if in_m and not in_o:
            for _, r in misa_core[misa_core.acct == a].iterrows():
                if r.get("is_unposted", False):
                    (thu if r.is_thu else chi).append(_row(
                        "Chưa ghi sổ", "Chưa ghi sổ", a, r, None,
                        "Chứng từ MISA chưa ghi sổ (chữ màu xanh)", "Chưa ghi sổ (Chưa hạch toán trên MISA)"))
                else:
                    (thu if r.is_thu else chi).append(_row(
                        "TK không có trong Odoo", "", a, r, None,
                        "Tài khoản này không có giao dịch nào trên Odoo (tài khoản trung gian/khác?)", "TK chỉ có ở MISA"))
            continue
        chi += match_chi(a, misa_core, odoo_rest, nb_debits)
        thu += match_thu(a, misa_core, odoo_rest, nb_credits)
        if in_o and not in_m:
            for r in chi:
                if r["Tài khoản"] == a and r["Trạng thái"] == "Odoo có – MISA không có" and not is_card(a):
                    r["Ghi chú"] = "File MISA không có chứng từ nào của tài khoản này"
    return pd.DataFrame(chi, columns=ROW_COLS), pd.DataFrame(thu, columns=ROW_COLS), nb, used_nb


def _ids(series):
    out = []
    for v in series.dropna():
        out += re.findall(r"\bQ?\d+\b", str(v))
    return out


def conservation(odoo_all, misa_all, clipped_o, clipped_m, removed_df, chi, thu, nb):
    """Mỗi dòng nguồn (Odoo, MISA) phải xuất hiện đúng 1 lần: trong kết quả ghép, phiếu nội bộ, loại trùng hoặc bị cắt ngày."""
    from collections import Counter
    zero = [str(x).split(".")[0] for x in odoo_all[(odoo_all.debit + odoo_all.credit) == 0].src_row]
    uni_o = [str(x).split(".")[0] for x in odoo_all.src_row if str(x).split(".")[0] not in set(zero)]
    cov_o = Counter(_ids(chi["Dòng Odoo (file)"]) + _ids(thu["Dòng Odoo (file)"]) + _ids(nb["Dòng Nợ (file Odoo)"])
                    + _ids(nb["Dòng Có (file Odoo)"]) + _ids(removed_df["Dòng bị loại (file Odoo)"]) + [str(x) for x in clipped_o])
    uni_m = [str(x) for x in misa_all.src_row]
    cov_m = Counter(_ids(chi["Dòng MISA (file)"]) + _ids(thu["Dòng MISA (file)"]) + _ids(nb["Dòng MISA (file)"]) + [str(x) for x in clipped_m])
    lines, ok = [], True
    for label, uni, cov in (("Odoo", uni_o, cov_o), ("MISA", uni_m, cov_m)):
        missing = sorted(set(uni) - set(cov))
        dup = sorted(k for k, v in cov.items() if v > 1)
        unknown = sorted(set(cov) - set(uni))
        if missing or dup or unknown:
            ok = False
            lines.append(f"{label}: LỆCH - thiếu {len(missing)} dòng {missing[:15]}, xuất hiện >1 lần {len(dup)} dòng {dup[:15]}, "
                         f"không có trong nguồn {len(unknown)} dòng {unknown[:15]}")
        else:
            lines.append(f"{label}: đủ {len(uni)} dòng, mỗi dòng xuất hiện đúng 1 lần")
    if zero:
        lines.append(f"Odoo có {len(zero)} dòng số tiền 0 (không đưa vào đối chiếu): dòng {zero[:15]}")
    return ok, lines


class RunLog:
    """Nhật ký từng lần chạy: ghi lại dòng bị cắt/loại ở bước nào để truy vết khi kế toán báo lệch."""

    def __init__(self):
        self.lines = []

    def add(self, text=""):
        self.lines.append(str(text))

    def section(self, title):
        self.lines += ["", "=" * 100, title, "=" * 100]

    def save(self, path):
        with open(path, "w", encoding="utf-8") as f:
            f.write("\n".join(self.lines) + "\n")


# ---------------------------------------------------------------- gợi ý ghép (chỉ gợi ý, không tự áp dụng)
SUG_DAYS = 5                        # gợi ý được nhìn rộng hơn DATE_TOL vì không tự ghép
SUG_MIN_AMT = 100_000               # không gợi ý theo số tiền cho khoản nhỏ hơn (quá nhiều trùng ngẫu nhiên)
SUG_TOL_ABS, SUG_TOL_REL = 1_000, 0.0002   # "lệch nhỏ": <= 1.000đ hoặc 0,02% số tiền
DUP_DAYS = 10                       # phát hiện phiếu MISA trùng: cách nhau tối đa ngần này ngày
SUG_CONF_RANK = {"Cao": 0, "Trung bình": 1, "Thấp": 2}
SUG_KIND_RANK = {"Tổng nhiều phiếu": 0, "Cùng số tiền": 1, "Lệch nhỏ": 2, "Cùng đối tượng, khác số tiền": 3,
                 "Phiếu MISA có thể trùng": 4, "Đã ghép yếu, có ứng viên khác": 5, "Gợi ý đối tượng": 6}
_NAME_STOP = {"cong", "ty", "tnhh", "co", "phan", "cp", "ctcp", "cty", "chi", "nhanh", "tai", "tinh", "thanh", "pho", "mtv",
              "trach", "nhiem", "huu", "han", "tp", "vpdd", "viet", "nam"}
_TOK_W = {}  # trọng số từ: từ xuất hiện ở nhiều tên (retail, vina...) ít giá trị phân biệt hơn từ hiếm
SUG_COLS = ["Mã", "Mức tin cậy", "Loại gợi ý", "Lý do", "Hành động đề xuất", "Loại",
            "MISA: Số chứng từ", "MISA: Ngày", "MISA: Tài khoản", "MISA: Đối tượng", "MISA: Số tiền", "MISA: Dòng (file)",
            "Odoo: Mã GD", "Odoo: Ngày", "Odoo: Tài khoản", "Odoo: Người hưởng/chuyển", "Odoo: Diễn giải", "Odoo: Số tiền",
            "Odoo: Dòng (file)", "Chênh lệch (MISA - Odoo)"]


def _tokens(text):
    t = unicodedata.normalize("NFD", str(text or "").lower().replace("đ", "d"))
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return {w for w in re.findall(r"[a-z0-9]{3,}", t) if w not in _NAME_STOP and not w.isdigit()}


def set_name_corpus(names):
    """Học độ hiếm của từ trong tên từ tập tên đang có (IDF đơn giản)."""
    import math
    df = {}
    for n in names:
        for t in _tokens(n):
            df[t] = df.get(t, 0) + 1
    _TOK_W.clear()
    _TOK_W.update({t: 1.0 / (1.0 + math.log(c)) for t, c in df.items()})


def _tok_hit(t, big):
    """Từ t có trong tập big không (cho phép tên bị cắt ngắn: chỉ khi từ ngắn dài >= 4 ký tự và >= 70% từ dài)."""
    for u in big:
        if t == u:
            return True
        lo, hi = (t, u) if len(t) <= len(u) else (u, t)
        if len(lo) >= 4 and len(lo) >= 0.7 * len(hi) and hi.startswith(lo):
            return True
    return False


def name_sim(a, b, mode="dice"):
    """Độ giống tên 0..1. Bỏ dấu, bỏ từ chung (CÔNG TY, TNHH, Việt Nam...), từ hiếm nặng hơn từ phổ biến.
    mode 'dice': 2 tên cùng cỡ. mode 'contain': tên a (>= 2 từ, phải khớp >= 2 từ) nằm trong đoạn văn b (nội dung chuyển khoản)."""
    ta, tb = _tokens(a), _tokens(b)
    if not ta or not tb:
        return 0.0
    w = lambda t: _TOK_W.get(t, 1.0)
    ha = [t for t in ta if _tok_hit(t, tb)]
    if mode == "contain":
        if len(ta) == 1:  # tên 1 từ nằm trong nội dung dài: chỉ nhận từ đủ dài, đặc trưng (vd 'europe')
            return 1.0 if ha and len(next(iter(ta))) >= 6 else 0.0
        if len(ha) < 2:
            return 0.0
        return sum(w(t) for t in ha) / sum(w(t) for t in ta)
    if len(ta) == 1 and len(tb) == 1 and len(next(iter(ta))) < 5:
        return 0.0
    hb = [t for t in tb if _tok_hit(t, ta)]
    return (sum(w(t) for t in ha) + sum(w(t) for t in hb)) / (sum(w(t) for t in ta) + sum(w(t) for t in tb))


def entity_sim(misa, odoo):
    """Độ giống giữa đối tượng bên MISA và người hưởng/diễn giải bên ngân hàng (lấy giá trị cao nhất)."""
    best = 0.0
    for nm in misa["names"]:
        for no in odoo["names"]:
            best = max(best, name_sim(nm, no), name_sim(nm, no, "contain"), name_sim(no, nm, "contain"))
    return best


def _ent(row, side):
    """Chuẩn hóa 1 dòng (dòng nguồn hoặc dòng kết quả) thành 'thực thể' để so gợi ý. side: 'M' (MISA) hoặc 'O' (Odoo)."""
    if side == "M":
        obj = ""
        for k in ("Đối tượng MISA", "Đối tượng", "partner_id"):
            if k in row and pd.notna(row[k]) and str(row[k]).strip() not in ("", "nan"):
                obj = str(row[k]).strip()
                break
        desc = ""
        for k in ("Diễn giải MISA", "Diễn giải", "ref"):
            if k in row and pd.notna(row[k]) and str(row[k]).strip() not in ("", "nan"):
                desc = str(row[k]).strip()
                break
        ct = str(row.get("Số chứng từ MISA", row.get("Số chứng từ", "")))
        dt = row.get("Ngày", row.get("date", pd.NaT))
        acct = row.get("Tài khoản", row.get("acct", ""))
        amt = float(row.get("Số tiền MISA", row.get("amt", 0)) or 0)
        r_num = str(row.get("Dòng MISA (file)", row.get("src_row", "")))
        names = [x for x in (obj, desc) if x]
        return {"side": "M", "id": ct, "date": dt, "acct": acct,
                "names": names, "label": obj or desc,
                "amt": amt, "row": r_num, "code": ""}

    payee = ""
    for k in ("Người hưởng/chuyển (Odoo)", "payee", "partner"):
        if k in row and pd.notna(row[k]) and str(row[k]).strip() not in ("", "nan"):
            payee = str(row[k]).strip()
            break
    desc = ""
    for k in ("Diễn giải Odoo", "desc"):
        if k in row and pd.notna(row[k]) and str(row[k]).strip() not in ("", "nan"):
            desc = str(row[k]).strip()
            break
    code = str(row.get("Mã GD Odoo", row.get("code", "")))
    dt = row.get("Ngày", row.get("date", pd.NaT))
    acct = row.get("Tài khoản", row.get("acct", ""))
    amt = float(row.get("Số tiền Odoo", row.get("debit", row.get("credit", 0))) or 0)
    r_num = str(row.get("Dòng Odoo (file)", row.get("src_row", "")))
    grp = row.get("Nhóm", "")
    names = [x for x in (payee, desc) if x]
    return {"side": "O", "id": code, "date": dt, "acct": acct,
            "names": names, "label": payee or desc,
            "desc": desc, "payee": payee, "amt": amt, "row": r_num, "group": grp}


def _fmt_d(d):
    return f"{d:%d/%m}" if pd.notna(d) else "?"


def _eval_pair(a, b):
    """a: MISA, b: Odoo (cùng chiều). Trả về gợi ý 1-1 hoặc None."""
    if is_fx(a["acct"]) or is_fx(b["acct"]) or pd.isna(a["date"]) or pd.isna(b["date"]):
        return None
    dd = abs((a["date"] - b["date"]).days)
    amt = max(abs(a["amt"]), abs(b["amt"]))
    if dd > SUG_DAYS or amt < SUG_MIN_AMT:
        return None
    diff, tol = a["amt"] - b["amt"], max(SUG_TOL_ABS, SUG_TOL_REL * amt)
    is_exact = abs(diff) <= TOL
    is_close = abs(diff) <= tol
    is_cand_partner = (dd <= 1 and b["amt"] > 0 and 0.5 <= a["amt"] / b["amt"] <= 2)
    if not (is_exact or is_close or is_cand_partner):
        return None
    sim = entity_sim(a, b)
    if is_exact:
        kind, why = "Cùng số tiền", "cùng số tiền"
    elif is_close:
        kind, why = "Lệch nhỏ", f"lệch {abs(diff):,.0f}đ"
    elif is_cand_partner and sim >= 0.6:
        kind, why = "Cùng đối tượng, khác số tiền", f"chênh {abs(diff):,.0f}đ (phí/tỷ giá?)"
    else:
        return None
    if kind == "Cùng số tiền":
        conf = "Cao" if dd <= 1 and sim >= 0.5 else ("Trung bình" if dd <= 1 or sim >= 0.5 else "Thấp")
    elif kind == "Lệch nhỏ":
        conf = "Cao" if dd <= 1 and sim >= 0.5 else ("Trung bình" if dd <= 1 or sim >= 0.5 else None)
    else:
        conf = "Trung bình" if dd == 0 else "Thấp"
    if conf is None:
        return None
    same = a["acct"] == b["acct"]
    reasons = [why, "cùng ngày" if dd == 0 else f"lệch {dd} ngày", "cùng tài khoản" if same else "khác tài khoản"]
    if sim >= 0.3:
        reasons.append(f"tên giống {sim:.0%}")
    if kind != "Cùng số tiền":
        action = "Kiểm tra phí/làm tròn/tỷ giá rồi ghép"
    elif not same:
        action = "Kiểm tra chứng từ đã chọn đúng tài khoản ngân hàng chưa"
    elif dd:
        action = "Kiểm tra ngày chứng từ rồi ghép"
    else:
        action = "Xem xét ghép"
    return {"kind": kind, "conf": conf, "reasons": reasons, "action": action, "A": [a], "B": [b], "diff": diff,
            "score": (2 - SUG_CONF_RANK[conf]) * 100 + sim * 30 - dd * 4 - (0 if kind == "Cùng số tiền" else 6)}


def _group_sum(target, pool, target_is_odoo):
    """Tìm nhóm 2-6 phiếu (cùng phía) có tổng ≈ số tiền của 1 giao dịch phía kia."""
    if is_fx(target["acct"]) or pd.isna(target["date"]) or target["amt"] < SUG_MIN_AMT:
        return None
    tol = max(SUG_TOL_ABS, SUG_TOL_REL * target["amt"])
    cand = []
    for e in pool:
        if is_fx(e["acct"]) or pd.isna(e["date"]) or abs((e["date"] - target["date"]).days) > SUG_DAYS:
            continue
        sim = entity_sim(e, target) if target_is_odoo else entity_sim(target, e)
        if sim >= 0.5 and e["amt"] <= target["amt"] + tol:
            cand.append((e, sim))
    if not 2 <= len(cand) <= 15:
        return None
    best = None
    for k in range(2, min(6, len(cand)) + 1):
        for combo in combinations(range(len(cand)), k):
            d = sum(cand[i][0]["amt"] for i in combo) - target["amt"]
            if abs(d) <= tol and (best is None or abs(d) < abs(best[0])):
                best = (d, combo)
        if best and abs(best[0]) <= TOL:
            break
    if not best:
        return None
    d, combo = best
    ents = [cand[i][0] for i in combo]
    sims = [cand[i][1] for i in combo]
    dmax = max(abs((e["date"] - target["date"]).days) for e in ents)
    conf = "Cao" if min(sims) >= 0.6 and dmax <= 1 and abs(d) <= SUG_TOL_ABS else "Trung bình"
    reasons = [f"tổng {len(ents)} phiếu", "bằng nhau" if abs(d) <= TOL else f"lệch {abs(d):,.0f}đ",
               "cùng ngày" if dmax == 0 else f"lệch tối đa {dmax} ngày", f"tên giống {min(sims):.0%}"]
    A, B = (ents, [target]) if target_is_odoo else ([target], ents)
    return {"kind": "Tổng nhiều phiếu", "conf": conf, "reasons": reasons,
            "action": "Kiểm tra rồi ghép cả nhóm (khách trả gộp / chi gộp)", "A": A, "B": B,
            "diff": sum(e["amt"] for e in A) - sum(e["amt"] for e in B), "score": (2 - SUG_CONF_RANK[conf]) * 100 + 40}


def build_suggestions(chi, thu, misa_hist):
    """Gợi ý ghép cho các dòng chưa khớp. Trả về (bảng gợi ý, dict {('M'|'O', số dòng file): [gợi ý đã xếp hạng]}).
    Chỉ gợi ý để người dùng kiểm tra, không tự ghép."""
    sugs = []
    set_name_corpus(list(misa_hist["Đối tượng"].dropna().astype(str)) + list(chi["Người hưởng/chuyển (Odoo)"].dropna().astype(str))
                    + list(thu["Người hưởng/chuyển (Odoo)"].dropna().astype(str)))
    for loai, df in (("CHI", chi), ("THU", thu)):
        a_only = df[(df["Số chứng từ MISA"] != "") & (df["Dòng Odoo (file)"] == "")]
        b_only = df[(df["Số chứng từ MISA"] == "") & (df["Dòng Odoo (file)"] != "")]
        weak = df[(df["Số chứng từ MISA"] != "") & (df["Dòng Odoo (file)"] != "")
                  & df["Cách ghép"].astype(str).str.startswith(("Chỉ trùng", "Số tiền + ngày"))]
        A = [_ent(r, "M") for _, r in a_only.iterrows()]
        B = [_ent(r, "O") for _, r in b_only.iterrows()]
        # 1) 1-1: cùng số tiền / lệch nhỏ / cùng đối tượng khác số tiền
        pairs = [x for a in A for b in B for x in [_eval_pair(a, b)] if x]
        low_cnt = {}
        for x in pairs:
            if x["conf"] == "Thấp":
                low_cnt[x["A"][0]["id"]] = low_cnt.get(x["A"][0]["id"], 0) + 1
        sugs += [dict(x, loai=loai) for x in pairs if not (x["conf"] == "Thấp" and low_cnt[x["A"][0]["id"]] > 3)]
        # 2) tổng nhiều phiếu <-> 1 giao dịch (và ngược lại)
        for b in B:
            g = _group_sum(b, A, True)
            if g:
                sugs.append(dict(g, loai=loai))
        for a in A:
            g = _group_sum(a, B, False)
            if g:
                sugs.append(dict(g, loai=loai))
        # 3) chứng từ đã ghép yếu (chỉ theo số tiền) nhưng có giao dịch khác cùng số tiền ở tài khoản khác
        for _, r in weak.iterrows():
            a = _ent(r, "M")
            for b in B:
                if is_fx(b["acct"]) or a["acct"] == b["acct"] or pd.isna(b["date"]) or pd.isna(a["date"]):
                    continue
                if abs(a["amt"] - b["amt"]) <= TOL and abs((a["date"] - b["date"]).days) <= SUG_DAYS and b["amt"] >= SUG_MIN_AMT:
                    sugs.append({"kind": "Đã ghép yếu, có ứng viên khác", "conf": "Trung bình", "loai": loai,
                                 "reasons": [f"{a['id']} đang ghép theo số tiền với {r['Mã GD Odoo']} ({a['acct']})",
                                             "giao dịch này cùng số tiền", "khác tài khoản"],
                                 "action": "Kiểm tra chứng từ thuộc giao dịch nào/tài khoản nào", "A": [a], "B": [b], "diff": 0.0,
                                 "score": 100 - abs((a["date"] - b["date"]).days) * 4})
        # 4) phiếu MISA có thể bị lập trùng (cùng đối tượng, cùng số tiền, gần ngày) - xét các phiếu chưa khớp
        h = misa_hist[misa_hist.is_thu == (loai == "THU")]
        h_cand = [m for m in h[["Số chứng từ", "amt", "date", "Đối tượng", "acct"]].to_dict(orient="records")
                  if pd.notna(m["date"]) and pd.notna(m["amt"]) and m["amt"] >= SUG_MIN_AMT]
        for a in A:
            if a["amt"] < SUG_MIN_AMT or pd.isna(a["date"]):
                continue
            tol_a = max(SUG_TOL_ABS, SUG_TOL_REL * a["amt"])
            a_label = a["label"] or " ".join(a["names"])
            for m in h_cand:
                if str(m["Số chứng từ"]) == a["id"]:
                    continue
                diff_days = abs((m["date"] - a["date"]).days)
                if diff_days > DUP_DAYS:
                    continue
                diff_m = abs(m["amt"] - a["amt"])
                if diff_m > tol_a:
                    continue
                if name_sim(a_label, str(m["Đối tượng"])) >= 0.8:
                    sugs.append({"kind": "Phiếu MISA có thể trùng", "conf": "Trung bình", "loai": loai,
                                 "reasons": [f"{a['id']} và {m['Số chứng từ']} ({_fmt_d(m['date'])}, {m['acct']}) cùng đối tượng",
                                             "cùng số tiền" if diff_m <= TOL else f"lệch {diff_m:,.0f}đ"],
                                 "action": "Kiểm tra có lập trùng chứng từ không (xóa bớt nếu trùng)", "A": [a], "B": [],
                                 "diff": None, "score": 90})

        # 5) gợi ý đối tượng cho khoản ngân hàng chưa có chứng từ (dựa vào đối tượng đã dùng trên MISA)
        # Tối ưu hóa: Inverted index theo token đối tác để giảm độ phức tạp từ O(|B|*|dirc|) xuống O(|B|*5)
        skip = {"Thuế/hải quan chưa có UNC", "Phí ngân hàng", "Khế ước vay chưa có UNC", "Thẻ - ghi gộp",
                "Chi TK DHP (hạch toán tab Quỹ MISA)", "Lãi vay ngân hàng (trích nợ tự động định kỳ)", "Chi phí lãi vay gom tháng (đối chiếu tổng)"}
        dirc_df = h[h["Đối tượng"].fillna("") != ""].groupby("Đối tượng").agg(n=("amt", "size"), last=("date", "max")).reset_index()
        dirc_items = []
        token_to_dirc = {}
        for idx, r in enumerate(dirc_df.to_dict(orient="records")):
            partner_name = str(r["Đối tượng"])
            toks = _tokens(partner_name)
            item = {"Đối tượng": partner_name, "n": r["n"], "last": r["last"], "tokens": toks}
            dirc_items.append(item)
            for tok in toks:
                token_to_dirc.setdefault(tok, set()).add(idx)

        for b in B:
            if b["group"] in skip:
                continue
            b_tokens = set().union(*(_tokens(x) for x in b["names"])) if b["names"] else set()
            if not b_tokens:
                continue

            matched_dirc_indices = set()
            for tok in b_tokens:
                if tok in token_to_dirc:
                    matched_dirc_indices.update(token_to_dirc[tok])
                if len(tok) >= 4:
                    for c_tok, c_indices in token_to_dirc.items():
                        if len(c_tok) >= 4 and (c_tok.startswith(tok) or tok.startswith(c_tok)):
                            matched_dirc_indices.update(c_indices)

            if not matched_dirc_indices:
                continue

            best = (0.0, None)
            for c_idx in matched_dirc_indices:
                c_item = dirc_items[c_idx]
                sim = entity_sim({"names": [c_item["Đối tượng"]]}, b)
                if sim > best[0]:
                    best = (sim, c_item)

            if best[0] >= 0.6:
                r = best[1]
                sugs.append({"kind": "Gợi ý đối tượng", "conf": "Cao" if best[0] >= 0.8 else "Trung bình", "loai": loai,
                             "reasons": [f"đối tượng {r['Đối tượng']}", f"tên giống {best[0]:.0%}",
                                         f"MISA đã có {int(r['n'])} chứng từ, gần nhất {_fmt_d(r['last'])}"],
                             "action": "Lập phiếu thu cho đối tượng này" if loai == "THU" else "Lập UNC cho đối tượng này",
                             "A": [], "B": [b], "diff": None, "score": 80 + best[0] * 10})
    covered = {(e["side"], e["row"]) for x in sugs if x["kind"] != "Gợi ý đối tượng" for e in x["A"] + x["B"]}
    sugs = [x for x in sugs if not (x["kind"] == "Gợi ý đối tượng" and (x["B"][0]["side"], x["B"][0]["row"]) in covered)]
    in_group = {(e["side"], e["row"]) for x in sugs if x["kind"] == "Tổng nhiều phiếu" for e in x["A"] + x["B"]}
    sugs = [x for x in sugs if not (x["kind"] in ("Cùng đối tượng, khác số tiền", "Lệch nhỏ")
                                    and any((e["side"], e["row"]) in in_group for e in x["A"] + x["B"]))]
    # xếp hạng + mã gợi ý
    sugs.sort(key=lambda x: (SUG_KIND_RANK[x["kind"]], SUG_CONF_RANK[x["conf"]], -x["score"]))
    rows, smap = [], {}
    for i, x in enumerate(sugs, 1):
        A, B = x["A"], x["B"]
        a0 = A[0] if A else None
        b0 = B[0] if B else None
        rows.append({
            "Mã": f"G{i:03d}", "Mức tin cậy": x["conf"], "Loại gợi ý": x["kind"], "Lý do": ", ".join(x["reasons"]),
            "Hành động đề xuất": x["action"], "Loại": x["loai"],
            "MISA: Số chứng từ": ", ".join(e["id"] for e in A), "MISA: Ngày": min((e["date"] for e in A), default=pd.NaT),
            "MISA: Tài khoản": " | ".join(dict.fromkeys(e["acct"] for e in A)), "MISA: Đối tượng": a0["label"] if a0 else "",
            "MISA: Số tiền": sum(e["amt"] for e in A) if A else None, "MISA: Dòng (file)": ", ".join(e["row"] for e in A),
            "Odoo: Mã GD": ", ".join(e["id"] for e in B), "Odoo: Ngày": min((e["date"] for e in B), default=pd.NaT),
            "Odoo: Tài khoản": " | ".join(dict.fromkeys(e["acct"] for e in B)),
            "Odoo: Người hưởng/chuyển": b0["payee"] if b0 else "", "Odoo: Diễn giải": b0["desc"] if b0 else "",
            "Odoo: Số tiền": sum(e["amt"] for e in B) if B else None, "Odoo: Dòng (file)": ", ".join(e["row"] for e in B),
            "Chênh lệch (MISA - Odoo)": x["diff"]})
        for e in A:
            for n in re.findall(r"\d+", e["row"]):
                smap.setdefault(("M", int(n)), []).append(i - 1)
        for e in B:
            for n in re.findall(r"\d+", e["row"]):
                smap.setdefault(("O", int(n)), []).append(i - 1)
    df = pd.DataFrame(rows, columns=SUG_COLS)
    return df, smap, sugs


def suggestion_text(sugs, sug_df, idxs):
    """Chuỗi ngắn gọn cho cột 'Gợi ý' trong sheet Cần xử lý (gợi ý tốt nhất + số gợi ý còn lại)."""
    if not idxs:
        return ""
    sg, r = sugs[idxs[0]], sug_df.iloc[idxs[0]]
    extra = f" (+{len(idxs) - 1} gợi ý khác, xem sheet 'Gợi ý ghép')" if len(idxs) > 1 else ""
    head = f"[{sg['conf']}] {sg['kind']} ({r['Mã']})"
    if sg["kind"] == "Gợi ý đối tượng":
        body = ", ".join(sg["reasons"])
    elif sg["kind"] == "Phiếu MISA có thể trùng":
        body = sg["reasons"][0]
    else:
        body = f"{r['MISA: Số chứng từ']}  <->  {r['Odoo: Mã GD']}; " + ", ".join(sg["reasons"])
    return f"{head}: {body}{extra}"


# ---------------------------------------------------------------- tóm tắt, phân rã, theo ngày
SUM_CHI_COLS = ["Tài khoản", "MISA chi (dòng)", "MISA chi (tiền)", "Odoo Nợ (dòng)", "Odoo Nợ (tiền)",
                "Nợ nội bộ đã ghép (tiền)", "Nợ trùng đã loại (tiền)", "Chênh lệch tổng chi", "Dòng chi cần xem", "Kết luận"]
SUM_THU_COLS = ["Tài khoản", "Odoo Có (dòng)", "Odoo Có (tiền)", "Có nội bộ đã ghép (tiền)", "Có trùng đã loại (tiền)",
                "MISA thu (tiền)", "Có chưa có phiếu thu (dòng)"]


def summarize(misa_core, odoo, odoo_rest, nb_used, removed, chi, thu):
    rows = []
    accts = list(dict.fromkeys(list(misa_core.acct.unique()) + list(odoo.acct.unique())))
    is_unp = misa_core["is_unposted"].fillna(False) if "is_unposted" in misa_core.columns else pd.Series(False, index=misa_core.index)
    for a in accts:
        mc = misa_core[(misa_core.acct == a) & (~misa_core.is_thu) & (~is_unp)]
        mt = misa_core[(misa_core.acct == a) & (misa_core.is_thu) & (~is_unp)]
        oc = odoo_rest[(odoo_rest.acct == a) & (odoo_rest.debit > 0)]
        ocr = odoo_rest[(odoo_rest.acct == a) & (odoo_rest.credit > 0)]
        c = chi[chi["Tài khoản"] == a]
        bad = int(c["Nhóm"].isin(NEED_GROUPS).sum())
        t = thu[(thu["Tài khoản"] == a) & (thu["Trạng thái"] == "Có chưa có phiếu thu (tham khảo)")]
        in_o = (odoo.acct == a).any()
        diff = mc.amt.sum() - oc.debit.sum()
        if is_fx(a):
            kl = "NGOẠI TỆ"
        elif not in_o:
            kl = "KHÔNG SO ĐƯỢC"
        elif is_card(a):
            kl = "THẺ (ghi gộp)"
        else:
            kl = "CẦN XEM" if bad else ("OK" if abs(diff) <= TOL else "CÓ KHOẢN THEO DÕI")
        rows.append({
            "Tài khoản": a,
            "MISA chi (dòng)": len(mc), "MISA chi (tiền)": mc.amt.sum(),
            "Odoo Nợ (dòng)": len(oc), "Odoo Nợ (tiền)": oc.debit.sum(),
            "Nợ nội bộ đã ghép (tiền)": nb_used[nb_used.acct == a].debit.sum(),
            "Nợ trùng đã loại (tiền)": removed[removed.acct == a].debit.sum(),
            "Chênh lệch tổng chi": diff, "Dòng chi cần xem": bad,
            "Odoo Có (dòng)": len(ocr), "Odoo Có (tiền)": ocr.credit.sum(),
            "Có nội bộ đã ghép (tiền)": nb_used[nb_used.acct == a].credit.sum(),
            "Có trùng đã loại (tiền)": removed[removed.acct == a].credit.sum(),
            "MISA thu (tiền)": mt.amt.sum(), "Có chưa có phiếu thu (dòng)": len(t), "Kết luận": kl,
        })
    s = pd.DataFrame(rows)
    vnd = s[s["Kết luận"] != "NGOẠI TỆ"]  # không cộng ngoại tệ vào tổng VND
    tot = {c: vnd[c].sum() for c in s.columns if c not in ("Tài khoản", "Kết luận")}
    tot.update({"Tài khoản": "TỔNG (không gồm ngoại tệ)", "Kết luận": ""})
    return pd.concat([s, pd.DataFrame([tot])], ignore_index=True)


def breakdown(chi, thu, nb, removed_df):
    rows = []

    def add(loai, df, odoo_col="Số tiền Odoo"):
        for g, x in df.groupby("Nhóm"):
            m, o = x["Số tiền MISA"].sum(), x[odoo_col].sum()
            diff_val = m - o if g != "Chưa ghi sổ (Chưa hạch toán trên MISA)" else None
            rows.append({"Loại": loai, "Nhóm": g, "Cần xử lý": "x" if g in NEED_GROUPS else ("theo dõi" if g in WATCH_GROUPS else ""),
                         "Số dòng": len(x),
                         "MISA (tiền)": m, "Odoo (tiền)": o, "Chênh lệch (MISA - Odoo)": diff_val})

    add("CHI", chi)
    add("THU", thu)
    add("NỘI BỘ", nb, "Số tiền Nợ")
    if len(removed_df):
        rows.append({"Loại": "TRÙNG", "Nhóm": "Loại trùng (không tính vào đối chiếu)", "Cần xử lý": "", "Số dòng": len(removed_df),
                     "MISA (tiền)": 0.0, "Odoo (tiền)": removed_df["Số tiền"].sum(), "Chênh lệch (MISA - Odoo)": None})
    b = pd.DataFrame(rows, columns=["Loại", "Nhóm", "Cần xử lý", "Số dòng", "MISA (tiền)", "Odoo (tiền)", "Chênh lệch (MISA - Odoo)"])
    b["_o"] = b["Cần xử lý"].map({"x": 0, "theo dõi": 1}).fillna(2)
    return b.sort_values(["_o", "Loại", "Nhóm"], kind="stable").drop(columns="_o").reset_index(drop=True)


DAY_COLS = ["Ngày", "Tài khoản", "Odoo Nợ thô", "Nợ trùng loại", "Nợ nội bộ", "Odoo Nợ còn lại", "MISA chi",
            "Chênh lệch chi (MISA - Odoo)", "Dòng chi cần xem",
            "Odoo Có thô", "Có trùng loại", "Có nội bộ", "Odoo Có còn lại", "MISA thu",
            "Chênh lệch thu (MISA - Odoo)", "Có chưa có phiếu thu (dòng)"]


def by_day(misa_core, odoo_raw, odoo_rest, nb_used, removed, chi, thu):
    """Bảng theo ngày (và theo ngày x tài khoản). Chỉ gồm tài khoản VND. 'Còn lại' = sau khi loại trùng và trừ chuyển nội bộ."""
    idx = pd.MultiIndex.from_arrays([[], []], names=["date", "acct"])

    is_unp = misa_core["is_unposted"].fillna(False) if "is_unposted" in misa_core.columns else pd.Series(False, index=misa_core.index)
    misa_chi_posted = misa_core[~misa_core.is_thu & ~is_unp]
    misa_thu_posted = misa_core[misa_core.is_thu & ~is_unp]

    def S(df, val, name):
        d = df[df.date.notna() & ~df.acct.map(is_fx)] if len(df) else df
        if not len(d):
            return pd.Series(dtype=float, name=name, index=idx)
        return d.groupby(["date", "acct"])[val].sum().rename(name)

    parts = [S(odoo_raw, "debit", "Odoo Nợ thô"), S(removed, "debit", "Nợ trùng loại"), S(nb_used, "debit", "Nợ nội bộ"),
             S(odoo_rest, "debit", "Odoo Nợ còn lại"), S(misa_chi_posted, "amt", "MISA chi"),
             S(odoo_raw, "credit", "Odoo Có thô"), S(removed, "credit", "Có trùng loại"), S(nb_used, "credit", "Có nội bộ"),
             S(odoo_rest, "credit", "Odoo Có còn lại"), S(misa_thu_posted, "amt", "MISA thu")]
    t = pd.concat(parts, axis=1).fillna(0).reset_index().rename(columns={"date": "Ngày", "acct": "Tài khoản"})
    t["Chênh lệch chi (MISA - Odoo)"] = t["MISA chi"] - t["Odoo Nợ còn lại"]
    t["Chênh lệch thu (MISA - Odoo)"] = t["MISA thu"] - t["Odoo Có còn lại"]
    cx = chi[chi["Nhóm"].isin(NEED_GROUPS) & chi["Ngày"].notna()].groupby(["Ngày", "Tài khoản"]).size().rename("Dòng chi cần xem").reset_index()
    tx = thu[(thu["Trạng thái"] == "Có chưa có phiếu thu (tham khảo)") & thu["Ngày"].notna()].groupby(["Ngày", "Tài khoản"]).size() \
        .rename("Có chưa có phiếu thu (dòng)").reset_index()
    t = t.merge(cx, on=["Ngày", "Tài khoản"], how="left").merge(tx, on=["Ngày", "Tài khoản"], how="left")
    t[["Dòng chi cần xem", "Có chưa có phiếu thu (dòng)"]] = t[["Dòng chi cần xem", "Có chưa có phiếu thu (dòng)"]].fillna(0).astype(int)
    acct_df = t[DAY_COLS].sort_values(["Ngày", "Tài khoản"]).reset_index(drop=True)

    num = [c for c in DAY_COLS if c not in ("Ngày", "Tài khoản")]
    d = acct_df.groupby("Ngày")[num].sum().reset_index()
    ab = acct_df.assign(a1=acct_df["Chênh lệch chi (MISA - Odoo)"].abs(), a2=acct_df["Chênh lệch thu (MISA - Odoo)"].abs()) \
        .groupby("Ngày")[["a1", "a2"]].sum().reset_index().rename(columns={"a1": "Σ|chênh chi| theo TK", "a2": "Σ|chênh thu| theo TK"})
    d = d.merge(ab, on="Ngày").sort_values("Ngày")
    d["Ngày"] = d["Ngày"].dt.strftime("%d/%m/%Y")
    tot = {c: d[c].sum() for c in d.columns if c != "Ngày"}
    tot["Ngày"] = "TỔNG"
    d = pd.concat([d, pd.DataFrame([tot])], ignore_index=True)
    return d, acct_df


# ---------------------------------------------------------------- xuất Excel
NAVY, BLUE, ZEBRA_C, PANEL = "1F3864", "2F5597", "F5F8FC", "F7F9FC"
FONT = "Calibri"
# màu theo trạng thái / nhóm: (màu nền, màu chữ)
_GREEN, _YELLOW, _RED, _ORANGE, _BLUE, _GREY, _AMBER = ("E2EFDA", "375623"), ("FFF2CC", "7F6000"), ("F8CBAD", "9C0006"), \
    ("FCE4D6", "843C0C"), ("DDEBF7", "1F3864"), ("E7E6E6", "595959"), ("FFF3CD", "856404")
CHIP = {
    "Khớp": _GREEN, "Nghi ngờ sai ngày hạch toán": _AMBER, "Lệch ngày hạch toán (Cần sửa ngày MISA)": _AMBER, "Khớp tiền - Lệch ngày": _AMBER, "Chi lương (phân hệ Lương MISA)": _BLUE, "Chuyển nội bộ": _GREEN, "OK": _GREEN, "Đã khớp": _GREEN,
    "Khớp - cần xem lại": _YELLOW, "Chuyển nội bộ - cần xem lại": _YELLOW, "Chỉ thấy 1 phía": _YELLOW,
    "CÓ KHOẢN THEO DÕI": _YELLOW, "Theo dõi": _YELLOW, "Chuyển nội bộ - thiếu 1 phía": _YELLOW,
    "Lệch tiền": _RED, "CẦN XEM": _RED, "Cần xử lý": _RED, "Chuyển nội bộ - không thấy": _RED,
    "MISA có – Odoo không có": _ORANGE, "UNC không có mã GD": _ORANGE, "Thuế/hải quan chưa có UNC": _ORANGE,
    "Khế ước vay chưa có UNC": _ORANGE, "Ngoại tệ - chưa ghép": _ORANGE,
    "Odoo có – MISA không có": _BLUE, "Có chưa có phiếu thu (tham khảo)": _BLUE, "THẺ (ghi gộp)": _BLUE, "Thẻ - ghi gộp": _BLUE,
    "Phí ngân hàng": _BLUE, "Hạch toán thừa MISA": _BLUE, "Hạch toán thừa trên MISA (vẫn đúng)": _BLUE, "Bù trừ nội bộ": _BLUE, "Bù trừ nội bộ (đã có CTNB)": _BLUE,
    "Chi TK DHP (hạch toán tab Quỹ MISA)": _BLUE, "Lãi vay ngân hàng (trích nợ tự động định kỳ)": _BLUE, "Chi phí lãi vay gom tháng (đối chiếu tổng)": _BLUE,
    "Lãi vay định kỳ": _BLUE, "Lãi vay gom tháng": _BLUE, "Chi TK DHP (tab Quỹ MISA)": _BLUE,
    "TK không có trong Odoo": _GREY, "TK chỉ có ở MISA": _GREY, "Ngoại tệ - không so tiền": _GREY, "Ngoại tệ": _GREY,
    "NGOẠI TỆ": _GREY, "KHÔNG SO ĐƯỢC": _GREY, "Cao": _GREEN, "Trung bình": _YELLOW, "Thấp": _GREY,
}
CHIP_COLS = {"Trạng thái", "Nhóm", "Kết luận", "Mức độ", "Mức tin cậy"}
WIDTH = {"Trạng thái": 24, "Nhóm": 30, "Cách ghép": 26, "Ngày": 12, "Tài khoản": 32, "Số chứng từ MISA": 16,
         "Đối tượng MISA": 34, "Diễn giải MISA": 44, "Mã GD Odoo": 24, "Giờ GD (VN)": 19,
         "Người hưởng/chuyển (Odoo)": 30, "Diễn giải Odoo": 50, "Odoo đang ghép phiếu": 18, "So với Odoo": 22,
         "Chênh ngày (Odoo - MISA)": 12, "Ghi chú": 60, "TK chuyển đi (Nợ)": 32, "TK nhận (Có)": 32,
         "Mã GD Nợ": 22, "Mã GD Có": 22, "Giờ Nợ (VN)": 19, "Giờ Có (VN)": 19, "Mã giao dịch": 22, "Lý do": 50,
         "Nhãn gốc bị loại": 22, "Giờ bị loại (VN)": 19, "Giờ giữ lại (VN)": 19, "Dòng MISA (file)": 16,
         "Dòng Odoo (file)": 16, "Dòng Nợ (file Odoo)": 16, "Dòng Có (file Odoo)": 16, "Loại": 10, "Mức độ": 13,
         "Dòng bị loại (file Odoo)": 14, "Dòng giữ lại (file Odoo)": 14, "Diễn giải ngân hàng": 75,
         "Người hưởng/chuyển (NH)": 30, "Diễn giải Nợ (Odoo)": 50, "Diễn giải Có (Odoo)": 50, "Gợi ý": 85,
         "Mã": 8, "Mức tin cậy": 13, "Loại gợi ý": 28, "Lý do": 62, "Hành động đề xuất": 50, "MISA: Số chứng từ": 20,
         "MISA: Ngày": 12, "MISA: Tài khoản": 30, "MISA: Đối tượng": 32, "MISA: Số tiền": 16, "MISA: Dòng (file)": 14,
         "Odoo: Mã GD": 24, "Odoo: Ngày": 12, "Odoo: Tài khoản": 30, "Odoo: Người hưởng/chuyển": 30, "Odoo: Diễn giải": 60,
         "Odoo: Số tiền": 16, "Odoo: Dòng (file)": 14}
MONEY_KEYS = ("tiền", "Số tiền", "Chênh", "dòng", "Dòng", "Nợ", "Có", "MISA chi", "MISA thu", "Σ", "Số dòng")
MONEY_FMT = '#,##0;[Red]-#,##0;"-"'
DIFF_FMT = '[Red]#,##0;[Red]-#,##0;"-"'
_THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
F10, F10B = Font(name=FONT, size=10), Font(name=FONT, size=10, bold=True)
TODO_COLS = ["Loại", "Nhóm", "Ngày", "Tài khoản", "Số chứng từ MISA", "Mã GD Odoo", "Số tiền MISA", "Số tiền Odoo",
             "Chênh lệch (MISA - Odoo)", "Gợi ý", "Diễn giải ngân hàng", "Người hưởng/chuyển (NH)", "Đối tượng MISA",
             "Diễn giải MISA", "Ghi chú", "Dòng MISA (file)", "Dòng Odoo (file)"]
_TODO_SRC = {"Diễn giải ngân hàng": "Diễn giải Odoo", "Người hưởng/chuyển (NH)": "Người hưởng/chuyển (Odoo)"}
TODO_ORDER = ["Lệch ngày hạch toán (Cần sửa ngày MISA)", "Lệch tiền", "NCC hoàn tiền chưa có phiếu thu", "MISA có – Odoo không có", "Odoo có – MISA không có", "UNC không có mã GD",
              "Khế ước vay chưa có UNC", "Ngoại tệ - chưa ghép", "Chuyển nội bộ - không thấy", "Chuyển nội bộ - thiếu 1 phía",
              "Thuế/hải quan chưa có UNC", "Chuyển nội bộ - cần xem lại", "Khớp - cần xem lại"]
CHI_BAND = ["Odoo Nợ thô", "Nợ trùng loại", "Nợ nội bộ", "Odoo Nợ còn lại", "MISA chi", "Chênh lệch chi (MISA - Odoo)",
            "Σ|chênh chi| theo TK", "Dòng chi cần xem"]
THU_BAND = ["Odoo Có thô", "Có trùng loại", "Có nội bộ", "Odoo Có còn lại", "MISA thu", "Chênh lệch thu (MISA - Odoo)",
            "Σ|chênh thu| theo TK", "Có chưa có phiếu thu (dòng)"]


def _fill(color):
    return PatternFill("solid", fgColor=color)


def _cell_value(v):
    if v is None:
        return None
    if isinstance(v, (list, tuple, dict, set)):
        return str(v)
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if hasattr(v, "item") and not isinstance(v, str):
        return v.item()
    return v


def _fmt_for(col):
    if "(file" in col:
        return "@"
    if col.startswith("Giờ"):
        return "dd/mm/yyyy hh:mm:ss"
    if col in ("Ngày", "Ngày phiếu") or col.endswith(": Ngày"):
        return "dd/mm/yyyy"
    if col.startswith("Chênh ngày"):
        return '0;-0;"-"'
    if col.startswith(("Chênh", "Σ")):
        return DIFF_FMT
    if any(k in col for k in MONEY_KEYS):
        return MONEY_FMT
    return None


def write_table(ws, df, row0=1, col0=1, widths=None, bands=None, zebra=True, filt=True, bold_last=False, set_widths=True):
    """Ghi bảng đẹp: tiêu đề xanh đậm, kẻ viền mảnh, dòng xen kẽ, nhãn trạng thái tô màu, số có định dạng."""
    cols = list(df.columns)
    hr = row0 + (1 if bands else 0)
    for c1, c2, label, color in (bands or []):
        if c2 > c1:
            ws.merge_cells(start_row=row0, start_column=col0 + c1, end_row=row0, end_column=col0 + c2)
        for j in range(c1, c2 + 1):
            ws.cell(row0, col0 + j).fill = _fill(color)
        t = ws.cell(row0, col0 + c1, label)
        t.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        t.alignment = Alignment(horizontal="center", vertical="center")
    for j, col in enumerate(cols):
        c = ws.cell(hr, col0 + j, col)
        c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        c.fill = _fill(NAVY)
        c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        c.border = BORDER
        if set_widths:
            ws.column_dimensions[get_column_letter(col0 + j)].width = (widths or {}).get(col) or WIDTH.get(col, 16)
    ws.row_dimensions[hr].height = 36
    fmts = [_fmt_for(c) for c in cols]
    chip = {j for j, c in enumerate(cols) if c in CHIP_COLS}
    for i, row in enumerate(df.itertuples(index=False), start=hr + 1):
        band = zebra and (i - hr) % 2 == 0
        for j, v in enumerate(row):
            cell = ws.cell(i, col0 + j)
            v = _cell_value(v)
            cell.value = v
            if isinstance(v, str) and v.startswith("="):
                cell.data_type = "s"
            cell.font = F10
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center")
            if fmts[j]:
                cell.number_format = fmts[j]
            if band:
                cell.fill = _fill(ZEBRA_C)
            if j in chip and v in CHIP:
                fill, color = CHIP[v]
                cell.fill = _fill(fill)
                cell.font = Font(name=FONT, size=10, bold=True, color=color)
                cell.alignment = Alignment(horizontal="center", vertical="center")
    last = hr + len(df)
    if bold_last and len(df):
        for j in range(len(cols)):
            c = ws.cell(last, col0 + j)
            c.font = Font(name=FONT, size=10, bold=True)
            c.fill = _fill("E7E6E6")
            c.border = Border(left=_THIN, right=_THIN, bottom=_THIN, top=Side(style="medium", color=NAVY))
    if filt and len(df):
        ws.auto_filter.ref = f"{get_column_letter(col0)}{hr}:{get_column_letter(col0 + len(cols) - 1)}{last}"
    return last


def _page(ws, tab=None, freeze=None, zoom=90):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = zoom
    if tab:
        ws.sheet_properties.tabColor = tab
    if freeze:
        ws.freeze_panes = freeze
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def build_todo(chi, thu, nb, sug_info=None):
    """Danh sách việc cần xử lý gộp CHI + THU + NỘI BỘ về 1 bảng, xếp theo mức ưu tiên."""
    parts = []
    for loai, df in (("CHI", chi), ("THU", thu)):
        x = df[df["Nhóm"].isin(NEED_GROUPS)]
        if len(x):
            parts.append(pd.DataFrame({"Loại": loai, **{c: x[_TODO_SRC.get(c, c)] for c in TODO_COLS if c not in ("Loại", "Gợi ý")}}))
    x = nb[nb["Nhóm"].isin(NEED_GROUPS)]
    if len(x):
        join2 = lambda a, b, sep: [(f"{p}{sep}{q}" if p and q else (p or q)) for p, q in zip(a.fillna(""), b.fillna(""))]
        amt_o = x["Số tiền Nợ"].fillna(x["Số tiền Có"])
        parts.append(pd.DataFrame({
            "Loại": "NỘI BỘ", "Nhóm": x["Nhóm"], "Ngày": x["Ngày"], "Tài khoản": join2(x["TK chuyển đi (Nợ)"], x["TK nhận (Có)"], "  →  "),
            "Số chứng từ MISA": x["Số chứng từ MISA"], "Mã GD Odoo": join2(x["Mã GD Nợ"], x["Mã GD Có"], " / "),
            "Số tiền MISA": x["Số tiền MISA"], "Số tiền Odoo": amt_o, "Chênh lệch (MISA - Odoo)": x["Số tiền MISA"] - amt_o.fillna(0),
            "Diễn giải ngân hàng": [(f"Nợ: {a}" if a else "") + (" | " if a and b else "") + (f"Có: {b}" if b else "")
                                    for a, b in zip(x["Diễn giải Nợ (Odoo)"].fillna(""), x["Diễn giải Có (Odoo)"].fillna(""))],
            "Người hưởng/chuyển (NH)": "", "Đối tượng MISA": x["Đối tượng MISA"], "Diễn giải MISA": x["Diễn giải MISA"],
            "Ghi chú": x["Ghi chú"], "Dòng MISA (file)": x["Dòng MISA (file)"],
            "Dòng Odoo (file)": [(f"Nợ {a}" if a else "") + (", " if a and b else "") + (f"Có {b}" if b else "")
                                 for a, b in zip(x["Dòng Nợ (file Odoo)"], x["Dòng Có (file Odoo)"])]}))
    if not parts:
        return pd.DataFrame(columns=TODO_COLS)
    t = pd.concat(parts, ignore_index=True)
    t["Gợi ý"] = ""
    if sug_info:
        sugs, sug_df, smap = sug_info
        for k, row in t.iterrows():
            m_rows = [int(n) for n in re.findall(r"\d+", str(row["Dòng MISA (file)"]))]
            o_rows = [int(n) for n in re.findall(r"\d+", str(row["Dòng Odoo (file)"]))] if row["Loại"] != "NỘI BỘ" else []
            if row["Loại"] == "NỘI BỘ" or bool(m_rows) == bool(o_rows):
                continue  # đã có đủ 2 phía (hoặc phiếu nội bộ): không gợi ý
            idxs = []
            for key in [("M", n) for n in m_rows] + [("O", n) for n in o_rows]:
                idxs += [i for i in smap.get(key, []) if i not in idxs]
            idxs.sort(key=lambda i: (SUG_KIND_RANK[sugs[i]["kind"]], SUG_CONF_RANK[sugs[i]["conf"]], -sugs[i]["score"]))
            t.at[k, "Gợi ý"] = suggestion_text(sugs, sug_df, idxs) or f"Không có gợi ý trong ±{SUG_DAYS} ngày"
        for k, row in t.iterrows():
            if row["Loại"] == "THU" and not t.at[k, "Gợi ý"]:
                if row["Nhóm"] == "NCC hoàn tiền chưa có phiếu thu":
                    t.at[k, "Gợi ý"] = f"💡 NCC hoàn tiền: Hạch toán Nợ 112 / Có 331 (hoặc giảm chi phí/1388) - {row.get('Ghi chú', '')}"
                elif row["Nhóm"] == "MISA có – Odoo không có":
                    t.at[k, "Gợi ý"] = "Kiểm tra ngân hàng đã báo có chưa, hoặc có lập trùng phiếu thu trên MISA"
                elif "Khớp" in str(row.get("Căn cứ nhận diện", "")):
                    t.at[k, "Gợi ý"] = f"💡 Khách hàng thanh toán: {row.get('Căn cứ nhận diện', '')} -> Lập phiếu thu Nợ 112 / Có 131"
            elif row["Loại"] == "CHI":
                if row["Nhóm"] == "Phí ngân hàng" and (not t.at[k, "Gợi ý"] or "Không có gợi ý" in str(t.at[k, "Gợi ý"])):
                    t.at[k, "Gợi ý"] = "💡 Phí ngân hàng: Lập UNC / Phiếu chi phí dịch vụ Nợ 6425 (hoặc 6427) / Có 112"
                elif row["Nhóm"] == "Lãi vay ngân hàng (trích nợ tự động định kỳ)" and (not t.at[k, "Gợi ý"] or "Không có gợi ý" in str(t.at[k, "Gợi ý"])):
                    t.at[k, "Gợi ý"] = "💡 Lãi vay ngân hàng: Kiểm tra khế ước/STK, lập UNC chi phí lãi vay Nợ 635 / Có 112 (hoặc gom vào UNC tổng cuối tháng)"
                elif row["Nhóm"] == "Chi phí lãi vay gom tháng (đối chiếu tổng)" and (not t.at[k, "Gợi ý"] or "Không có gợi ý" in str(t.at[k, "Gợi ý"])):
                    t.at[k, "Gợi ý"] = "💡 UNC gom lãi vay MISA: Đối chiếu tổng số tiền với các món trích nợ lãi lẻ của ngân hàng trong tháng" 
    t = t[TODO_COLS]
    rank = {g: i for i, g in enumerate(TODO_ORDER)}
    t["_r"] = t["Nhóm"].map(rank).fillna(99)
    t["_a"] = t["Chênh lệch (MISA - Odoo)"].abs().fillna(0)  # trong mỗi nhóm: khoản lớn xếp trước
    return t.sort_values(["_r", "_a", "Ngày"], ascending=[True, False, True], kind="stable").drop(columns=["_r", "_a"]).reset_index(drop=True)


def _merged(ws, rng, value, font, fill=None, align=None, height=None):
    ws.merge_cells(rng)
    first = ws[rng.split(":")[0]]
    first.value, first.font = value, font
    if align:
        first.alignment = align
    for row in ws[rng]:
        for c in row:
            if fill:
                c.fill = _fill(fill)
    if height:
        ws.row_dimensions[first.row].height = height
    return first


def write_dashboard(ws, meta, summary, bd, info_lines):
    _page(ws, tab=NAVY, zoom=90)
    ws.column_dimensions["A"].width = 40
    for col in "BCDEFGHIJ":
        ws.column_dimensions[col].width = 17.5
    _merged(ws, "A1:J1", "ĐỐI CHIẾU SAO KÊ NGÂN HÀNG:  ODOO  ↔  MISA", Font(name=FONT, size=17, bold=True, color="FFFFFF"), NAVY,
            Alignment(vertical="center", indent=1), 38)
    _merged(ws, "A2:J2", meta["subtitle"], Font(name=FONT, size=10, color="FFFFFF"), BLUE, Alignment(vertical="center", indent=1), 20)
    ws["A3"].value, ws["A3"].font = "Đi tới sheet:", Font(name=FONT, size=9, bold=True, color="7F7F7F")
    ws["A3"].alignment = Alignment(horizontal="right", vertical="center")
    for k, (label, sheet) in enumerate((("Cần xử lý", "Cần xử lý"), ("Theo ngày", "Theo ngày"), ("Theo ngày - TK", "Theo ngày - TK"),
                                        ("Gợi ý ghép", "Gợi ý ghép"), ("Chi", "Chi - Tất cả"), ("Thu", "Thu (Có)"),
                                        ("Chuyển nội bộ", "Chuyển nội bộ"), ("Loại trùng", "Loại trùng"))):
        c = ws.cell(3, 2 + k, label)
        c.hyperlink = f"#'{sheet}'!A1"
        c.font = Font(name=FONT, size=10, color="0563C1", underline="single")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 22
    ws.row_dimensions[4].height = 8
    # --- thẻ chỉ số
    need_color = "9C0006" if meta["n_need"] else "375623"
    cards = [("A", "A", "KIỂM TRA BẢO TOÀN", "✔ ĐẠT" if meta["cons_ok"] else "✖ LỆCH", "375623" if meta["cons_ok"] else "9C0006",
              meta["cons_sub"]),
             ("B", "C", "DÒNG CẦN XỬ LÝ", f"{meta['n_need']:,}", need_color, "chi + thu chưa khớp hoặc lệch"),
             ("D", "E", "Σ|CHÊNH LỆCH|", f"{meta['sum_abs']:,.0f}", need_color, "của các dòng cần xử lý (đồng)"),
             ("F", "G", "PHIẾU NỘI BỘ CẦN XEM", f"{meta['nb_need']} / {meta['nb_total']}", "7F6000" if meta["nb_need"] else "375623",
              "trên tổng số phiếu chuyển nội bộ"),
             ("H", "J", "DÒNG THEO DÕI", f"{meta['n_watch']:,}", "1F3864", "thuế/phí/thẻ/TK đặc thù, không phải lỗi")]
    for c1, c2, label, value, color, sub in cards:
        _merged(ws, f"{c1}5:{c2}5", label, Font(name=FONT, size=9, bold=True, color="7F7F7F"), PANEL, Alignment(horizontal="center", vertical="center"), 20)
        _merged(ws, f"{c1}6:{c2}6", value, Font(name=FONT, size=21, bold=True, color=color), PANEL, Alignment(horizontal="center", vertical="center"), 38)
        _merged(ws, f"{c1}7:{c2}7", sub, Font(name=FONT, size=9, italic=True, color="7F7F7F"), PANEL, Alignment(horizontal="center", vertical="center", wrap_text=True), 28)
        for col in range(ws[f"{c1}5"].column, ws[f"{c2}5"].column + 1):
            ws.cell(5, col).border = Border(top=Side(style="thick", color=color), left=_THIN if col == ws[f"{c1}5"].column else None,
                                            right=_THIN if col == ws[f"{c2}5"].column else None)
            ws.cell(6, col).border = Border(left=_THIN if col == ws[f"{c1}5"].column else None, right=_THIN if col == ws[f"{c2}5"].column else None)
            ws.cell(7, col).border = Border(bottom=_THIN, left=_THIN if col == ws[f"{c1}5"].column else None,
                                            right=_THIN if col == ws[f"{c2}5"].column else None)
    ws.row_dimensions[8].height = 10

    def section(row, title):
        for col in range(1, 11):
            ws.cell(row, col).border = Border(bottom=Side(style="medium", color=BLUE))
        ws.cell(row, 1).value, ws.cell(row, 1).font = title, Font(name=FONT, size=12, bold=True, color=NAVY)
        ws.row_dimensions[row].height = 24

    r = 9
    section(r, "1.  VIỆC CẦN XỬ LÝ THEO NHÓM NGUYÊN NHÂN")
    show = bd.rename(columns={"Cần xử lý": "Mức độ"}).copy()
    show["Mức độ"] = show["Mức độ"].map({"x": "Cần xử lý", "theo dõi": "Theo dõi"}).fillna("Đã khớp")
    show = show[["Nhóm", "Loại", "Mức độ", "Số dòng", "MISA (tiền)", "Odoo (tiền)", "Chênh lệch (MISA - Odoo)"]]
    r = write_table(ws, show, row0=r + 1, widths={"Nhóm": 40}, filt=False, set_widths=False) + 2
    section(r, "2.  CHI THEO TÀI KHOẢN  (MISA chi so với Odoo Nợ, đã loại trùng và trừ chuyển nội bộ)")
    r = write_table(ws, summary[SUM_CHI_COLS], row0=r + 1, filt=False, bold_last=True, set_widths=False) + 2
    section(r, "3.  THU THEO TÀI KHOẢN  (Odoo Có so với phiếu thu MISA; chi tiết ở sheet 'Thu (Có)')")
    r = write_table(ws, summary[SUM_THU_COLS], row0=r + 1, filt=False, bold_last=True, set_widths=False) + 2
    section(r, "4.  THÔNG TIN & CẢNH BÁO")
    for line in info_lines:
        if line.startswith("KẾT QUẢ"):
            continue
        r += 1
        warn = line.startswith(("CẢNH BÁO", "Cùng mã")) or "LỆCH" in line[:12]
        icon = "⚠  " if warn else "•  "
        _merged(ws, f"A{r}:J{r}", icon + line, Font(name=FONT, size=10, color="9C5700" if warn else "404040"), None,
                Alignment(wrap_text=True, vertical="top", indent=1), max(16, 14 * (1 + len(line) // 150)))


def export(path, summary, chi, thu, nb, removed_df, day_df, day_acct, bd, info_lines, meta, sug_df=None, sug_info=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Tóm tắt"
    write_dashboard(ws, meta, summary, bd, info_lines)

    todo = build_todo(chi, thu, nb, sug_info)
    ws = wb.create_sheet("Cần xử lý")
    _page(ws, tab="C00000", freeze="A2")
    write_table(ws, todo, widths={"Nhóm": 30, "Tài khoản": 40, "Mã GD Odoo": 26, "Diễn giải ngân hàng": 75,
                                  "Người hưởng/chuyển (NH)": 30, "Đối tượng MISA": 30, "Diễn giải MISA": 55, "Ghi chú": 60,
                                  "Gợi ý": 95})

    if sug_df is not None:
        ws = wb.create_sheet("Gợi ý ghép")
        _page(ws, tab="ED7D31", freeze="E3")
        bands = [(0, 5, "GỢI Ý (chỉ để tham khảo, không tự ghép)", "C55A11"),
                 (6, 11, "BÊN MISA", "2F5597"), (12, 18, "BÊN ODOO (NGÂN HÀNG)", "548235"), (19, 19, "", NAVY)]
        write_table(ws, sug_df, bands=bands)
        for c in ws[2]:
            c.fill = _fill(NAVY)

    def day_sheet(name, df, tab):
        cols = (["Ngày"] + (["Tài khoản"] if "Tài khoản" in df.columns else [])
                + [c for c in CHI_BAND if c in df.columns] + [c for c in THU_BAND if c in df.columns])
        df = df[cols]
        n0 = 1 + ("Tài khoản" in cols)
        n_chi = sum(c in CHI_BAND for c in cols)
        bands = [(0, n0 - 1, "", NAVY), (n0, n0 + n_chi - 1, "CHI  (Odoo Nợ so với UNC trên MISA)", "2F5597"),
                 (n0 + n_chi, len(cols) - 1, "THU  (Odoo Có so với phiếu thu trên MISA)", "548235")]
        ws_ = wb.create_sheet(name)
        _page(ws_, tab=tab, freeze=f"{get_column_letter(n0 + 1)}3")
        write_table(ws_, df, bands=bands, bold_last=(name == "Theo ngày"), filt=(name != "Theo ngày"), widths={"Tài khoản": 32, "Ngày": 13})
        for c in ws_[2]:
            c.fill = _fill(NAVY)

    day_sheet("Theo ngày", day_df, "2F5597")
    day_sheet("Theo ngày - TK", day_acct, "2F5597")
    dhp_chi = chi[chi["Nhóm"] == "Chi TK DHP (hạch toán tab Quỹ MISA)"]
    if not dhp_chi.empty:
        ws_dhp = wb.create_sheet("Chi TK DHP (tab Quỹ)")
        _page(ws_dhp, tab="1F3864", freeze="A2")
        write_table(ws_dhp, dhp_chi)
    for name, df, tab in (("Chi - Tất cả", chi, "7F7F7F"), ("Thu (Có)", thu, "7F7F7F"), ("Chuyển nội bộ", nb, "7F7F7F"),
                          ("Loại trùng", removed_df, "BF9000")):
        ws = wb.create_sheet(name)
        _page(ws, tab=tab, freeze="A2")
        write_table(ws, df)
    wb.save(path)


def newest(folder, *patterns):
    files = [f for pt in patterns for f in glob.glob(os.path.join(folder, pt)) if not os.path.basename(f).startswith(("~$", "DoiChieu_"))]
    if not files:
        sys.exit(f"Không tìm thấy file '{' / '.join(patterns)}' trong {folder}")
    return max(files, key=os.path.getmtime)


def _fmt_money(v):
    return "" if pd.isna(v) else f"{v:,.0f}"


def _file_line(label, path, df_date):
    mt = datetime.fromtimestamp(os.path.getmtime(path))
    rng = f" | ngày {df_date.min():%d/%m/%Y}-{df_date.max():%d/%m/%Y}" if df_date.notna().any() else ""
    return f"{label}: {os.path.basename(path)} (sửa lúc {mt:%d/%m/%Y %H:%M}){rng}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="*", help="ODOO.xlsx MISA.xlsx")
    ap.add_argument("--dir", default=".")
    ap.add_argument("--misa-from", choices=["auto", "file", "odoo"], default="auto",
                    help="nguồn phía MISA: file xuất tay (file), phiếu sync trên Odoo (odoo) hoặc file mới nhất trong 2 loại (auto)")
    ap.add_argument("--out-dir", help=f"thư mục xuất kết quả (mặc định: thư mục con '{OUT_SUBDIR}' trong thư mục chứa file Odoo)")
    ap.add_argument("--name", help="tên file kết quả (không cần đuôi .xlsx), ví dụ 2026-10-09. Mặc định: DoiChieu_<ngày giờ>")
    ap.add_argument("--no-clip", action="store_true", help="không cắt 2 file về khoảng ngày chung")
    ap.add_argument("--misa-quy", help="đường dẫn file MISA tab Quỹ (phân hệ tiền mặt / DHP)")
    ap.add_argument("--open", action="store_true", help="mở thư mục kết quả sau khi chạy xong (Windows)")
    a = ap.parse_args()
    pats = {"auto": (MISA_PATTERN, PHIEU_PATTERN), "file": (MISA_PATTERN,), "odoo": (PHIEU_PATTERN,)}[a.misa_from]
    odoo_path, misa_path = (a.files if len(a.files) == 2 else (newest(a.dir, ODOO_PATTERN), newest(a.dir, *pats)))
    print("Odoo:", odoo_path, "\nMISA:", misa_path)

    odoo = read_odoo(odoo_path)
    misa = read_misa(misa_path, odoo)
    misa_quy_path = a.misa_quy
    if not misa_quy_path:
        try:
            misa_quy_path = newest(a.dir, "*Qũy*.xlsx", "*quy*.xlsx", "*Quy*.xlsx")
        except (Exception, SystemExit):
            misa_quy_path = None
    if misa_quy_path and os.path.exists(misa_quy_path):
        misa_q = read_misa_quy(misa_quy_path)
        if misa_q is not None and not misa_q.empty:
            misa = pd.concat([misa, misa_q], ignore_index=True)
            print(f"MISA Quỹ: {misa_quy_path} ({len(misa_q)} dòng)")
    info = [_file_line("Odoo", odoo_path, odoo.date), _file_line("MISA", misa_path, misa.date)]
    if misa_quy_path and os.path.exists(misa_quy_path):
        info.append(_file_line("MISA Quỹ", misa_quy_path, misa.date))

    log = RunLog()
    log.add(f"Chạy lúc {datetime.now():%d/%m/%Y %H:%M:%S}")
    log.add("Tham số: " + " ".join(sys.argv[1:]))
    for line in info:
        log.add(line)
    odoo, misa, notes = unify_accounts(odoo, misa)
    odoo_all, misa_all = odoo.copy(), misa.copy()
    log.section("1. ĐỌC FILE")
    log.add(f"Odoo: {len(odoo)} dòng | MISA: {len(misa)} dòng")
    for n in notes:
        log.add("  " + n)
    clipped_o, clipped_m = [], []
    if not a.no_clip:
        misa, odoo, n2 = clip_dates(misa, odoo)
        notes += n2
        clipped_o = sorted(set(odoo_all.src_row.astype(str)) - set(odoo.src_row.astype(str)))
        clipped_m = sorted(set(misa_all.src_row.astype(str)) - set(misa.src_row.astype(str)))
    log.section("2. CẮT KHOẢNG NGÀY CHUNG")
    for n in (n2 if not a.no_clip else ["Bỏ qua (--no-clip)"]):
        log.add("  " + n)
    log.add(f"Dòng Odoo bị cắt ({len(clipped_o)}): {clipped_o[:300]}{' ...' if len(clipped_o) > 300 else ''}")
    log.add(f"Dòng MISA bị cắt ({len(clipped_m)}): {clipped_m[:300]}{' ...' if len(clipped_m) > 300 else ''}")
    global EDGE
    if odoo.date.notna().any() and misa.date.notna().any():
        EDGE = (max(odoo.date.min(), misa.date.min()), min(odoo.date.max(), misa.date.max()))
    odoo, removed_rows, removed_df, dwarn = dedupe_odoo(odoo)
    odoo_raw = pd.concat([odoo, removed_rows], ignore_index=True)
    if len(removed_df):
        r_n = removed_df.loc[removed_df["Chiều"] == "Nợ", "Số tiền"]
        r_c = removed_df.loc[removed_df["Chiều"] == "Có", "Số tiền"]
        notes.append(f"Đã loại {len(removed_df)} giao dịch Odoo trùng (Nợ {len(r_n)} dòng {r_n.sum():,.0f}; Có {len(r_c)} dòng "
                     f"{r_c.sum():,.0f}) - xem sheet 'Loại trùng'.")
    notes += dwarn
    log.section("3. LOẠI GIAO DỊCH TRÙNG (Odoo)")
    log.add(f"Đã loại {len(removed_df)} dòng")
    for _, r in removed_df.iterrows():
        log.add(f"  mã {r['Mã giao dịch']} | {r['Chiều']} {r['Số tiền']:,.0f} | bỏ dòng {r['Dòng bị loại (file Odoo)']} "
                f"(nhãn '{r['Nhãn gốc bị loại']}'), giữ dòng {r['Dòng giữ lại (file Odoo)']}")
    for w_ in dwarn:
        log.add("  CẢNH BÁO: " + w_)

    chi, thu, nb, used_nb = reconcile(misa, odoo)
    odoo_rest = odoo.drop(index=list(used_nb))
    nb_used = odoo.loc[sorted(used_nb)]
    misa_core = misa[~misa.is_ctnb]
    summary = summarize(misa_core, odoo, odoo_rest, nb_used, removed_rows, chi, thu)
    bd = breakdown(chi, thu, nb, removed_df)
    day_df, day_acct = by_day(misa_core, odoo_raw, odoo_rest, nb_used, removed_rows, chi, thu)

    need_chi = chi[chi["Nhóm"].isin(NEED_GROUPS)]
    need_thu = thu[thu["Nhóm"].isin(NEED_GROUPS)]
    need_nb = nb[nb["Nhóm"].isin(NEED_GROUPS)]
    sum_abs = need_chi["Chênh lệch (MISA - Odoo)"].abs().sum() + need_thu["Chênh lệch (MISA - Odoo)"].abs().sum()
    n_watch = int(chi["Nhóm"].isin(WATCH_GROUPS).sum() + thu["Nhóm"].isin(WATCH_GROUPS).sum())
    cons_ok, cons_lines = conservation(odoo_all, misa_all, clipped_o, clipped_m, removed_df, chi, thu, nb)
    key = (f"KẾT QUẢ: chi/thu cần xử lý {len(need_chi) + len(need_thu)} dòng (Σ|chênh lệch| {sum_abs:,.0f}); "
           f"phiếu chuyển nội bộ cần xem {len(need_nb)}/{len(nb)}; dòng theo dõi {n_watch}.")
    info = [key] + info + notes
    info.append(("Kiểm tra bảo toàn ĐẠT. " if cons_ok else "CẢNH BÁO - Kiểm tra bảo toàn LỆCH. ") + " | ".join(cons_lines))
    info.append("Chênh lệch luôn tính MISA trừ Odoo (dương = MISA nhiều hơn). Chênh lệch dương/âm có thể bù trừ nhau, "
                "xem thêm cột Σ|chênh| ở sheet 'Theo ngày'. Cột 'Dòng ... (file)' cho biết số dòng trong file nguồn để tìm lại.")

    sug_df, sug_map, sugs = build_suggestions(chi, thu, misa_all[~misa_all.is_ctnb])
    sug_info = (sugs, sug_df, sug_map)
    cnt = sug_df["Mức tin cậy"].value_counts()
    info.append(f"Gợi ý ghép: {len(sug_df)} gợi ý (Cao {cnt.get('Cao', 0)}, Trung bình {cnt.get('Trung bình', 0)}, Thấp {cnt.get('Thấp', 0)}) "
                f"- xem sheet 'Gợi ý ghép'. Chỉ để tham khảo, tool không tự ghép.")
    log.section("3b. GỢI Ý GHÉP")
    for _, r in sug_df.iterrows():
        log.add(f"  {r['Mã']} [{r['Mức tin cậy']}] {r['Loại gợi ý']} | {r['Loại']} | MISA {r['MISA: Số chứng từ'] or '-'} "
                f"({_fmt_money(r['MISA: Số tiền'])}) <-> Odoo {r['Odoo: Mã GD'] or '-'} ({_fmt_money(r['Odoo: Số tiền'])}) | {r['Lý do']}")
    log.section("4. CHUYỂN TIỀN NỘI BỘ")
    for how, n_ in nb["Cách ghép"].replace("", "(không ghép được)").value_counts().items():
        log.add(f"  {n_:>4} phiếu: {how}")
    for _, r in nb.iterrows():
        log.add(f"  {r['Số chứng từ MISA']} | {r['Số tiền MISA']:,.0f} | {r['Nhóm']} | Nợ dòng {r['Dòng Nợ (file Odoo)'] or '-'} ({r['TK chuyển đi (Nợ)']}) "
                f"-> Có dòng {r['Dòng Có (file Odoo)'] or '-'} ({r['TK nhận (Có)']}) | {r['Cách ghép']}")
    for name_, df_ in (("5. CHI", chi), ("6. THU", thu)):
        log.section(f"{name_}: kết quả ghép")
        for how, n_ in df_["Cách ghép"].replace("", "(chưa ghép)").value_counts().items():
            log.add(f"  {n_:>4} dòng: {how}")
        for g, n_ in df_["Nhóm"].value_counts().items():
            log.add(f"  nhóm {g}: {n_}")
        for _, r in df_[df_["Nhóm"].isin(NEED_GROUPS | WATCH_GROUPS)].iterrows():
            log.add(f"  [{r['Nhóm']}] {r['Tài khoản']} | MISA dòng {r['Dòng MISA (file)'] or '-'} {r['Số chứng từ MISA']} "
                    f"({_fmt_money(r['Số tiền MISA'])}) | Odoo dòng {r['Dòng Odoo (file)'] or '-'} ({_fmt_money(r['Số tiền Odoo'])}) | {r['Ghi chú']}")
    log.section("7. KIỂM TRA BẢO TOÀN")
    log.add("KẾT QUẢ: " + ("ĐẠT" if cons_ok else "LỆCH"))
    for l_ in cons_lines:
        log.add("  " + l_)
    log.section("8. KẾT QUẢ CUỐI")
    log.add(key)

    d_lo = max([x for x in (odoo.date.min(), misa.date.min()) if pd.notna(x)], default=None)
    d_hi = min([x for x in (odoo.date.max(), misa.date.max()) if pd.notna(x)], default=None)
    rng_txt = f"{d_lo:%d/%m/%Y} – {d_hi:%d/%m/%Y}" if d_lo is not None and d_hi is not None else "không rõ"
    meta = {
        "subtitle": f"Khoảng ngày {rng_txt}   |   Odoo: {os.path.basename(odoo_path)}   |   MISA: {os.path.basename(misa_path)}   |   Chạy lúc {datetime.now():%d/%m/%Y %H:%M}",
        "n_need": len(need_chi) + len(need_thu), "sum_abs": sum_abs, "nb_need": len(need_nb), "nb_total": len(nb), "n_watch": n_watch,
        "cons_ok": cons_ok,
        "cons_sub": f"Odoo {len(odoo_all)} dòng · MISA {len(misa_all)} dòng; mỗi dòng xuất hiện đúng 1 lần" if cons_ok else "có dòng nguồn bị thiếu/trùng, xem phần Thông tin",
    }

    out_dir = a.out_dir or os.path.join(os.path.dirname(os.path.abspath(odoo_path)), OUT_SUBDIR)
    os.makedirs(out_dir, exist_ok=True)
    name = re.sub(r'[\\/:*?"<>|]', "_", (a.name or f"DoiChieu_{datetime.now():%Y%m%d_%H%M}").strip()) or "DoiChieu"
    out = os.path.join(out_dir, name + ".xlsx")
    args = (summary, chi, thu, nb, removed_df, day_df, day_acct, bd, info, meta, sug_df, sug_info)
    try:
        export(out, *args)  # nếu file cùng tên đã có thì ghi đè (chạy lại cùng ngày)
    except PermissionError:  # file cũ đang mở trong Excel nên không ghi đè được
        out = os.path.join(out_dir, f"{name}_{datetime.now():%H%M%S}.xlsx")
        print(f"File {name}.xlsx đang mở trong Excel, nên lưu thành {os.path.basename(out)}")
        export(out, *args)
    log_path = os.path.splitext(out)[0] + ".log"
    log.save(log_path)

    print("\n=== THÔNG TIN ===")
    for line in info:
        print(" -", line)
    money = {c: _fmt_money for c in summary.columns if "tiền" in c or "Chênh" in c}
    print("\n=== TÓM TẮT THEO TÀI KHOẢN (CHI) ===")
    print(summary[SUM_CHI_COLS].to_string(index=False, formatters=money))
    print("\n=== PHÂN RÃ THEO NGUYÊN NHÂN ===")
    print(bd.to_string(index=False, formatters={c: _fmt_money for c in ("MISA (tiền)", "Odoo (tiền)", "Chênh lệch (MISA - Odoo)")}))
    if len(day_df) > 2:
        print("\n=== THEO NGÀY ===")
        show = day_df[["Ngày", "MISA chi", "Odoo Nợ còn lại", "Chênh lệch chi (MISA - Odoo)", "Σ|chênh chi| theo TK",
                       "MISA thu", "Odoo Có còn lại", "Chênh lệch thu (MISA - Odoo)"]]
        print(show.to_string(index=False, formatters={c: _fmt_money for c in show.columns if c != "Ngày"}))
    if len(need_chi):
        print("\n=== DÒNG CHI CẦN XEM (tối đa 60 dòng đầu, đủ ở file Excel) ===")
        cols = ["Nhóm", "Cách ghép", "Ngày", "Tài khoản", "Số chứng từ MISA", "Mã GD Odoo", "Số tiền MISA", "Số tiền Odoo"]
        x = need_chi[cols].head(60).copy()
        x["Ngày"] = x["Ngày"].dt.strftime("%d/%m/%Y")
        print(x.to_string(index=False, formatters={"Số tiền MISA": _fmt_money, "Số tiền Odoo": _fmt_money}))
    print("\nĐã xuất:", out)
    print("Log:", log_path)
    if a.open and hasattr(os, "startfile"):
        try:
            os.startfile(out_dir)
        except OSError:
            pass


if __name__ == "__main__":
    main()
