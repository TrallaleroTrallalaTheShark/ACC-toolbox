# -*- coding: utf-8 -*-
"""Script CLI tự động tải hóa đơn điện tử đầu vào từ MISA meInvoice về máy tính.

Hỗ trợ 2 cơ chế:
1. Tải qua Token phiên làm việc Web (Dễ dùng nhất, không cần mua gói Open API)
2. Tải qua MISA Open API / OAuth2
"""
import datetime as dt
import os
from pathlib import Path
import sys

# Thêm thư mục gốc vào sys.path để gọi core
SCRIPT_DIR = Path(__file__).resolve().parent
ROOT_DIR = SCRIPT_DIR.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

from core import meinvoice, secrets_store

DEFAULT_DOWNLOAD_DIR = meinvoice.DEFAULT_DOWNLOAD_DIR


class MisaMeInvoiceDownloader(meinvoice.MeInvoiceClient):
    """Kế thừa MeInvoiceClient để tương thích hoàn toàn với các script cũ."""
    def download_by_invoice_ids(self, invoice_ids: list, data_type: str = "PDF") -> int:
        res = self.download_invoices(invoice_ids, data_type=data_type, target_dir=self.download_dir)
        return res.get("downloaded", 0)

    def download_range_via_web_api(self, from_date: str, to_date: str, data_type: str = "PDF") -> int:
        ok, msg, raw_items, df = self.search_invoices(from_date, to_date)
        if not ok or not raw_items:
            print(f"-> {msg}")
            return 0
        inv_ids = [str(it.get("InvoiceId") or it.get("Id") or it.get("TransactionID") or "") for it in raw_items]
        inv_ids = [x for x in inv_ids if x]
        print(f"-> Tìm thấy {len(inv_ids)} hóa đơn. Đang tiến hành tải...")
        return self.download_by_invoice_ids(inv_ids, data_type=data_type)


def main():
    print("=" * 65)
    print("  CÔNG CỤ TỰ ĐỘNG TẢI HÓA ĐƠN ĐẦU VÀO TỪ MISA MEINVOICE")
    print("=" * 65)

    creds = secrets_store.load_meinvoice_creds()
    saved_token = creds.get("token", "")

    if saved_token:
        print("\n[i] Tìm thấy Token đã ghi nhớ từ trước!")
        use_saved = input("Sử dụng Token đã lưu? (Y/n): ").strip().lower()
        if use_saved not in ("n", "no"):
            token = saved_token
        else:
            token = ""
    else:
        token = ""

    if not token:
        print("\nHướng dẫn lấy Token phiên đăng nhập (chỉ mất 10 giây):")
        print(" 1. Mở trình duyệt Chrome/Edge và đăng nhập: https://app.meinvoice.vn")
        print(" 2. Nhấn phím F12 -> chọn tab 'Console'")
        print(" 3. Gõ lệnh: copy(localStorage.getItem('token') || sessionStorage.getItem('token'))")
        print(" 4. Mã token đã được tự động copy, chỉ cần bấm Ctrl+V dán vào đây.\n")

        token = input("Dán mã Token vào đây (hoặc Enter để đăng nhập tài khoản MISA): ").strip()

    downloader = MisaMeInvoiceDownloader(token=token)

    if not token:
        print("\nNhập thông tin tài khoản meInvoice:")
        tax_code = input(f"Mã số thuế [{creds.get('tax_code', '0107389886')}]: ").strip() or creds.get('tax_code', '0107389886')
        username = input(f"Tên đăng nhập / Email [{creds.get('username', 'bachlien@meinvoice.vn')}]: ").strip() or creds.get('username', 'bachlien@meinvoice.vn')
        import getpass
        password = getpass.getpass("Mật khẩu meInvoice: ").strip()
        if password:
            ok, msg = downloader.login_oauth(tax_code, username, password)
            if not ok:
                print(f"Không thể đăng nhập tự động ({msg}). Vui lòng lấy Token theo hướng dẫn F12.")
                input("Bấm Enter để thoát...")
                return
            else:
                secrets_store.save_meinvoice_creds(tax_code, username, downloader.token, str(downloader.download_dir))

    today = dt.date.today()
    start_sept = dt.date(2026, 9, 1)
    end_sept = dt.date(2026, 9, 30)

    print("\nKhoảng thời gian cần tải hóa đơn (YYYY-MM-DD):")
    d_from_str = input(f"Từ ngày [{start_sept}]: ").strip() or str(start_sept)
    d_to_str = input(f"Đến ngày [{end_sept}]: ").strip() or str(end_sept)

    out_dir = input(f"Thư mục lưu file [{downloader.download_dir}]: ").strip()
    if out_dir:
        downloader.download_dir = Path(out_dir)
        downloader.download_dir.mkdir(parents=True, exist_ok=True)

    print(f"\nBắt đầu tải hóa đơn về: {downloader.download_dir} ...")
    count = downloader.download_range_via_web_api(d_from_str, d_to_str)

    print("\n" + "=" * 65)
    print(f" HOÀN TẤT: Đã tải xong {count} hóa đơn.")
    print(f" Thư mục chứa file: {downloader.download_dir}")
    print("=" * 65)
    input("\nBấm Enter để đóng cửa sổ...")


if __name__ == "__main__":
    main()
