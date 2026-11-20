# -*- coding: utf-8 -*-
"""Script dòng lệnh lấy toàn bộ sao kê ngân hàng từ Odoo và lưu vào thư mục Downloads."""
import datetime as dt
import os
import sys
from pathlib import Path

# Thêm thư mục gốc vào đường dẫn import
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

if sys.platform == "win32":
    sys.stdout.reconfigure(encoding="utf-8")

from core import runner, secrets_store


def main():
    print("=" * 60)
    print(" CÔNG CỤ LẤY DỮ LIỆU SAO KÊ TOÀN BỘ NGÂN HÀNG TỪ ODOO")
    print("=" * 60)

    saved, key = secrets_store.load()
    if not key or not saved.get("user"):
        print("LỖI: Chưa có thông tin đăng nhập Odoo. Hãy cài đặt thông tin ở Web Portal trước.")
        input("Bấm Enter để thoát...")
        return

    cfg = runner.OdooCfg(
        url=saved.get("url") or "https://erp.vietmro.com",
        db=saved.get("db") or "vmoerp_prod",
        user=saved.get("user"),
        key=key
    )
    print(f"-> Tài khoản Odoo: {cfg.user} ({cfg.url})")

    today = dt.date.today()
    start_of_month = today.replace(day=1)

    print(f"\nNhập khoảng ngày cần lấy sao kê (Định dạng YYYY-MM-DD):")
    d_from_input = input(f"Từ ngày [{start_of_month}]: ").strip()
    d_to_input = input(f"Đến ngày [{today}]: ").strip()

    try:
        d_from = dt.date.fromisoformat(d_from_input) if d_from_input else start_of_month
    except Exception:
        print("Ngày không hợp lệ, dùng ngày đầu tháng.")
        d_from = start_of_month

    try:
        d_to = dt.date.fromisoformat(d_to_input) if d_to_input else today
    except Exception:
        print("Ngày không hợp lệ, dùng ngày hôm nay.")
        d_to = today

    print(f"\nĐang lấy giao dịch từ {d_from:%d/%m/%Y} đến {d_to:%d/%m/%Y}...")

    res = runner.run_fetch_odoo_transactions(
        cfg=cfg,
        d_from=d_from,
        d_to=d_to,
        on_step=lambda m: print(" ", m)
    )

    if not res.ok:
        print("\n[LỖI]:", res.error)
        if res.detail:
            print("\nChi tiết:", res.detail)
        input("\nBấm Enter để thoát...")
        return

    print("\n" + "=" * 60)
    print(f" THÀNH CÔNG: Đã lấy {res.total_count:,} giao dịch ({res.banks_count} ngân hàng)")
    print(f" -> Tổng tiền vào (Ghi có): {res.total_credit:,.0f} đ")
    print(f" -> Tổng tiền ra (Ghi nợ) : {res.total_debit:,.0f} đ")
    print(f" -> Chưa khớp phiếu MISA  : {len(res.df_pending):,} giao dịch")
    print("=" * 60)

    # Lưu vào Downloads
    download_dir = Path("D:/Users/nv404/Downloads")
    if not download_dir.exists():
        download_dir = Path.home() / "Downloads"

    out_file = download_dir / res.xlsx_name
    out_file.write_bytes(res.xlsx_bytes)
    print(f"\n[OK] Đã lưu file Excel tại: {out_file}")

    if not res.df_summary.empty:
        print("\n--- BẢNG TÓM TẮT THEO TÀI KHOẢN ---")
        show_cols = [c for c in ["Ngân hàng", "Tài khoản (sổ)", "Số giao dịch", "Tổng ghi có (vào)", "Tổng ghi nợ (ra)"] if c in res.df_summary.columns]
        print(res.df_summary[show_cols].to_string(index=False))

    input("\nBấm Enter để đóng cửa sổ...")


if __name__ == "__main__":
    main()
