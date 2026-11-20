# -*- coding: utf-8 -*-
"""Tool dòng lệnh (CLI): Khớp hóa đơn điện tử meInvoice/Odoo theo Mã FT ngân hàng.

Chạy:
    python khop_hoadon_theo_ft.py
    python khop_hoadon_theo_ft.py --input "D:\\Users\\nv404\\Downloads\\SAO KE SO PHU_1.xlsx" --invoices-dir "D:\\Downloads\\HoaDon" --output-dir "D:\\HOA_DON_THEO_MA_FT"
"""
import argparse
import os
import sys

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, r"d:\WEB_PORTAL\doichieu_web")

from core import ft_invoice_matcher, odoo_conn


def main():
    parser = argparse.ArgumentParser(description="Khớp hóa đơn theo mã FT ngân hàng.")
    parser.add_argument(
        "--input", "-i",
        default=r"D:\Users\nv404\Downloads\SAO KE SO PHU_1.xlsx",
        help="Đường dẫn file Excel sao kê sổ phụ ngân hàng",
    )
    parser.add_argument(
        "--invoices-dir", "-d",
        default=r"D:\Users\nv404\Downloads\HoaDon_meInvoice",
        help="Thư mục chứa hóa đơn PDF tải từ meInvoice về",
    )
    parser.add_argument(
        "--output-dir", "-o",
        default=r"D:\HOA_DON_THEO_MA_FT",
        help="Thư mục xuất hóa đơn đã đổi tên theo mã FT",
    )
    args = parser.parse_args()

    print("=" * 60)
    print("KHỚP HÓA ĐƠN THEO MÃ FT NGÂN HÀNG (meInvoice & Odoo)")
    print("=" * 60)
    print(f"File sao kê: {args.input}")
    print(f"Thư mục HĐ nguồn: {args.invoices_dir}")
    print(f"Thư mục HĐ đích: {args.output_dir}\n")

    if not os.path.exists(args.input):
        print(f"❌ Không tìm thấy file sao kê: {args.input}")
        return

    cfg = odoo_conn.current()
    if not cfg.complete:
        print("❌ Chưa cấu hình thông tin Odoo.")
        return

    print("1. Đang đọc và phân tích sổ phụ ngân hàng...")
    rows = ft_invoice_matcher.parse_statement(args.input)
    print(f"   -> Đã đọc {len(rows)} giao dịch.")

    print("\n2. Đang truy vấn Odoo & meInvoice khớp DMH và Số HĐ...")
    df_map = ft_invoice_matcher.build_ft_invoice_mapping(rows, cfg)

    out_excel = os.path.join(os.path.dirname(args.input), "BANG_KE_HOA_DON_THEO_MA_FT.xlsx")
    df_map.to_excel(out_excel, index=False)
    print(f"   -> Đã xuất Bảng kê Master Excel: {out_excel}")

    matched_cnt = len(df_map[df_map["Trạng thái đối chiếu"] == "Đã khớp hóa đơn"])
    print(f"   -> Kết quả: {matched_cnt} hóa đơn đã khớp thông tin đầy đủ.")

    if os.path.exists(args.invoices_dir):
        print(f"\n3. Đang quét thư mục `{args.invoices_dir}` và đổi tên tệp PDF theo Mã FT...")
        res = ft_invoice_matcher.match_and_rename_invoices(args.invoices_dir, args.output_dir, df_map)
        print(f"   -> Đã đổi tên thành công: {res['matched_count']} / {res['total_pdfs']} file.")
        print(f"   -> Thư mục kết quả: {res['output_folder']}")
    else:
        print(f"\n💡 Thư mục `{args.invoices_dir}` chưa tồn tại.")
        print("   Hãy tải toàn bộ hóa đơn từ MISA meInvoice (vào Mua hàng -> meInvoice -> Tải xuống PDF)")
        print(f"   và giải nén vào `{args.invoices_dir}` rồi chạy lại tool để tự động đổi tên.")


if __name__ == "__main__":
    main()
