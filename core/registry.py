"""Danh sách công cụ hiện trên menu và trang chủ. Thêm công cụ mới = thêm một dòng Tool(...) và một file trong views/."""
from dataclasses import dataclass


@dataclass(frozen=True)
class Tool:
    id: str            # dùng cho khóa CSS, chỉ chữ thường và gạch dưới
    title: str
    icon: str
    blurb: str
    page: str          # đường dẫn file trong views/
    url_path: str
    accent: str        # màu nhấn của thẻ
    tags: tuple = ()


TOOLS = [
    Tool(
        id="khop_hoadon_ft",
        title="Khớp hóa đơn theo mã FT",
        icon="📑",
        blurb="Khớp sao kê với Odoo, tải hóa đơn meInvoice và đổi tên file PDF theo mã FT.",
        page="views/khop_hoadon_ft.py",
        url_path="khop-hoa-don-ft",
        accent="#8B5CF6",
        tags=("meInvoice", "Odoo", "PDF", "Mã FT", "Sổ phụ"),
    ),
    Tool(
        id="tra_cuu_chung_tu",
        title="Tra cứu chứng từ",
        icon="🔍",
        blurb="Tra cứu nhanh theo mã FT, mã PO, số hóa đơn, đối tác hoặc model hàng hóa.",
        page="views/tra_cuu_chung_tu.py",
        url_path="tra-cuu-chung-tu",
        accent="#0EA5E9",
        tags=("Mã FT", "PO", "meInvoice", "360° Tracing", "Cấn trừ cọc"),
    ),
    Tool(
        id="tra_cuu_hop_dong",
        title="Tra cứu Hợp đồng & Hồ sơ NH",
        icon="📜",
        blurb="Tìm HĐMB theo DMH, HĐNT theo NCC và tự động gom hồ sơ chứng minh trả trước cho ngân hàng (chuẩn Bách Liên).",
        page="views/tra_cuu_hop_dong.py",
        url_path="tra-cuu-hop-dong",
        accent="#10B981",
        tags=("Hợp đồng", "HĐNT", "HĐMB", "Hồ sơ ngân hàng", "Bách Liên"),
    ),
    Tool(
        id="doichieu",
        title="Đối chiếu Odoo - MISA",
        icon="🧾",
        blurb="Tải sao kê ngân hàng từ Odoo và đối chiếu chênh lệch thu chi với MISA.",
        page="views/doi_chieu.py",
        url_path="doi-chieu",
        accent="#6FDBBE",
        tags=("Odoo", "Sao kê", "MISA", "Excel"),
    ),
    Tool(
        id="kiemtrapo",
        title="Kiểm tra ghi chú PO",
        icon="📋",
        blurb="Tra cứu ghi chú của phòng mua hàng theo danh sách mã PO.",
        page="views/kiem_tra_po.py",
        url_path="kiem-tra-po",
        accent="#F79009",
        tags=("Odoo", "PO"),
    ),
    Tool(
        id="tachdmh",
        title="Tách phiếu báo nợ MSB",
        icon="✂️",
        blurb="Tách file PDF giấy báo nợ thành từng trang và đặt tên theo mã đơn mua hàng.",
        page="views/tach_dmh.py",
        url_path="tach-phieu-bao-no",
        accent="#38BDF8",
        tags=("PDF", "MSB"),
    ),
    Tool(
        id="shinhan_misa",
        title="Sao kê Shinhan -> MISA",
        icon="💳",
        blurb="Phân loại chi phí thẻ Shinhan và xuất file Excel import vào MISA.",
        page="views/shb_to_misa.py",
        url_path="shinhan-misa",
        accent="#FF5A1F",
        tags=("Shinhan", "MISA", "6422", "Excel"),
    ),
]
