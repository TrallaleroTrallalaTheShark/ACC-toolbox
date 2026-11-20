# -*- coding: utf-8 -*-
"""Thư viện Pixel Art Icons độ phân giải cao cho Web Portal Kế toán.

Tất cả các icon được thiết kế theo hệ tọa độ lưới pixel (16x16) với thuật toán
nén chiều dài dòng (run-length optimization) và hiển thị sắc nét tuyệt đối
(crispEdges, image-rendering: pixelated) hòa quyện hoàn hảo cùng live wallpaper lo-fi pixel.
"""
import base64
from typing import Dict, List, Optional

PALETTE: Dict[str, Optional[str]] = {
    ".": None,             # Trong suốt
    "K": "#0A0E1A",       # Đen tuyền / Viền pixel
    "D": "#1E293B",       # Xám đá sẫm
    "d": "#0F172A",       # Xám đá siêu sẫm
    "M": "#475569",       # Xám kim loại trung tính
    "L": "#94A3B8",       # Xám kim loại sáng
    "l": "#CBD5E1",       # Xám bạc
    "W": "#FFFFFF",       # Trắng tinh khiết
    "O": "#FF5A1F",       # Cam thương hiệu chủ đạo
    "o": "#FF8C42",       # Cam sáng
    "Z": "#FFC299",       # Cam highlight
    "C": "#38BDF8",       # Cyan rực rỡ (Bách Liên / Buổi sáng)
    "c": "#7DD3FC",       # Cyan pastel
    "P": "#C084FC",       # Tím thạch anh (ADG / Buổi chiều)
    "p": "#E9D5FF",       # Tím nhạt highlight
    "Y": "#FBBF24",       # Vàng hoàng gia (HTECH / Cảnh báo)
    "y": "#FEF08A",       # Vàng chanh sáng
    "G": "#10B981",       # Xanh lục ngọc bảo (Thành công / Tiền bạc)
    "g": "#6EE7B7",       # Xanh lục sáng
    "R": "#EF4444",       # Đỏ ruby (Gấp / Lỗi)
    "r": "#FCA5A5",       # Đỏ hồng
    "B": "#2563EB",       # Xanh dương Shinhan Sapphire
    "b": "#60A5FA",       # Xanh dương nhạt
}

MATRICES: Dict[str, List[str]] = {
    # 1. Logo thương hiệu: Đồng xu titan viền cam có tia sáng lấp lánh
    "brand": [
        "....KKKKKK......",
        "..KKMMLLMMKK.oo.",
        ".KMDDDDLDDDDOWWO",
        ".KMDDLDDDLDDDoOo",
        "KMDDDLWWWLDDMKK.",
        "KMDDDLWWWLDDMK..",
        "KMDDDDLLLDDDMK..",
        "KMDDLDDDLDDDMK..",
        "KMDDDLDLDDDDMK..",
        "KMDDDDLLLDDDMK..",
        "KMDDDDDDDDDDMK..",
        ".KMDDDDLDDDDK...",
        ".KMDDDDLDDDDK...",
        "..KKMMLLMMKK....",
        "....KKKKKK......",
        "................",
    ],
    # 2. Dashboard: Biểu đồ cột / Màn hình neon
    "dashboard": [
        "KKKKKKKKKKKKKKKK",
        "KLLLLLLLLLLLLLLK",
        "KLddddddddddddLK",
        "KLd.........yyLK",
        "KLd........yYYLK",
        "KLd...oO..yYYGLK",
        "KLd..ooO.yYYGGLK",
        "KLd.oooO.YYGGGLK",
        "KLdooooOGYYGGGLK",
        "KLdooooCGYYGGGLK",
        "KLdCoooCGYYGGGLK",
        "KLdCCooCGYYGGGLK",
        "KLdCCCCCGYYGGGLK",
        "KLLLLLLLLLLLLLLK",
        "KKKKKKMDDMKKKKKK",
        "....KKMMMMKK....",
    ],
    # 3. Đối chiếu sao kê (Receipt & checkmark):
    "doichieu": [
        "..KKKKKKKKKK....",
        "..KWWWWWWWWK....",
        "..KWBBBBBWWK.gG.",
        "..KWDDDDDWWKGWgG",
        "..KWDDDDDWWKGGWK",
        "..KWBBBBBWWK.GWK",
        "..KWDDDDDWWK.KWK",
        "..KWDDDDDWWK.KKK",
        "..KWBBBBBWWK....",
        "..KWDDDDDWWK....",
        "..KWBBBBBWWK....",
        "..KWDDDDDWWK....",
        "..KWGGGGGWWK....",
        "..KWKWKWKWKK....",
        "..KK.K.K.K......",
        "................",
    ],
    # 4. Kiểm tra PO (Clipboard & note checklist):
    "kiemtrapo": [
        ".....KKKK.......",
        "....KOOOOK......",
        "..KKKWLLWKKK....",
        "..KWWWWWWWWK....",
        "..KWGWWWWWWK....",
        "..KWWWWWWWWKO...",
        "..KWGWWWWWWKoO..",
        "..KWWWWWWWWK.oO.",
        "..KWGWWWWWWK..oO",
        "..KWWWWWWWWK...K",
        "..KWLLLLLLWK....",
        "..KWWWWWWWWK....",
        "..KWWWWWWWWK....",
        "..KKKKKKKKKK....",
        "................",
        "................",
    ],
    # 5. Tách phiếu báo nợ (Scissors cutting PDF):
    "tachdmh": [
        "....KKKKKK......",
        "....KRRRRWKK....",
        "....KRRRRWWK....",
        "....KWWWWWWK....",
        "....KWDWWWWK....",
        "....KWWWWWWK....",
        ".LL.KWDWWWWK.LL.",
        "LWWLKWWWWWWKLWWL",
        "LW.WLMK..KMLW.WL",
        "LWWL.MK..KM.LWWL",
        ".LL...MKMM...LL.",
        ".......KK.......",
        "......LWWL......",
        "......LW.L......",
        ".......LL.......",
        "................",
    ],
    # 6. Đẩy sao kê Shinhan lên MISA (Credit card chip & orange wave):
    "shinhan_misa": [
        "................",
        "KKKKKKKKKKKKKKKK",
        "KBBBBBBBBBBBBBBK",
        "KBbBBBBBBBBBBBBK",
        "KKKKKKKKKKKKKKKK",
        "KDDDDDDDDDDDDDDK",
        "KDKKDDDDDDDDDDDK",
        "KDYYKDDDDDDDDDDK",
        "KDYYKDDDDDOOODDK",
        "KDKKDDDDDDOooDDK",
        "KDDDDDDDDDOOODDK",
        "KDWWWWDWWWWDDDDK",
        "KBBBBBBBBBBBBBBK",
        "KKKKKKKKKKKKKKKK",
        "................",
        "................",
    ],
    # 6b. Tải hóa đơn meInvoice (Cloud/Invoice with download arrow):
    "tai_hoadon_meinvoice": [
        "....KKKKKKKK....",
        "...KWWWWWWWWK...",
        "...KWLLLLLLWK...",
        "...KWLLCCLLWK...",
        "...KWLLCCLLWK...",
        "...KWLCCCCLWK...",
        "...KWCCCCCCWK...",
        "...KW.CCCC.WK...",
        "...KW..CC..WK...",
        "...KW...C..WK...",
        "...KWCCCCCCWK...",
        "...KWCCCCCCWK...",
        "...KWWWWWWWWK...",
        "...KKKKKKKKKK...",
        "................",
        "................",
    ],
    # 6c. Khớp hóa đơn theo mã FT:
    "khop_hoadon_ft": [
        "....KKKKKKKK....",
        "...KWWWWWWWWK...",
        "...KWPPLLLLWK...",
        "...KWPPLLLLWK...",
        "...KWLLLLLLWK.gG",
        "...KWPPPPPPWKGWg",
        "...KWLLLLLLWKGGW",
        "...KWPPPPPPWK.GW",
        "...KWLLLLLLWK.KW",
        "...KWLLLLLLWKKKK",
        "...KWPPPPPPWK...",
        "...KWLLLLLLWK...",
        "...KWWWWWWWWK...",
        "...KKKKKKKKKK...",
        "................",
        "................",
    ],
    # 7. Pháp nhân Bách Liên (HQ Building):
    "blien": [
        ".......KK.......",
        ".......KR.......",
        "......KKKK......",
        "....KKDDDDKK....",
        "....KDCCCCDK....",
        "....KDccccDK....",
        "....KDCCCCDK....",
        "....KDCCCCDK....",
        "....KDccccDK....",
        "....KDCCCCDK....",
        "....KDCCCCDK....",
        "....KDccccDK....",
        "....KDCCCCDK....",
        "....KDDLLDDK....",
        "....KDDLLDDK....",
        "KKKKKKKKKKKKKKKK",
    ],
    # 8. Pháp nhân Anh Đức Glass (Faceted Crystal Diamond):
    "adg": [
        "......WW........",
        ".....WWWW.......",
        "....KKKKKK......",
        "..KKpPPPPpKK....",
        ".KWWpPPPPpWWK...",
        ".KPpPpPPpPpPK...",
        "KKPPPPPPPPPPKK..",
        ".KKPPPPPPPPKK...",
        "..KKPPPPPPKK....",
        "...KKPPPPKK.....",
        "....KKPPKK......",
        ".....KKKK.......",
        "......KK........",
        "................",
        "................",
        "................",
    ],
    # 9. Pháp nhân HTECH (Electric Lightning Bolt):
    "htech": [
        "........KK......",
        ".......KYYK.....",
        "......KYYYYK....",
        ".....KYYWWYK....",
        "....KYYYYYYK....",
        "...KYYWWYYK.....",
        "..KYYYYYYYYKKKK.",
        ".KYYYYYYYYYYYYK.",
        "..KKKKKYYWWYYK..",
        "......KYYYYYK...",
        ".....KYYWWYK....",
        "....KYYYYYK.....",
        "...KYYYYK.......",
        "..KYYYK.........",
        ".KYYK...........",
        ".KK.............",
    ],
    # 10. Buổi Sáng (Sun):
    "sun": [
        ".......YY.......",
        "....Y..YY..Y....",
        ".....KYYYYK.....",
        "..Y.KYYYYYYK.Y..",
        "...KYYyyyyYYK...",
        "..KYYyyyyyyYYK..",
        "YYKYYyyyyyyYYKYY",
        "YYKYYyyyyyyYYKYY",
        "..KYYyyyyyyYYK..",
        "...KYYyyyyYYK...",
        "..Y.KYYYYYYK.Y..",
        ".....KYYYYK.....",
        "....Y..YY..Y....",
        ".......YY.......",
        "................",
        "................",
    ],
    # 11. Buổi Chiều (Moon & Stars):
    "moon": [
        "......KKKK......",
        "....KKppppKK....",
        "...KpPPWWPPpK...",
        "..KpPPW..KpPK...",
        "..KpPPW...KKK...",
        "..KpPPW.........",
        "..KpPPW...WW....",
        "..KpPPW..WWWW...",
        "..KpPPW...WW....",
        "..KpPPW.........",
        "..KpPPW...KKK...",
        "...KpPPW.KpPK...",
        "....KKpWWPPK....",
        "......KKKK......",
        "................",
        "................",
    ],
    # 12. Đơn gấp (Flame / Fire):
    "flame": [
        ".......KK.......",
        "......KRRK......",
        ".....KROORK.....",
        "....KROOYoRK....",
        "....KROYYYoRK...",
        "...KROOYYYoRK...",
        "...KROYYYYoRK...",
        "..KROYYYYYoRK...",
        "..KROYYWYYoRK...",
        "..KROYYWYYoRK...",
        "..KROOYYYoRK....",
        "...KROOYoRK.....",
        "....KRROORK.....",
        ".....KRRRK......",
        "......KK........",
        "................",
    ],
    # 13. Giờ công (Hourglass):
    "clock": [
        "..KKKKKKKKKKKK..",
        "..KLLLLLLLLLLK..",
        "...KDDDDDDDDDK..",
        "....KDWWWWWDK...",
        ".....KDGGDDK....",
        "......KDGGK.....",
        ".......KGK......",
        "......KDGDK.....",
        ".....KDGGGGK....",
        "....KDGGGGGGK...",
        "...KDGGGGGGGGK..",
        "..KDDDDDDDDDDK..",
        "..KLLLLLLLLLLK..",
        "..KKKKKKKKKKKK..",
        "................",
        "................",
    ],
    # 14. Tổng tiền thanh toán (Cash / Banknote):
    "cash": [
        "................",
        "KKKKKKKKKKKKKKKK",
        "KGGGGGGGGGGGGGGK",
        "KGWWGGGGGGGGWWGK",
        "KGW.GGKYYKGG.WGK",
        "KGG..KYYYYK..GGK",
        "KGG..KYWWYK..GGK",
        "KGG..KYYYYK..GGK",
        "KGW.GGKYYKGG.WGK",
        "KGWWGGGGGGGGWWGK",
        "KGGGGGGGGGGGGGGK",
        "KKKKKKKKKKKKKKKK",
        ".KKKKKKKKKKKKKK.",
        "................",
        "................",
        "................",
    ],
    # 15. Chốt KPI (Rocket):
    "rocket": [
        "...........KK...",
        "..........KRRK..",
        ".........KROOK..",
        "........KRLWWK..",
        ".......KRLLLWK..",
        "......KRLCCLWK..",
        ".....KRLCCCWK...",
        "....KRLCLWWK....",
        "..KKKLLLLWK.....",
        ".KRKLLLLWKKK....",
        ".KRRKLLLWKRRK...",
        "..KKKYYYWKRRK...",
        "...KYOOOYKKK....",
        "..KROOOORK......",
        ".KRRKKKK........",
        ".KK.............",
    ],
    # 16. Khóa Odoo / LAN (Lock):
    "lock": [
        ".....KKKKKK.....",
        "....KLLLLLLK....",
        "...KLWKKKKWLK...",
        "...KLWK..KWLK...",
        "...KLWK..KWLK...",
        "..KKKKKKKKKKKK..",
        "..KYYYYYYYYYYK..",
        "..KYYyYYYYyYYK..",
        "..KYYYYKKYYYYK..",
        "..KYYYYKKYYYYK..",
        "..KYYYYYYYYYYK..",
        "..KKKKKKKKKKKK..",
        "................",
        "................",
        "................",
        "................",
    ],
    # 17. Checkmark Đạt / Khớp:
    "check": [
        "................",
        "......KKKK......",
        "....KKGGGGKK....",
        "...KGGGGGGGGK...",
        "..KGGGGGGGGWWK..",
        "..KGGGGGGGWWGK..",
        ".KGGGGGGGWGGGK..",
        ".KGGWGGGWGGGGK..",
        ".KGGWWGWGGGGGK..",
        ".KGGGWWWGGGGGK..",
        "..KGGGWGGGGGK...",
        "..KGGGGGGGGK....",
        "...KGGGGGGK.....",
        "....KKKKKK......",
        "................",
        "................",
    ],
    # 18. Cảnh báo Lệch / Alert:
    "alert": [
        ".......KK.......",
        "......KYYK......",
        "......KYYK......",
        ".....KYYYYK.....",
        "....KYYDDYYK....",
        "....KYYDDYYK....",
        "...KYYYDDYYYK...",
        "...KYYYDDYYYK...",
        "..KYYYYDDYYYYK..",
        "..KYYYYYYYYYYK..",
        ".KYYYYYDDYYYYYK.",
        ".KYYYYYDDYYYYYK.",
        "KKKKKKKKKKKKKKKK",
        "................",
        "................",
        "................",
    ],
    # 19. Tìm kiếm (Search):
    "search": [
        "....KKKKKK......",
        "..KKCCCCCCKK....",
        ".KCCcWWcCCCCK...",
        ".KCcW..cCCCCK...",
        "KCCCW..cCCCCK...",
        "KCCCCccCCCCCK...",
        "KCCCCCCCCCCCK...",
        ".KCCCCCCCCCK....",
        "..KKCCCCCCKK....",
        "....KKCCKKKK....",
        "......KKMDDDK...",
        ".......KMDDDK...",
        "........KMDDDK..",
        ".........KMDDDK.",
        "..........KKKK..",
        "................",
    ],
    # 20. Mẹo / Gợi ý (Bulb):
    "bulb": [
        "......KKKK......",
        "....KKYYYYKK....",
        "...KYYyyyyYYK...",
        "..KYYyWWWWyyYK..",
        "..KYYyW..WyyYK..",
        "..KYYyyyyyyyYK..",
        "...KYYYYYYYYK...",
        "....KYYYYYYK....",
        ".....KLLLLK.....",
        ".....KLLLLK.....",
        ".....KDDDDK.....",
        "......KKKK......",
        "................",
        "................",
        "................",
        "................",
    ],
    # 21. Ngân hàng (Bank / Vault):
    "bank": [
        ".......KK.......",
        "......KYYK......",
        "....KKYYYYKK....",
        "..KKYYYYYYYYKK..",
        ".KYYYYYYYYYYYYK.",
        "KKKKKKKKKKKKKKKK",
        ".KWWK.KWWK.KWWK.",
        ".KWWK.KWWK.KWWK.",
        ".KWWK.KWWK.KWWK.",
        ".KWWK.KWWK.KWWK.",
        ".KWWK.KWWK.KWWK.",
        "KKKKKKKKKKKKKKKK",
        "KDDDDDDDDDDDDDDK",
        "KKKKKKKKKKKKKKKK",
        "................",
        "................",
    ],
}


def _matrix_to_optimized_svg(rows: List[str]) -> str:
    """Chuyển ma trận pixel thành SVG tối ưu hóa bằng run-length horizontal merging."""
    h = len(rows)
    w = len(rows[0])
    rects: List[str] = []
    for y, row in enumerate(rows):
        x = 0
        row_len = len(row)
        while x < row_len:
            char = row[x]
            col = PALETTE.get(char)
            if not col:
                x += 1
                continue
            run_len = 1
            while x + run_len < row_len and row[x + run_len] == char:
                run_len += 1
            w_attr = f' width="{run_len}"' if run_len > 1 else ' width="1"'
            rects.append(f'<rect x="{x}" y="{y}"{w_attr} height="1" fill="{col}"/>')
            x += run_len

    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" '
        f'shape-rendering="crispEdges">'
        + "".join(rects)
        + "</svg>"
    )


# Lưu cache tĩnh toàn bộ SVGs và Base64 Data URIs
SVGS_RAW: Dict[str, str] = {name: _matrix_to_optimized_svg(m) for name, m in MATRICES.items()}
SVGS_B64: Dict[str, str] = {
    name: base64.b64encode(svg.encode("utf-8")).decode("ascii") for name, svg in SVGS_RAW.items()
}
DATA_URIS: Dict[str, str] = {
    name: f"data:image/svg+xml;base64,{b64}" for name, b64 in SVGS_B64.items()
}


def get_svg(name: str, size: int = 24, extra_class: str = "", title: str = "") -> str:
    """Trả về chuỗi SVG hiển thị pixel sắc nét với kích thước mong muốn."""
    key = name.lower()
    raw = SVGS_RAW.get(key)
    if not raw:
        # Fallback nếu không có icon
        return ""
    cls = f"px-icon px-icon-{key} {extra_class}".strip()
    title_el = f"<title>{title}</title>" if title else ""
    return raw.replace(
        '<svg ',
        f'<svg width="{size}" height="{size}" class="{cls}" aria-hidden="true" ',
        1
    ).replace('>', f'>{title_el}', 1)


def get_data_uri(name: str) -> str:
    """Trả về Data URI base64 dùng trực tiếp cho CSS background-image hoặc <img src="...">."""
    return DATA_URIS.get(name.lower(), "")


def get_css_sidebar_overrides() -> str:
    """Tạo CSS ghi đè icon mặc định của Streamlit trên Sidebar Nav bằng Pixel Icons chuẩn xác."""
    # Mapping giữa URL path và icon key
    nav_map = {
        "dashboard": "dashboard",
        "khop-hoa-don-ft": "khop_hoadon_ft",
        "tra-cuu-chung-tu": "search",
        "sync-bank": "bank",
        "doi-chieu": "doichieu",
        "kiem-tra-po": "kiemtrapo",
        "tach-phieu-bao-no": "tachdmh",
        "shinhan-misa": "shinhan_misa",
    }
    rules = []
    # Style chuẩn cho icon trong sidebar nav link
    rules.append("""
/* PIXEL ART NAVIGATION ICONS */
[data-testid="stSidebar"] [data-testid="stPageLink-NavLink"] > :first-child:not(:last-child) {
  font-size: 0 !important;
  color: transparent !important;
  width: 20px !important;
  height: 20px !important;
  min-width: 20px !important;
  min-height: 20px !important;
  display: inline-block !important;
  background-size: contain !important;
  background-repeat: no-repeat !important;
  background-position: center !important;
  image-rendering: pixelated !important;
  image-rendering: crisp-edges !important;
  margin-right: 8px !important;
  vertical-align: middle !important;
  filter: drop-shadow(0 2px 4px rgba(0,0,0,0.4));
  transition: transform 0.2s cubic-bezier(.2,.7,.2,1), filter 0.2s cubic-bezier(.2,.7,.2,1) !important;
}
[data-testid="stSidebar"] [data-testid="stPageLink-NavLink"]:hover > :first-child:not(:last-child) {
  transform: scale(1.15) !important;
  filter: drop-shadow(0 0 8px rgba(255, 90, 31, 0.6)) !important;
}
""")
    for path, icon_key in nav_map.items():
        uri = DATA_URIS.get(icon_key, "")
        if uri:
            rules.append(f"""
[data-testid="stSidebar"] [data-testid="stPageLink-NavLink"][href*="{path}"] > :first-child:not(:last-child) {{
  background-image: url("{uri}") !important;
}}""")
    return "\n".join(rules)
