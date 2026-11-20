# -*- coding: utf-8 -*-
import datetime as dt
import os
import re
from pathlib import Path

import pandas as pd
import streamlit as st

from core import hr_appraisal, odoo_conn, pixel_icons, runner, secrets_store, theme, timesheet_kpi

# -----------------------------------------------------------------------------
# TIÊU ĐỀ & BỘ LỌC NGÀY
# -----------------------------------------------------------------------------
c_head, c_date = st.columns([3, 1.4])
with c_head:
    theme.page_header(
        "Tổng quan",
        "Theo dõi thanh toán hằng ngày, chốt KPI và đánh giá nhân sự tháng.",
    )
with c_date:
    selected_date = st.date_input("Ngày làm việc", value=dt.date.today(), key="home_date")

cfg = odoo_conn.current()
summary = timesheet_kpi.get_daily_pbn_summary(selected_date)

# -----------------------------------------------------------------------------
# TRA CỨU DỮ LIỆU TỰ ĐỘNG (THƯ MỤC + ODOO)
# -----------------------------------------------------------------------------
@st.cache_data(ttl=180, show_spinner=False)
def load_po_details(url: str, db: str, user: str, key: str, insecure: bool, codes_tuple: tuple, date_str: str):
    temp_cfg = runner.OdooCfg(url, db, user, key, insecure)
    sum_data = timesheet_kpi.get_daily_pbn_summary(dt.date.fromisoformat(date_str))
    return timesheet_kpi.fetch_odoo_po_details(temp_cfg, list(codes_tuple), sum_data.get("code_metadata"))


@st.cache_data(ttl=60, show_spinner=False)
def load_existing_sheet(url: str, db: str, user: str, key: str, insecure: bool, date_str: str):
    temp_cfg = runner.OdooCfg(url, db, user, key, insecure)
    return timesheet_kpi.get_existing_sheet(temp_cfg, dt.date.fromisoformat(date_str))


po_info = {
    "total_amount": summary.get("total_payment_amount", 0.0),
    "urgent_pos": [],
    "urgent_count": 0,
    "found_count": 0,
    "pos": [],
    "entity_counts": summary.get("entity_counts", {"BLIEN": 0, "ADG": 0, "HTECH": 0}),
    "entity_amounts": summary.get("entity_payment_amounts", {"BLIEN": 0.0, "ADG": 0.0, "HTECH": 0.0}),
}
if cfg.complete and summary["unique_codes"]:
    po_info = load_po_details(
        cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure,
        tuple(summary["unique_codes"]), selected_date.isoformat(),
    )

existing_sheet = None
if cfg.complete:
    existing_sheet = load_existing_sheet(
        cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure, selected_date.isoformat(),
    )

# -----------------------------------------------------------------------------
# BANNER TRẠNG THÁI
# -----------------------------------------------------------------------------
if existing_sheet:
    approver = ""
    if isinstance(existing_sheet.get("approver_id"), (list, tuple)):
        approver = existing_sheet["approver_id"][1]
    st.markdown(
        theme.banner_html(
            "ok",
            f"Đã gửi Báo cáo công việc ngày {selected_date.strftime('%d/%m/%Y')} (Tổng giờ: {existing_sheet.get('total_hours', 0):.1f}h)",
            f"Trạng thái: <b>{existing_sheet.get('state', '').upper()} (Chờ duyệt)</b>. Người duyệt: <b>{approver}</b>. Bạn vẫn có thể cập nhật lại bên dưới nếu cần.",
            celebrate=False,
        ),
        unsafe_allow_html=True,
    )
elif summary["total_dmh_count"] > 0:
    st.markdown(
        theme.banner_html(
            "note",
            f"Chưa chốt KPI ngày {selected_date.strftime('%d/%m/%Y')}",
            f"Hệ thống tự động phát hiện <b>{summary['total_dmh_count']} đơn DMH</b> trong thư mục phiếu báo nợ <code>{summary['folder_name']}</code>. Kiểm tra và bấm <b>Chốt KPI</b> để gửi báo cáo.",
        ),
        unsafe_allow_html=True,
    )
else:
    st.markdown(
        theme.banner_html(
            "calm",
            f"Ngày làm việc: {selected_date.strftime('%d/%m/%Y')}",
            f"Chưa tìm thấy thư mục phiếu báo nợ <code>{summary['folder_name']}</code>. Bạn có thể chọn ngày khác hoặc tự nhập số lượng thủ công để chốt KPI.",
        ),
        unsafe_allow_html=True,
    )

# -----------------------------------------------------------------------------
# CARDS THỐNG KÊ TRỰC QUAN
# -----------------------------------------------------------------------------
total_dmh = summary["total_dmh_count"]
amt = summary.get("total_payment_amount", 0.0) or po_info.get("total_amount", 0.0)
if amt >= 1e9:
    amt_str = f"{amt / 1e9:,.2f} tỷ đ"
elif amt > 0:
    amt_str = f"{amt / 1e6:,.1f} tr đ"
else:
    amt_str = "0 đ"

acc_p = summary.get("account_payment_amounts", {})
tk030_val = acc_p.get("030-MSB", 0.0)
htech_val = acc_p.get("HTECH-TCB", 0.0)
mb_val = acc_p.get("MBBANK", 0.0)
adg_val = acc_p.get("ADG-TCB", 0.0)

sub_parts = []
if tk030_val > 0:
    sub_parts.append(f"TK 030: {tk030_val / 1e6:,.1f} tr")
if htech_val > 0:
    sub_parts.append(f"HTECH: {htech_val / 1e6:,.1f} tr")
if mb_val > 0:
    sub_parts.append(f"MB: {mb_val / 1e6:,.1f} tr")
if adg_val > 0:
    sub_parts.append(f"ADG: {adg_val / 1e6:,.1f} tr")

card_amt_sub = " • ".join(sub_parts) if sub_parts else (
    f"Khớp {po_info['found_count']}/{len(summary['unique_codes'])} PO trên Odoo" if total_dmh else "Chưa có phát sinh"
)

urgent_cnt = po_info["urgent_count"]
card_urgent_sub = f"Mã: {', '.join(po_info['urgent_pos'][:3])}" if urgent_cnt else "Không có đơn gấp"

# -----------------------------------------------------------------------------
# THỐNG KÊ LỊCH SỬ TOÀN BỘ CÁC NGÀY (TỰ ĐỘNG CẬP NHẬT MỖI NGÀY)
# -----------------------------------------------------------------------------
pbn_dir = timesheet_kpi.DEFAULT_FOLDER
existing_folders = ()
if pbn_dir.exists() and pbn_dir.is_dir():
    try:
        existing_folders = tuple(sorted([f for f in os.listdir(pbn_dir) if re.match(r"^\d{2}\.\d{2}\.\d{2}$", f)]))
    except Exception:
        existing_folders = ()

@st.cache_data(ttl=300, show_spinner=False)
def load_historical_stats(url: str, db: str, user: str, key: str, insecure: bool, folders_tuple: tuple):
    temp_cfg = runner.OdooCfg(url, db, user, key, insecure)
    return timesheet_kpi.get_all_time_averages(temp_cfg)

all_stats = load_historical_stats(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure, existing_folders)

unc_dmh = ""
unc_amt = ""
if all_stats.get("total_days", 0) > 0:
    avg_s = all_stats.get("avg_morning_per_day", 0.0)
    avg_c = all_stats.get("avg_afternoon_per_day", 0.0)
    unc_dmh = f"<span>Toàn bộ {all_stats['total_days']} ngày:</span> <b>TB ~{all_stats['avg_dmh_per_day']:.0f} đơn/ngày ({pixel_icons.get_svg('sun', 13)} ~{avg_s:.0f} • {pixel_icons.get_svg('moon', 13)} ~{avg_c:.0f})</b>"
    avg_m = all_stats['avg_amount_per_day']
    if avg_m >= 1e9:
        avg_str = f"~{avg_m / 1e9:,.2f} tỷ/ngày"
    else:
        avg_str = f"~{avg_m / 1e6:,.0f} tr/ngày"
    unc_amt = f"<span>Toàn bộ {all_stats['total_days']} ngày:</span> <b>TB {avg_str}</b>"

card_sub_dmh = (
    f"{pixel_icons.get_svg('sun', 14)} Sáng: {summary.get('morning_count', 0)} • {pixel_icons.get_svg('moon', 14)} Chiều: {summary.get('afternoon_count', 0)}"
    if total_dmh > 0
    else "Chưa có phát sinh"
)

cards = [
    theme.rich_metric_html(
        f"{total_dmh}",
        "ĐMH đã thanh toán",
        card_sub_dmh,
        badge=f"Thư mục {summary['folder_name']}",
        tone="ok" if total_dmh else "calm",
        unc_range=unc_dmh,
        i=0,
    ),
    theme.rich_metric_html(
        amt_str,
        "Tổng Tiền Thanh Toán",
        card_amt_sub,
        badge="Thực chi phiếu báo nợ",
        tone="calm" if amt else "",
        unc_range=unc_amt,
        i=1,
    ),
    theme.rich_metric_html(
        f"{urgent_cnt}",
        "Đơn Hàng Gấp",
        card_urgent_sub,
        badge="Tự động nhận diện",
        tone="look" if urgent_cnt else "",
        i=2,
    ),
    theme.rich_metric_html(
        f"{existing_sheet.get('total_hours', 8.8):.1f}h" if existing_sheet else "8.8h",
        "Giờ Công Báo Cáo",
        "Đã gửi lên Odoo" if existing_sheet else "Dự kiến chốt hôm nay",
        badge="Chờ duyệt" if existing_sheet else "Chưa chốt",
        tone="ok" if existing_sheet else "note",
        i=3,
    ),
]
st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)

# -----------------------------------------------------------------------------
# PHÂN LOẠI PHÁP NHÂN THANH TOÁN (BÁCH LIÊN, ANH ĐỨC GLASS, HTECH)
# -----------------------------------------------------------------------------
if total_dmh > 0:
    ent_counts = summary.get("entity_counts", {"BLIEN": 0, "ADG": 0, "HTECH": 0})
    ent_amounts = summary.get("entity_payment_amounts", {}) or po_info.get("entity_amounts", {})

    def fmt_ent_amount(val: float) -> str:
        if val >= 1e9:
            return f"{val / 1e9:,.2f} tỷ đ"
        elif val > 0:
            return f"{val / 1e6:,.1f} tr đ"
        return "0 đ"

    entities_data = [
        {
            "key": "blien",
            "title": "Bách Liên (VietMRO)",
            "count": ent_counts.get("BLIEN", 0),
            "amount_str": fmt_ent_amount(ent_amounts.get("BLIEN", 0.0)),
            "icon": "🏢",
        },
        {
            "key": "adg",
            "title": "Anh Đức Glass (ADG)",
            "count": ent_counts.get("ADG", 0),
            "amount_str": fmt_ent_amount(ent_amounts.get("ADG", 0.0)),
            "icon": "💎",
        },
        {
            "key": "htech",
            "title": "HTECH",
            "count": ent_counts.get("HTECH", 0),
            "amount_str": fmt_ent_amount(ent_amounts.get("HTECH", 0.0)),
            "icon": "⚡",
        },
    ]
    st.markdown(theme.entity_strip_html(entities_data), unsafe_allow_html=True)

if summary["total_dmh_count"] > 0:
    with st.expander(f"📋 Xem danh sách {summary['total_dmh_count']} đơn DMH đã thanh toán ({summary['folder_name']})", expanded=False):
        if po_info.get("pos"):
            df_rows = []
            for p in po_info["pos"]:
                note = (p.get("notes") or "").strip()
                is_gap = p.get("is_gap", False)
                partner = p.get("partner_name", "") or (p.get("partner_id", ["", ""])[1] if isinstance(p.get("partner_id"), (list, tuple)) else "")
                df_rows.append({
                    "Mã DMH": p.get("code", p.get("name", "").replace("DMH", "")),
                    "Pháp nhân": p.get("entity_label", "Bách Liên"),
                    "TK Trích nợ": p.get("account_name", "TK 030 (MSB)"),
                    "Buổi": "Sáng" if "sáng" in str(p.get("session_label", "")).lower() else "Chiều",
                    "Nhà cung cấp": partner,
                    "Số tiền TT (VND)": f"{p.get('payment_amount', 0):,.0f}",
                    "Loại": "GẤP" if is_gap else "Thường",
                    "Ghi chú": note[:80] + ("..." if len(note) > 80 else ""),
                })
            df = pd.DataFrame(df_rows)
            st.markdown(theme.render_visual_table(df), unsafe_allow_html=True)
        else:
            st.caption(f"Danh sách mã DMH trong ngày: {', '.join(summary['unique_codes'])}")

st.write("")

# -----------------------------------------------------------------------------
# PHẦN CHỐT KPI VÀ GỬI BÁO CÁO ODOO
# -----------------------------------------------------------------------------
with st.expander("⚡ Chốt KPI & Gửi Báo Cáo Công Việc Lên Odoo", expanded=not bool(existing_sheet)):
    st.markdown("Kiểm tra và tùy chỉnh các đầu việc bên dưới. Khi bấm **Gửi báo cáo**, hệ thống sẽ tự động tạo bảng chấm công ngày (`hr.timesheet.sheet`) và chuyển sang trạng thái **Chờ duyệt** trên Odoo.")

    if not cfg.complete:
        st.warning("⚠️ Chưa có thông tin kết nối Odoo. Vui lòng điền Email và API Key ở thanh bên trái trước khi chốt KPI.")

    date_key = selected_date.strftime("%Y%m%d")

    # Đọc các dòng đã gửi nếu ngày này đã có sheet trên Odoo
    lines_by_task = {}
    if existing_sheet and existing_sheet.get("lines"):
        for l in existing_sheet["lines"]:
            tid = l.get("task_id")
            if isinstance(tid, (list, tuple)) and tid:
                lines_by_task[tid[0]] = l
            elif isinstance(tid, int):
                lines_by_task[tid] = l

    # 1. Gửi UNC trả đơn mua cho pur (PT22011)
    line_dmh = lines_by_task.get(timesheet_kpi.TASK_DMH)
    init_use_dmh = True if (line_dmh or total_dmh > 0) else False
    init_hours_dmh = float(line_dmh.get("unit_amount", 8.0)) if line_dmh else 8.0
    if line_dmh:
        init_desc_dmh = str(line_dmh.get("name") or "")
    else:
        desc_parts = [f"Tổng đơn: {total_dmh}"]
        if summary.get("morning_count") or summary.get("afternoon_count"):
            desc_parts.append(f"Sáng: {summary.get('morning_count', 0)}, Chiều: {summary.get('afternoon_count', 0)}")

        ent_c = summary.get("entity_counts", {})
        other_ents = []
        if ent_c.get("ADG"):
            other_ents.append(f"ADG: {ent_c['ADG']}")
        if ent_c.get("HTECH"):
            other_ents.append(f"HTECH: {ent_c['HTECH']}")
        if other_ents:
            desc_parts.append(", ".join(other_ents))

        init_desc_dmh = " (".join([desc_parts[0], " - ".join(desc_parts[1:])]) + ")" if len(desc_parts) > 1 else desc_parts[0]

    # 2. Đơn hàng gấp (PT22044)
    line_gap = lines_by_task.get(timesheet_kpi.TASK_GAP)
    init_use_gap = True if (line_gap or urgent_cnt > 0) else False
    init_hours_gap = float(line_gap.get("unit_amount", 0.5)) if line_gap else (0.5 if urgent_cnt > 0 else 0.0)
    if line_gap:
        init_desc_gap = str(line_gap.get("name") or "")
    else:
        init_desc_gap = f"Tổng đơn gấp: {urgent_cnt}" + (f" ({', '.join(po_info['urgent_pos'][:5])})" if urgent_cnt else "")

    # 3. Chốt khớp số dư (PT22015)
    line_khop = lines_by_task.get(timesheet_kpi.TASK_KHOP)
    init_use_khop = True if line_khop else True
    init_hours_khop = float(line_khop.get("unit_amount", 0.3)) if line_khop else 0.3
    init_desc_khop = str(line_khop.get("name") or "") if line_khop else "Chốt khớp số dư giữa MISA và ngân hàng hàng ngày"

    # 4. Công việc khác (PT22013)
    line_other = lines_by_task.get(timesheet_kpi.TASK_OTHER)
    init_use_other = True if line_other else False
    init_hours_other = float(line_other.get("unit_amount", 0.5)) if line_other else 0.5
    init_desc_other = str(line_other.get("name") or "") if line_other else "Đồng bộ giao dịch ngân hàng, cập nhật số dư NH hàng ngày"

    with st.form(f"kpi_submit_form_{date_key}", border=False):
        # 1. Gửi UNC trả đơn mua cho pur
        c_chk1, c_h1, c_desc1 = st.columns([0.4, 1.2, 4.4])
        use_dmh = c_chk1.checkbox("D1", value=init_use_dmh, label_visibility="collapsed", key=f"kpi_use_dmh_{date_key}")
        hours_dmh = c_h1.number_input("Số giờ (UNC)", min_value=0.0, max_value=24.0, value=init_hours_dmh, step=0.5, key=f"kpi_h_dmh_{date_key}")
        desc_dmh = c_desc1.text_input("Mô tả: [PT22011] Gửi UNC, trả đơn mua cho pur", value=init_desc_dmh, key=f"kpi_desc_dmh_{date_key}")

        # 2. Đơn hàng gấp
        c_chk2, c_h2, c_desc2 = st.columns([0.4, 1.2, 4.4])
        use_gap = c_chk2.checkbox("D2", value=init_use_gap, label_visibility="collapsed", key=f"kpi_use_gap_{date_key}")
        hours_gap = c_h2.number_input("Số giờ (Gấp)", min_value=0.0, max_value=24.0, value=init_hours_gap, step=0.1, key=f"kpi_h_gap_{date_key}")
        desc_gap = c_desc2.text_input("Mô tả: [PT22044] Thanh toán đơn hàng gấp", value=init_desc_gap, key=f"kpi_desc_gap_{date_key}")

        # 3. Chốt khớp số dư MISA & Ngân hàng
        c_chk3, c_h3, c_desc3 = st.columns([0.4, 1.2, 4.4])
        use_khop = c_chk3.checkbox("D3", value=init_use_khop, label_visibility="collapsed", key=f"kpi_use_khop_{date_key}")
        hours_khop = c_h3.number_input("Số giờ (Khớp)", min_value=0.0, max_value=24.0, value=init_hours_khop, step=0.1, key=f"kpi_h_khop_{date_key}")
        desc_khop = c_desc3.text_input("Mô tả: [PT22015] Chốt khớp số dư giữa misa và ngân hàng/quỹ hàng ngày",
                                       value=init_desc_khop, key=f"kpi_desc_khop_{date_key}")

        # 4. Công việc khác
        c_chk4, c_h4, c_desc4 = st.columns([0.4, 1.2, 4.4])
        use_other = c_chk4.checkbox("D4", value=init_use_other, label_visibility="collapsed", key=f"kpi_use_other_{date_key}")
        hours_other = c_h4.number_input("Số giờ (Khác)", min_value=0.0, max_value=24.0, value=init_hours_other, step=0.1, key=f"kpi_h_other_{date_key}")
        desc_other = c_desc4.text_input("Mô tả: [PT22013] Các công việc khác",
                                        value=init_desc_other, key=f"kpi_desc_other_{date_key}")

        # Tính tổng giờ
        cur_total = (hours_dmh if use_dmh else 0) + (hours_gap if use_gap else 0) + (hours_khop if use_khop else 0) + (hours_other if use_other else 0)
        st.caption(f"Tổng giờ báo cáo dự kiến: **{cur_total:.1f} giờ**")

        btn_submit = st.form_submit_button("🚀 Chốt KPI & Gửi báo cáo lên Odoo", type="primary", disabled=not cfg.complete)

    if btn_submit:
        tasks_to_send = []
        if use_dmh and hours_dmh > 0:
            tasks_to_send.append({"task_id": timesheet_kpi.TASK_DMH, "hours": hours_dmh, "description": desc_dmh})
        if use_gap and hours_gap > 0:
            tasks_to_send.append({"task_id": timesheet_kpi.TASK_GAP, "hours": hours_gap, "description": desc_gap})
        if use_khop and hours_khop > 0:
            tasks_to_send.append({"task_id": timesheet_kpi.TASK_KHOP, "hours": hours_khop, "description": desc_khop})
        if use_other and hours_other > 0:
            tasks_to_send.append({"task_id": timesheet_kpi.TASK_OTHER, "hours": hours_other, "description": desc_other})

        if not tasks_to_send:
            st.error("Vui lòng tích chọn ít nhất 1 đầu việc có số giờ lớn hơn 0.")
        else:
            with st.spinner("Đang gửi báo cáo giờ công lên Odoo..."):
                ok, msg = timesheet_kpi.submit_timesheet(cfg, selected_date, tasks_to_send)
            if ok:
                load_existing_sheet.clear()
                st.success(msg)
                st.balloons()
                st.rerun()
            else:
                st.error(msg)

st.write("")

# -----------------------------------------------------------------------------
# ĐÁNH GIÁ & BÁO CÁO KPI THÁNG (HR APPRAISAL - ODOO MẪU SỐ 97)
# -----------------------------------------------------------------------------
st.markdown("---")
st.markdown("## 📋 Đánh giá & Báo cáo KPI tháng (HR Appraisal)")
st.caption(
    "Tự động hóa lập bản tự đánh giá nhân sự tháng theo **Mẫu số 97 (Phòng Kế Toán - Thanh toán)**. "
    "Tích hợp AI Gemini phân tích số liệu công việc thực tế, soạn sẵn câu trả lời và đồng bộ 1-click lên Odoo."
)

today = dt.date.today()
# Mặc định: Nếu đầu tháng (ngày <= 10) thì chọn tháng trước, ngược lại chọn tháng hiện tại
if today.day <= 10:
    default_eval_month = 12 if today.month == 1 else today.month - 1
    default_eval_year = today.year - 1 if today.month == 1 else today.year
else:
    default_eval_month = today.month
    default_eval_year = today.year

c_m_sel1, c_m_sel2, c_m_btn = st.columns([1.5, 1.2, 3])
with c_m_sel1:
    eval_month = st.selectbox(
        "Tháng đánh giá",
        options=list(range(1, 13)),
        index=default_eval_month - 1,
        format_func=lambda m: f"Tháng {m:02d}",
        key="appraisal_sel_month",
    )
with c_m_sel2:
    eval_year = st.selectbox(
        "Năm",
        options=[today.year - 1, today.year, today.year + 1],
        index=1,
        key="appraisal_sel_year",
    )

eval_key = f"{eval_year}_{eval_month:02d}"

# Tìm bản ghi appraisal trên Odoo
existing_app = None
if cfg.complete:
    existing_app = hr_appraisal.find_monthly_appraisal(cfg, eval_year, eval_month)

if existing_app:
    app_state = existing_app.get("state", "").upper()
    app_published = existing_app.get("employee_feedback_published", False)
    st.markdown(
        theme.banner_html(
            "ok" if app_published else "note",
            f"Đã có phiếu đánh giá tháng {eval_month:02d}/{eval_year} trên Odoo: {existing_app.get('name') or '#' + str(existing_app['id'])}",
            f"Trạng thái: <b>{app_state}</b> • Phản hồi nhân viên: <b>{'ĐÃ ĐĂNG' if app_published else 'BẢN NHÁP'}</b>. "
            f"<a href='{cfg.url.rstrip('/')}/web#id={existing_app['id']}&model=hr.appraisal&view_type=form' target='_blank' style='color:#FF5A1F; font-weight:600;'>🔗 Mở xem trực tiếp trên Odoo</a>",
        ),
        unsafe_allow_html=True,
    )
else:
    st.markdown(
        theme.banner_html(
            "calm",
            f"Chưa có phiếu đánh giá tháng {eval_month:02d}/{eval_year} trên Odoo",
            f"Hệ thống đã tự động quét số liệu thực tế tháng {eval_month:02d}/{eval_year} và soạn sẵn bản nháp. "
            f"Bạn hãy kiểm tra các câu trả lời bên dưới và bấm <b>Tạo / Cập nhật đánh giá lên Odoo</b> để khởi tạo phiếu mới.",
        ),
        unsafe_allow_html=True,
    )

# Lấy metrics tháng
month_metrics = hr_appraisal.get_monthly_metrics(eval_year, eval_month, cfg)

# Metric cards tháng
m_days = month_metrics.get("working_days", 0)
m_dmh = month_metrics.get("total_dmh_count", 0)
m_amt = month_metrics.get("total_payment_amount", 0.0)
m_amt_str = f"{m_amt / 1e9:.2f} tỷ đ" if m_amt >= 1e9 else f"{m_amt:,.0f} đ"
m_ts = month_metrics.get("timesheet_hours", 0.0)

m_cards = [
    theme.rich_metric_html(
        f"{m_days} ngày",
        "Ngày Công Làm Việc",
        f"Tháng {eval_month:02d}/{eval_year}",
        badge="Thư mục PBN",
        tone="ok" if m_days else "calm",
        i=0,
    ),
    theme.rich_metric_html(
        f"{m_dmh:,}",
        "PO Đã Thanh Toán",
        f"TB ~{month_metrics.get('avg_dmh_per_day', 0):.0f} đơn/ngày ({month_metrics.get('unique_codes_count', 0):,} mã DMH)",
        badge="Thực chi cả tháng",
        tone="ok" if m_dmh else "calm",
        i=1,
    ),
    theme.rich_metric_html(
        m_amt_str,
        "Tổng Tiền Chi Tháng",
        f"Đơn gấp: {month_metrics.get('urgent_count', 0)} đơn",
        badge="Phiếu báo nợ",
        tone="calm" if m_amt else "",
        i=2,
    ),
    theme.rich_metric_html(
        f"{m_ts:.1f}h",
        "Giờ Công Odoo",
        f"Khớp {month_metrics.get('ft_invoices_matched', 0)} HĐ MSB",
        badge="Dự án PJ2728",
        tone="ok" if m_ts else "note",
        i=3,
    ),
]
st.markdown(f'<div class="metrics">{"".join(m_cards)}</div>', unsafe_allow_html=True)

with c_m_btn:
    st.write("")
    c_b1, c_b2 = st.columns([1.8, 1.2])
    with c_b1:
        btn_ai_gen = st.button("⚡ AI Gemini Phân tích & Soạn nháp", type="secondary", key="btn_ai_appraisal")
    with c_b2:
        if existing_app and existing_app.get("employee_feedback"):
            if st.button("🔄 Nạp từ Odoo", key=f"btn_reload_odoo_{eval_key}", help="Nạp lại nội dung đánh giá đã lưu trên Odoo"):
                extracted_ans = hr_appraisal.extract_answers_from_feedback_html(existing_app["employee_feedback"])
                if extracted_ans:
                    set_form_answers(eval_key, extracted_ans)
                    st.toast("Đã nạp lại nội dung từ Odoo!", icon="🔄")
                    st.rerun()


# Helper đồng bộ state giữa model dữ liệu và widget Streamlit
def set_form_answers(e_key: str, answers: dict):
    st.session_state[f"appraisal_answers_{e_key}"] = dict(answers)
    key_map = {
        "q1_cong_viec": f"edit_q1_{e_key}",
        "q2_kiem_tra_ct": f"edit_q2_{e_key}",
        "q3_bao_cao_dinh_ky": f"edit_q3_{e_key}",
        "q4_luu_tru": f"edit_q4_{e_key}",
        "q5_y_kien_cai_tien": f"edit_q5_{e_key}",
        "q6_muc_tieu": f"edit_q6_{e_key}",
        "q7_van_hoa_hanh_vi": f"edit_q7_{e_key}",
        "q8_van_hoa_moi_truong": f"edit_q8_{e_key}",
        "q9_binh_chon_dong_nghiep": f"edit_q9_{e_key}",
        "q10_gop_y_dong_nghiep": f"edit_q10_{e_key}",
    }
    for ans_k, widget_k in key_map.items():
        val = answers.get(ans_k)
        if val is None:
            if "q7" in ans_k:
                val = answers.get("q7_van_hoa_hanhvi", "")
            elif "q8" in ans_k:
                val = answers.get("q8_van_hoa_moitruong", "")
            else:
                val = ""
        st.session_state[widget_k] = val


def set_single_answer(e_key: str, q_key: str, widget_k: str, val: str):
    ss_k = f"appraisal_answers_{e_key}"
    if ss_k in st.session_state:
        st.session_state[ss_k][q_key] = val
    st.session_state[widget_k] = val


# Khởi tạo bản nháp nếu chưa có (ưu tiên nạp từ Odoo nếu đã có trên hệ thống)
ss_answers_key = f"appraisal_answers_{eval_key}"
if ss_answers_key not in st.session_state:
    loaded_from_odoo = False
    if existing_app and existing_app.get("employee_feedback"):
        extracted_ans = hr_appraisal.extract_answers_from_feedback_html(existing_app["employee_feedback"])
        if extracted_ans and len(extracted_ans) >= 3:
            set_form_answers(eval_key, extracted_ans)
            loaded_from_odoo = True
    if not loaded_from_odoo:
        init_ans = hr_appraisal._smart_fallback_answers(month_metrics, "", "Hoàng Linh Chi", "Kế toán thanh toán", "Hỗ trợ onboarding công việc kế toán thanh toán", "⭐⭐⭐⭐⭐", "")
        set_form_answers(eval_key, init_ans)

# Đảm bảo các widget edit_q... luôn có giá trị từ session state
curr_ans = st.session_state[ss_answers_key]
key_map = {
    "q1_cong_viec": f"edit_q1_{eval_key}",
    "q2_kiem_tra_ct": f"edit_q2_{eval_key}",
    "q3_bao_cao_dinh_ky": f"edit_q3_{eval_key}",
    "q4_luu_tru": f"edit_q4_{eval_key}",
    "q5_y_kien_cai_tien": f"edit_q5_{eval_key}",
    "q6_muc_tieu": f"edit_q6_{eval_key}",
    "q7_van_hoa_hanh_vi": f"edit_q7_{eval_key}",
    "q8_van_hoa_moi_truong": f"edit_q8_{eval_key}",
    "q9_binh_chon_dong_nghiep": f"edit_q9_{eval_key}",
    "q10_gop_y_dong_nghiep": f"edit_q10_{eval_key}",
}
for ans_k, widget_k in key_map.items():
    if widget_k not in st.session_state:
        st.session_state[widget_k] = curr_ans.get(ans_k, "")

if btn_ai_gen:
    with st.spinner("AI Gemini đang phân tích số liệu công việc và soạn thảo bản tự đánh giá..."):
        ans = hr_appraisal.generate_appraisal_answers(
            month_metrics,
            custom_notes=st.session_state.get(f"ai_custom_notes_{eval_key}", ""),
            colleague_vote=st.session_state.get(f"ai_col_vote_{eval_key}", "Hoàng Linh Chi"),
            colleague_dept=st.session_state.get(f"ai_col_dept_{eval_key}", "Kế toán thanh toán"),
            colleague_reason=st.session_state.get(f"ai_col_reason_{eval_key}", "Hỗ trợ onboarding công việc kế toán thanh toán"),
            stars=st.session_state.get(f"ai_stars_{eval_key}", "⭐⭐⭐⭐⭐"),
            feedback_colleague=st.session_state.get(f"ai_col_fb_{eval_key}", ""),
        )
        set_form_answers(eval_key, ans)
        st.toast("AI Gemini đã hoàn tất soạn thảo bản nháp!", icon="⚡")
        st.rerun()

current_ans = st.session_state[ss_answers_key]

# Form chỉnh sửa & xem trước bản đánh giá
tab_p1, tab_p2, tab_p3, tab_opt = st.tabs([
    "💼 Phần 1: Công việc (6 câu)",
    "🌱 Phần 2: Văn hóa (2 câu)",
    "🤝 Phần 3: Bình chọn đồng nghiệp",
    "⚙️ Tùy chọn & AI Key",
])

with tab_p1:
    c_sec1_in, c_sec1_btn = st.columns([3.5, 1.5])
    with c_sec1_in:
        sec1_req = st.text_input(
            "Yêu cầu cho AI khi soạn lại Phần 1 (tùy chọn)",
            placeholder="Ví dụ: Rút gọn các câu trả lời; Nhấn mạnh công nghệ & tự động hóa...",
            key=f"sec1_req_{eval_key}",
        )
    with c_sec1_btn:
        st.write("")
        if st.button("⚡ AI Soạn lại Phần 1", key=f"btn_refine_sec1_{eval_key}"):
            with st.spinner("AI Gemini đang soạn lại toàn bộ Phần 1..."):
                new_ans = hr_appraisal.refine_section(1, st.session_state[ss_answers_key], sec1_req, month_metrics)
                set_form_answers(eval_key, new_ans)
                st.toast("Đã cập nhật toàn bộ Phần 1!", icon="✨")
                st.rerun()

    st.markdown("---")
    st.markdown(hr_appraisal.render_question_box_html("q1"), unsafe_allow_html=True)
    ans_q1 = st.text_area(
        "📝 Câu trả lời của bạn cho Câu 1:",
        height=140,
        key=f"edit_q1_{eval_key}",
    )
    with st.expander("✨ Yêu cầu AI viết lại riêng mục 1", expanded=False):
        c1_in, c1_btn = st.columns([3.5, 1.2])
        with c1_in:
            r1 = st.text_input("Yêu cầu sửa", placeholder="Ví dụ: Nêu rõ 1.747 PO và 11,2 tỷ tiền chi, rút ngắn còn 4 ý...", key=f"r1_{eval_key}", label_visibility="collapsed")
        with c1_btn:
            if st.button("Viết lại", key=f"btn_r1_{eval_key}"):
                with st.spinner("AI đang viết lại mục 1..."):
                    new_q1 = hr_appraisal.refine_single_question("q1_cong_viec", ans_q1, r1, month_metrics)
                    set_single_answer(eval_key, "q1_cong_viec", f"edit_q1_{eval_key}", new_q1)
                    st.toast("Đã cập nhật Câu 1!", icon="✨")
                    st.rerun()

    st.markdown(hr_appraisal.render_question_box_html("q2"), unsafe_allow_html=True)
    ans_q2 = st.text_area(
        "📝 Câu trả lời của bạn cho Câu 2:",
        height=180,
        key=f"edit_q2_{eval_key}",
    )
    with st.expander("✨ Yêu cầu AI viết lại riêng mục 2", expanded=False):
        c2_in, c2_btn = st.columns([3.5, 1.2])
        with c2_in:
            r2 = st.text_input("Yêu cầu sửa", placeholder="Ví dụ: Làm rõ cách xử lý khi dòng tiền hạn hẹp, ưu tiên đơn gấp...", key=f"r2_{eval_key}", label_visibility="collapsed")
        with c2_btn:
            if st.button("Viết lại", key=f"btn_r2_{eval_key}"):
                with st.spinner("AI đang viết lại mục 2..."):
                    new_q2 = hr_appraisal.refine_single_question("q2_kiem_tra_ct", ans_q2, r2, month_metrics)
                    set_single_answer(eval_key, "q2_kiem_tra_ct", f"edit_q2_{eval_key}", new_q2)
                    st.toast("Đã cập nhật Câu 2!", icon="✨")
                    st.rerun()

    st.markdown(hr_appraisal.render_question_box_html("q3"), unsafe_allow_html=True)
    ans_q3 = st.text_area(
        "📝 Câu trả lời của bạn cho Câu 3:",
        height=100,
        key=f"edit_q3_{eval_key}",
    )
    with st.expander("✨ Yêu cầu AI viết lại riêng mục 3", expanded=False):
        c3_in, c3_btn = st.columns([3.5, 1.2])
        with c3_in:
            r3 = st.text_input("Yêu cầu sửa", placeholder="Ví dụ: Nhấn mạnh đối chiếu số dư MISA và ngân hàng hàng ngày...", key=f"r3_{eval_key}", label_visibility="collapsed")
        with c3_btn:
            if st.button("Viết lại", key=f"btn_r3_{eval_key}"):
                with st.spinner("AI đang viết lại mục 3..."):
                    new_q3 = hr_appraisal.refine_single_question("q3_bao_cao_dinh_ky", ans_q3, r3, month_metrics)
                    set_single_answer(eval_key, "q3_bao_cao_dinh_ky", f"edit_q3_{eval_key}", new_q3)
                    st.toast("Đã cập nhật Câu 3!", icon="✨")
                    st.rerun()

    st.markdown(hr_appraisal.render_question_box_html("q4"), unsafe_allow_html=True)
    ans_q4 = st.text_area(
        "📝 Câu trả lời của bạn cho Câu 4:",
        height=90,
        key=f"edit_q4_{eval_key}",
    )
    with st.expander("✨ Yêu cầu AI viết lại riêng mục 4", expanded=False):
        c4_in, c4_btn = st.columns([3.5, 1.2])
        with c4_in:
            r4 = st.text_input("Yêu cầu sửa", placeholder=r"Ví dụ: Nêu việc lưu trữ số hóa trên thư mục D:\Phiếu Báo Nợ...", key=f"r4_{eval_key}", label_visibility="collapsed")
        with c4_btn:
            if st.button("Viết lại", key=f"btn_r4_{eval_key}"):
                with st.spinner("AI đang viết lại mục 4..."):
                    new_q4 = hr_appraisal.refine_single_question("q4_luu_tru", ans_q4, r4, month_metrics)
                    set_single_answer(eval_key, "q4_luu_tru", f"edit_q4_{eval_key}", new_q4)
                    st.toast("Đã cập nhật Câu 4!", icon="✨")
                    st.rerun()

    st.markdown(hr_appraisal.render_question_box_html("q5"), unsafe_allow_html=True)
    ans_q5 = st.text_area(
        "📝 Câu trả lời của bạn cho Câu 5:",
        height=140,
        key=f"edit_q5_{eval_key}",
    )
    with st.expander("✨ Yêu cầu AI viết lại riêng mục 5", expanded=False):
        c5_in, c5_btn = st.columns([3.5, 1.2])
        with c5_in:
            r5 = st.text_input("Yêu cầu sửa", placeholder="Ví dụ: Nêu các cải tiến tool đối chiếu Odoo-MISA, bóc tách Shinhan, khớp FT MSB...", key=f"r5_{eval_key}", label_visibility="collapsed")
        with c5_btn:
            if st.button("Viết lại", key=f"btn_r5_{eval_key}"):
                with st.spinner("AI đang viết lại mục 5..."):
                    new_q5 = hr_appraisal.refine_single_question("q5_y_kien_cai_tien", ans_q5, r5, month_metrics)
                    set_single_answer(eval_key, "q5_y_kien_cai_tien", f"edit_q5_{eval_key}", new_q5)
                    st.toast("Đã cập nhật Câu 5!", icon="✨")
                    st.rerun()

    st.markdown(hr_appraisal.render_question_box_html("q6"), unsafe_allow_html=True)
    ans_q6 = st.text_area(
        "📝 Câu trả lời của bạn cho Câu 6:",
        height=90,
        key=f"edit_q6_{eval_key}",
    )
    with st.expander("✨ Yêu cầu AI viết lại riêng mục 6", expanded=False):
        c6_in, c6_btn = st.columns([3.5, 1.2])
        with c6_in:
            r6 = st.text_input("Yêu cầu sửa", placeholder="Ví dụ: Đặt mục tiêu học hỏi thanh toán quốc tế và dòng tiền ngoại tệ...", key=f"r6_{eval_key}", label_visibility="collapsed")
        with c6_btn:
            if st.button("Viết lại", key=f"btn_r6_{eval_key}"):
                with st.spinner("AI đang viết lại mục 6..."):
                    new_q6 = hr_appraisal.refine_single_question("q6_muc_tieu", ans_q6, r6, month_metrics)
                    set_single_answer(eval_key, "q6_muc_tieu", f"edit_q6_{eval_key}", new_q6)
                    st.toast("Đã cập nhật Câu 6!", icon="✨")
                    st.rerun()

with tab_p2:
    c_sec2_in, c_sec2_btn = st.columns([3.5, 1.5])
    with c_sec2_in:
        sec2_req = st.text_input(
            "Yêu cầu cho AI khi soạn lại Phần 2 (tùy chọn)",
            placeholder="Ví dụ: Nêu tinh thần phối hợp tốt giữa team kế toán và mua hàng...",
            key=f"sec2_req_{eval_key}",
        )
    with c_sec2_btn:
        st.write("")
        if st.button("⚡ AI Soạn lại Phần 2", key=f"btn_refine_sec2_{eval_key}"):
            with st.spinner("AI Gemini đang soạn lại toàn bộ Phần 2..."):
                new_ans = hr_appraisal.refine_section(2, st.session_state[ss_answers_key], sec2_req, month_metrics)
                set_form_answers(eval_key, new_ans)
                st.toast("Đã cập nhật toàn bộ Phần 2!", icon="✨")
                st.rerun()

    st.markdown("---")
    st.markdown(hr_appraisal.render_question_box_html("q7"), unsafe_allow_html=True)
    ans_q7 = st.text_area(
        "📝 Câu trả lời của bạn cho Câu 7:",
        height=120,
        key=f"edit_q7_{eval_key}",
    )
    with st.expander("✨ Yêu cầu AI viết lại riêng câu này", expanded=False):
        c7_in, c7_btn = st.columns([3.5, 1.2])
        with c7_in:
            r7 = st.text_input("Yêu cầu sửa", placeholder="Ví dụ: Nêu mong muốn các bên phản hồi thông tin nhanh chóng hơn...", key=f"r7_{eval_key}", label_visibility="collapsed")
        with c7_btn:
            if st.button("Viết lại", key=f"btn_r7_{eval_key}"):
                with st.spinner("AI đang viết lại câu này..."):
                    new_q7 = hr_appraisal.refine_single_question("q7_van_hoa_hanh_vi", ans_q7, r7, month_metrics)
                    set_single_answer(eval_key, "q7_van_hoa_hanh_vi", f"edit_q7_{eval_key}", new_q7)
                    st.toast("Đã cập nhật Câu 7!", icon="✨")
                    st.rerun()

    st.markdown(hr_appraisal.render_question_box_html("q8"), unsafe_allow_html=True)
    ans_q8 = st.text_area(
        "📝 Câu trả lời của bạn cho Câu 8:",
        height=120,
        key=f"edit_q8_{eval_key}",
    )
    with st.expander("✨ Yêu cầu AI viết lại riêng câu này", expanded=False):
        c8_in, c8_btn = st.columns([3.5, 1.2])
        with c8_in:
            r8 = st.text_input("Yêu cầu sửa", placeholder="Ví dụ: Đề xuất mở thêm các buổi chia sẻ quy trình nội bộ giữa các phòng ban...", key=f"r8_{eval_key}", label_visibility="collapsed")
        with c8_btn:
            if st.button("Viết lại", key=f"btn_r8_{eval_key}"):
                with st.spinner("AI đang viết lại câu này..."):
                    new_q8 = hr_appraisal.refine_single_question("q8_van_hoa_moi_truong", ans_q8, r8, month_metrics)
                    set_single_answer(eval_key, "q8_van_hoa_moi_truong", f"edit_q8_{eval_key}", new_q8)
                    st.toast("Đã cập nhật Câu 8!", icon="✨")
                    st.rerun()

with tab_p3:
    c_sec3_in, c_sec3_btn = st.columns([3.5, 1.5])
    with c_sec3_in:
        sec3_req = st.text_input(
            "Yêu cầu cho AI khi soạn lại Phần 3 (tùy chọn)",
            placeholder="Ví dụ: Nhận xét khen ngợi đồng nghiệp ngắn gọn, súc tích...",
            key=f"sec3_req_{eval_key}",
        )
    with c_sec3_btn:
        st.write("")
        if st.button("⚡ AI Soạn lại Phần 3", key=f"btn_refine_sec3_{eval_key}"):
            with st.spinner("AI Gemini đang soạn lại toàn bộ Phần 3..."):
                new_ans = hr_appraisal.refine_section(3, st.session_state[ss_answers_key], sec3_req, month_metrics)
                set_form_answers(eval_key, new_ans)
                st.toast("Đã cập nhật toàn bộ Phần 3!", icon="✨")
                st.rerun()

    st.markdown("---")
    c_col1, c_col2 = st.columns(2)
    with c_col1:
        st.markdown(hr_appraisal.render_question_box_html("q9"), unsafe_allow_html=True)
        col_v = st.text_input("Họ tên đồng nghiệp", value="Hoàng Linh Chi", key=f"ai_col_vote_{eval_key}")
        col_d = st.text_input("Phòng ban", value="Kế toán thanh toán", key=f"ai_col_dept_{eval_key}")
        col_r = st.text_input("Nội dung hỗ trợ", value="Hỗ trợ onboarding công việc kế toán thanh toán", key=f"ai_col_reason_{eval_key}")
        col_s = st.selectbox("Đánh giá sao", options=["⭐⭐⭐⭐⭐", "⭐⭐⭐⭐", "⭐⭐⭐", "⭐⭐", "⭐"], index=0, key=f"ai_stars_{eval_key}")
        ans_q9 = st.text_area("📝 Nội dung hiển thị trên phiếu:", height=110, key=f"edit_q9_{eval_key}")
        with st.expander("✨ Yêu cầu AI viết lại lời nhận xét này", expanded=False):
            c9_in, c9_btn = st.columns([3.5, 1.2])
            with c9_in:
                r9 = st.text_input("Gợi ý", placeholder=f"Ví dụ: Viết lời cảm ơn và khen ngợi sự hỗ trợ của {col_v}...", key=f"r9_{eval_key}", label_visibility="collapsed")
            with c9_btn:
                if st.button("Viết lại", key=f"btn_r9_{eval_key}"):
                    with st.spinner("AI đang trau chuốt lời bình chọn..."):
                        new_q9 = hr_appraisal.refine_single_question("q9_binh_chon_dong_nghiep", ans_q9, f"{r9}. Thông tin: {col_v}, {col_d}, {col_r}, sao: {col_s}", month_metrics)
                        set_single_answer(eval_key, "q9_binh_chon_dong_nghiep", f"edit_q9_{eval_key}", new_q9)
                        st.toast("Đã cập nhật Câu 9!", icon="✨")
                        st.rerun()

    with c_col2:
        st.markdown(hr_appraisal.render_question_box_html("q10"), unsafe_allow_html=True)
        col_fb = st.text_input("Nội dung góp ý (để trống nếu không có)", value="", key=f"ai_col_fb_{eval_key}")
        ans_q10 = st.text_area("📝 Nội dung hiển thị trên phiếu:", height=110, key=f"edit_q10_{eval_key}")
        with st.expander("✨ Yêu cầu AI trau chuốt lời góp ý", expanded=False):
            c10_in, c10_btn = st.columns([3.5, 1.2])
            with c10_in:
                r10 = st.text_input("Gợi ý", placeholder="Ví dụ: Diễn đạt mang tính xây dựng, tích cực, không gay gắt...", key=f"r10_{eval_key}", label_visibility="collapsed")
            with c10_btn:
                if st.button("Viết lại", key=f"btn_r10_{eval_key}"):
                    with st.spinner("AI đang trau chuốt lời góp ý..."):
                        new_q10 = hr_appraisal.refine_single_question("q10_gop_y_dong_nghiep", ans_q10, r10, month_metrics)
                        set_single_answer(eval_key, "q10_gop_y_dong_nghiep", f"edit_q10_{eval_key}", new_q10)
                        st.toast("Đã cập nhật Câu 10!", icon="✨")
                        st.rerun()

with tab_opt:
    st.markdown("##### 💡 Ghi chú bổ sung cho AI Gemini")
    st.text_area(
        "Nhập các sự vụ đặc biệt, thành tích mới hoặc định hướng muốn AI đưa vào bản tự đánh giá:",
        value="",
        placeholder="Ví dụ: Trong tháng đã chủ động phối hợp với team mua hàng xử lý các đơn hàng gấp dự án lớn; xây dựng công cụ tự động hóa khớp FT...",
        key=f"ai_custom_notes_{eval_key}",
    )
    st.markdown("##### 🔑 Quản lý Google Gemini API Key")
    current_key = secrets_store.load_gemini_key()
    c_k1, c_k2 = st.columns([3, 1])
    with c_k1:
        new_gemini_key = st.text_input(
            "Gemini API Key (được mã hóa Windows DPAPI)",
            value=current_key,
            type="password",
            key=f"inp_gemini_key_{eval_key}",
        )
    with c_k2:
        st.write("")
        if st.button("Lưu API Key", key=f"btn_save_key_{eval_key}"):
            ok, msg = secrets_store.save_gemini_key(new_gemini_key)
            if ok:
                st.success("Đã lưu Gemini API Key an toàn!")
            else:
                st.error(msg)

# Cập nhật state answers hiện tại từ text area
updated_answers = {
    "q1_cong_viec": ans_q1,
    "q2_kiem_tra_ct": ans_q2,
    "q3_bao_cao_dinh_ky": ans_q3,
    "q4_luu_tru": ans_q4,
    "q5_y_kien_cai_tien": ans_q5,
    "q6_muc_tieu": ans_q6,
    "q7_van_hoa_hanh_vi": ans_q7,
    "q8_van_hoa_moi_truong": ans_q8,
    "q9_binh_chon_dong_nghiep": ans_q9,
    "q10_gop_y_dong_nghiep": ans_q10,
}
st.session_state[ss_answers_key] = updated_answers

# Thanh hành động lưu Odoo
c_act_chk, c_act_btn, c_act_link = st.columns([2.5, 2.5, 2.5])
with c_act_chk:
    is_publish = st.checkbox(
        "🚀 Đăng phản hồi gửi Quản lý duyệt ngay",
        value=False,
        help="Nếu tích chọn: Phiếu sẽ được chuyển sang trạng thái đã gửi phản hồi (Quản lý có thể xem ngay). Nếu không tích: Lưu dạng bản nháp để bạn vào Odoo xem lại trước.",
        key=f"chk_publish_{eval_key}",
    )

with c_act_btn:
    btn_save_odoo = st.button(
        "💾 Tạo / Cập nhật đánh giá lên Odoo",
        type="primary",
        disabled=not cfg.complete,
        key=f"btn_save_odoo_{eval_key}",
    )

if btn_save_odoo:
    with st.spinner("Đang kết nối Odoo XML-RPC và lưu bản đánh giá..."):
        ok, msg, app_id, odoo_url = hr_appraisal.sync_appraisal_to_odoo(
            cfg, eval_year, eval_month, updated_answers,
            publish=is_publish,
            existing_id=existing_app.get("id") if existing_app else None,
        )
    if ok:
        st.success(msg)
        st.balloons()
        st.markdown(f'<a href="{odoo_url}" target="_blank" style="display:inline-block; margin-top:8px; padding:8px 16px; background:#FF5A1F; color:white; border-radius:6px; font-weight:600; text-decoration:none;">🔗 Bấm vào đây để mở trực tiếp phiếu #{app_id} trên Odoo</a>', unsafe_allow_html=True)
    else:
        st.error(msg)

st.write("")

# -----------------------------------------------------------------------------
# TÌNH TRẠNG KẾT NỐI & MÁY CHỦ
# -----------------------------------------------------------------------------
st.markdown("## Tình trạng kết nối")
chip = lambda ok, yes, no: f'<span class="chip {"ok" if ok else "no"}">{yes if ok else no}</span>'
st.markdown(
    theme.html(
        '<div class="chips">'
        + chip(cfg.complete, f"Odoo: {cfg.user}", "Chưa kết nối Odoo (điền ở thanh bên)")
        + chip(summary["exists"], f"Thư mục phiếu báo nợ: {summary['folder_name']} (Có {summary['total_dmh_count']} đơn)", "Chưa có thư mục phiếu báo nợ ngày này")
        + chip(runner.TOOLS_DIR.joinpath("doi_chieu_odoo_misa.py").exists(), "Script đối chiếu sẵn sàng", "Thiếu script đối chiếu")
        + "</div>"
    ),
    unsafe_allow_html=True,
)
