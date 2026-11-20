# -*- coding: utf-8 -*-
"""Trang: Đẩy sao kê Shinhan lên MISA.

Tải sao kê Shinhan Bank (thẻ Debit VS), tự động phân loại chi phí 6422
(16-WEBSITE / 31-CPCONGTAC), tách riêng đơn mua hàng DMH (331) và xuất file Excel MISA
theo đúng mẫu chuẩn công ty (kế thừa từ UNC66447).
"""
import datetime as dt
import re

import pandas as pd
import streamlit as st

from core import shinhan_misa, theme


def render_metric_card(value: str, label: str, sub: str, badge: str = "", tone: str = "", unc_range: str = "", i: int = 0) -> str:
    """Hiển thị card số đẹp mắt với fallback nếu module cache chưa reload."""
    if hasattr(theme, "rich_metric_html"):
        return theme.rich_metric_html(value, label, sub, badge, tone, unc_range, i)
    badge_html = f'<div class="metric-top"><span class="badge {tone}">{badge}</span></div>' if badge else ""
    unc_html = f'<div class="unc-range">{unc_range}</div>' if unc_range else ""
    return theme.html(
        f'<div class="metric {tone}" style="--i:{i}">'
        f'{badge_html}'
        f'<div class="v">{value}</div>'
        f'<div class="l">{label}</div>'
        f'<div class="s">{sub}</div>'
        f'{unc_html}'
        f'</div>'
    )

theme.page_header(
    "Sao kê Shinhan -> MISA",
    "Phân loại chi phí thẻ Shinhan và xuất file Excel import vào MISA."
)

ss = st.session_state

# Khởi tạo các biến session cần thiết
if "shb_editor_key" not in ss:
    ss["shb_editor_key"] = 0
if "shb_nv_batch" not in ss:
    ss["shb_nv_batch"] = ""

# ------------------------------------------------------------- BƯỚC 1: TẢI SAO KÊ
with st.container(key="step_shb_upload"):
    theme.step(1, "Tải file sao kê", "Chọn file sao kê Excel (.xlsx, .xls) hoặc CSV của Shinhan.")
    uploaded_file = st.file_uploader(
        "File sao kê Shinhan", type=["xlsx", "xls", "csv"], key="shb_up_file", label_visibility="collapsed"
    )

if uploaded_file is not None:
    file_key = f"{uploaded_file.name}_{uploaded_file.size}"
    if ss.get("shb_last_file_key") != file_key:
        ss["shb_last_file_key"] = file_key
        raw_records = shinhan_misa.parse_shinhan_excel(uploaded_file.getvalue())
        ss["shb_raw_records"] = raw_records
        ss["shb_table_data"] = None  # Reset dữ liệu bảng khi đổi file
        ss["shb_editor_key"] += 1

st.write("")

# ------------------------------------------------------------- BƯỚC 2: THIẾT LẬP HẠCH TOÁN
raw_records = ss.get("shb_raw_records", [])

if raw_records:
    with st.container(key="step_shb_config"):
        theme.step(2, "Thiết lập chứng từ MISA", "Nhập số UNC bắt đầu để hệ thống tự động đánh số tăng dần.")
        c_unc, c_sort, c_tpl = st.columns([2.5, 2.5, 3])
        with c_unc:
            start_unc = st.text_input(
                "Số chứng từ UNC bắt đầu (*)",
                value=ss.get("shb_start_unc", "UNC64638"),
                placeholder="Ví dụ: UNC64638 hoặc 64638",
                help="Nhập số UNC mới nhất trên MISA. Hệ thống sẽ giữ nguyên tiền tố và tự động cộng dồn (+1) cho từng dòng được chọn."
            )
            ss["shb_start_unc"] = start_unc.strip()

        with c_sort:
            sort_order = st.radio(
                "Thứ tự ngày hạch toán",
                ["Từ ngày cũ đến mới (01 -> 30)", "Theo thứ tự trên sao kê"],
                index=0,
                key="shb_sort_order",
                help="Khuyên dùng: Từ ngày cũ đến mới để số UNC tăng tiến theo đúng trình tự thời gian."
            )

        with c_tpl:
            template_mode = st.selectbox(
                "Định dạng cột Excel xuất MISA",
                [
                    "Mẫu chuẩn cty + Bổ sung Khoản mục CP (Khuyên dùng)",
                    "Mẫu 20 cột gốc DMH (Y hệt mẫu UNC66447 của cty)"
                ],
                index=0,
                key="shb_template_mode",
                help="Mẫu chuẩn bổ sung cột Khoản mục chi phí giúp MISA tự động điền 16-WEBSITE/31-CPCONGTAC cho TK 6422 mà không báo lỗi thiếu cột."
            )

        with st.expander("Thông tin tài khoản ngầm định trên MISA & Thao tác nhân viên", expanded=False):
            c_tk, c_dt, c_dv, c_nv = st.columns(4)
            with c_tk:
                tk_chi = st.text_input("Tài khoản chi", value="700001747484-BLIEN_SHIN_VS", key="shb_tk_chi")
            with c_dt:
                ma_dt = st.text_input("Mã đối tượng", value="BANK6", key="shb_ma_dt")
            with c_dv:
                don_vi = st.text_input("Đơn vị hạch toán", value="ACC", key="shb_don_vi")
            with c_nv:
                nv_batch_val = st.text_input("Mã NV áp dụng nhanh", value=ss.get("shb_nv_batch", ""), placeholder="Ví dụ: NV033 hoặc để trống", key="shb_input_nv_batch")
                ss["shb_nv_batch"] = nv_batch_val.strip()

    st.write("")

    # Sắp xếp danh sách nguồn
    sort_asc = ("cũ đến mới" in sort_order)
    working_records = sorted(raw_records, key=lambda x: x["date"]) if sort_asc else list(raw_records)

    # Khởi tạo bảng dữ liệu làm việc (Data Editor DataFrame) nếu chưa có
    if ss.get("shb_table_data") is None or len(ss["shb_table_data"]) != len(working_records):
        init_rows = []
        for i, r in enumerate(working_records):
            is_6422 = (r["category"] == "6422")
            init_rows.append({
                "xuất_misa": is_6422,
                "stt": i + 1,
                "unc_dự_kiến": "",
                "ngày": r["date"].strftime("%Y-%m-%d"),
                "số_tiền": int(round(r["debit"])),
                "nhân_viên": ss.get("shb_nv_batch", ""),  # Cho phép để trống hoặc nhập mã
                "nội_dung_tt": r["notes"],                # Người dùng có thể tự sửa nội dung
                "diễn_giải": r["notes"],                  # Người dùng có thể tự sửa diễn giải
                "khoản_mục_cp": r.get("kmcp", "31-CPCONGTAC") if is_6422 else ("DMH (331)" if r["category"] == "DMH" else "Bỏ qua"),
                "tk_nợ": "331" if r["category"] == "DMH" else "6422",
                "tk_có": "1121",
                "mã_đt": "BANK6",
                "đơn_vị": "PUR" if r["category"] == "DMH" else "ACC",
                "đơn_mua_hàng": "",
                "gợi_ý_hệ_thống": r.get("reason", ""),
                "category": r["category"],
            })
        ss["shb_table_data"] = pd.DataFrame(init_rows)

    df_current = ss["shb_table_data"].copy()

    # ------------------------------------------------------------- BƯỚC 3: DASHBOARD XEM TRƯỚC & TINH CHỈNH
    with st.container(key="step_shb_preview"):
        theme.step(3, "Xem trước và điều chỉnh", "Kiểm tra danh sách chi phí, có thể chỉnh sửa trực tiếp trên bảng.")

        # Tính toán các con số thống kê theo trạng thái hiện tại
        total_rows = len(df_current)
        selected_mask = df_current["xuất_misa"] == True
        df_selected = df_current[selected_mask]

        n_selected = len(df_selected)
        sum_selected = df_selected["số_tiền"].sum() if n_selected > 0 else 0

        # Thống kê theo phân loại
        web_mask = df_current["khoản_mục_cp"] == "16-WEBSITE"
        ct_mask = df_current["khoản_mục_cp"] == "31-CPCONGTAC"
        dmh_mask = (df_current["khoản_mục_cp"] == "DMH (331)") | (df_current["category"] == "DMH")

        n_web = len(df_current[web_mask & selected_mask])
        sum_web = df_current[web_mask & selected_mask]["số_tiền"].sum() if n_web > 0 else 0

        n_ct = len(df_current[ct_mask & selected_mask])
        sum_ct = df_current[ct_mask & selected_mask]["số_tiền"].sum() if n_ct > 0 else 0

        n_dmh_total = len(df_current[dmh_mask])
        sum_dmh_total = df_current[dmh_mask]["số_tiền"].sum() if n_dmh_total > 0 else 0

        # Tính dải số UNC dự kiến
        prefix, start_num, digits = shinhan_misa.parse_start_unc(ss.get("shb_start_unc", "UNC64638"))
        if n_selected > 0:
            unc_first = f"{prefix}{str(start_num).zfill(digits)}"
            unc_last = f"{prefix}{str(start_num + n_selected - 1).zfill(digits)}"
            unc_range_str = f"Dải UNC: <b>{unc_first}</b> ➔ <b>{unc_last}</b>"
        else:
            unc_range_str = "Chưa chọn dòng nào để cấp số UNC"

        # Hiển thị 4 thẻ Dashboard số đẹp mắt
        cards = [
            render_metric_card(
                value=f"{int(sum_selected):,}".replace(",", ".") + ' <span class="currency">₫</span>',
                label="TỔNG CHI PHÍ XUẤT MISA",
                sub=f"<b>{n_selected}/{total_rows}</b> chứng từ đã chọn",
                badge="SẴN SÀNG XUẤT",
                tone="accent",
                unc_range=unc_range_str,
                i=0
            ),
            render_metric_card(
                value=f"{int(sum_web):,}".replace(",", ".") + ' <span class="currency">₫</span>',
                label="16-WEBSITE (AI / Cloud / SaaS)",
                sub=f"<b>{n_web}</b> giao dịch (OpenAI, Claude, Figma, Google...)",
                badge="TK 6422",
                tone="info",
                i=1
            ),
            render_metric_card(
                value=f"{int(sum_ct):,}".replace(",", ".") + ' <span class="currency">₫</span>',
                label="31-CPCONGTAC (Công tác & Đi lại)",
                sub=f"<b>{n_ct}</b> giao dịch (Grab, Taxi, Ăn uống, Khách sạn...)",
                badge="TK 6422",
                tone="purple",
                i=2
            ),
            render_metric_card(
                value=f"{int(sum_dmh_total):,}".replace(",", ".") + ' <span class="currency">₫</span>',
                label="ĐƠN LINH KIỆN DMH (331)",
                sub=f"<b>{n_dmh_total}</b> đơn (DigiKey, Mouser, Kvaser...)",
                badge="NỢ 331 / PUR",
                tone="warn",
                unc_range="Tự động phát hiện để tránh vào 6422",
                i=3
            ),
        ]
        st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)

        if n_dmh_total > 0:
            st.warning(
                f"Phát hiện **{n_dmh_total} giao dịch** mua linh kiện/vật tư (DigiKey, Mouser, TCP Global, Kvaser...). "
                f"Các khoản này thường hạch toán Nợ TK 331 và có mã DMH. Hệ thống đã tách riêng và đề xuất bỏ chọn để không lẫn vào chi phí 6422."
            )

        # Thanh nút thao tác nhanh
        c_b1, c_b2, c_b3, c_b4, c_b5 = st.columns([2.6, 2.2, 1.8, 1.8, 2.6])
        uncheck_dmh = c_b1.button("Bỏ chọn toàn bộ DMH", help="Bỏ tick các đơn hàng mua linh kiện 331")
        only_6422 = c_b2.button("Chỉ chọn các dòng 6422", help="Tick chọn dòng chi phí, bỏ chọn DMH và giao dịch khác")
        check_all = c_b3.button("Chọn tất cả")
        uncheck_all = c_b4.button("Bỏ chọn tất cả")
        apply_nv = c_b5.button("Gán mã NV cho dòng đã chọn", help=f"Gán mã '{ss.get('shb_nv_batch', '')}' cho tất cả dòng đang được tick")

        table_updated = False

        if uncheck_dmh:
            for idx, r in df_current.iterrows():
                if r["category"] == "DMH" or r["khoản_mục_cp"] == "DMH (331)":
                    df_current.at[idx, "xuất_misa"] = False
            table_updated = True

        elif only_6422:
            for idx, r in df_current.iterrows():
                is_cost = r["khoản_mục_cp"] in ("16-WEBSITE", "31-CPCONGTAC") or r["category"] == "6422"
                df_current.at[idx, "xuất_misa"] = is_cost
            table_updated = True

        elif check_all:
            df_current["xuất_misa"] = True
            table_updated = True

        elif uncheck_all:
            df_current["xuất_misa"] = False
            table_updated = True

        elif apply_nv:
            batch_nv = ss.get("shb_nv_batch", "").strip()
            for idx, r in df_current.iterrows():
                if r["xuất_misa"]:
                    df_current.at[idx, "nhân_viên"] = batch_nv
            table_updated = True

        # Cập nhật lại số UNC dự kiến động theo thứ tự các dòng được chọn
        curr_unc = start_num
        for idx in range(len(df_current)):
            if df_current.at[idx, "xuất_misa"]:
                df_current.at[idx, "unc_dự_kiến"] = f"{prefix}{str(curr_unc).zfill(digits)}"
                curr_unc += 1
            else:
                df_current.at[idx, "unc_dự_kiến"] = ""

        if table_updated:
            ss["shb_table_data"] = df_current
            ss["shb_editor_key"] += 1
            st.rerun()

        # Thanh tìm kiếm & lọc nhanh
        c_search, c_filter = st.columns([4, 5])
        with c_search:
            search_kw = st.text_input(
                "Tìm kiếm giao dịch",
                placeholder="🔍 Tìm theo tên NCC (Grab, Google, DigiKey...), số tiền, mã UNC...",
                label_visibility="collapsed",
                key="shb_search_kw"
            ).strip().lower()
        with c_filter:
            filter_cat = st.radio(
                "Bộ lọc danh mục",
                ["Tất cả", "Chỉ dòng xuất MISA", "16-WEBSITE", "31-CPCONGTAC", "DMH (331)"],
                horizontal=True,
                label_visibility="collapsed",
                key="shb_filter_cat"
            )

        # Lọc dữ liệu hiển thị theo tìm kiếm và danh mục
        display_mask = pd.Series([True] * len(df_current))
        if search_kw:
            display_mask = display_mask & (
                df_current["nội_dung_tt"].str.lower().str.contains(search_kw, na=False) |
                df_current["diễn_giải"].str.lower().str.contains(search_kw, na=False) |
                df_current["unc_dự_kiến"].str.lower().str.contains(search_kw, na=False) |
                df_current["nhân_viên"].str.lower().str.contains(search_kw, na=False) |
                df_current["số_tiền"].astype(str).str.contains(search_kw, na=False)
            )
        if filter_cat == "Chỉ dòng xuất MISA":
            display_mask = display_mask & (df_current["xuất_misa"] == True)
        elif filter_cat == "16-WEBSITE":
            display_mask = display_mask & (df_current["khoản_mục_cp"] == "16-WEBSITE")
        elif filter_cat == "31-CPCONGTAC":
            display_mask = display_mask & (df_current["khoản_mục_cp"] == "31-CPCONGTAC")
        elif filter_cat == "DMH (331)":
            display_mask = display_mask & ((df_current["khoản_mục_cp"] == "DMH (331)") | (df_current["category"] == "DMH"))

        df_filtered = df_current[display_mask]

        tab_visual, tab_grid = st.tabs([
            f"🎴 Bảng trực quan (Hiện 100% chữ - {len(df_filtered)} dòng)",
            f"📊 Bảng lưới chỉnh sửa (Data Grid - {len(df_current)} dòng)"
        ])

        with tab_visual:
            if df_filtered.empty:
                st.info("Không có giao dịch nào khớp với bộ lọc tìm kiếm.")
            else:
                # Chuẩn bị DataFrame thân thiện cho Bảng trực quan
                df_vis_show = pd.DataFrame({
                    "Trạng thái": df_filtered["xuất_misa"].map(lambda x: "✓ Xuất MISA" if x else "Bỏ qua"),
                    "STT": df_filtered["stt"],
                    "Số UNC": df_filtered["unc_dự_kiến"].map(lambda x: x if x else "-"),
                    "Ngày": pd.to_datetime(df_filtered["ngày"]).dt.strftime("%d/%m/%Y"),
                    "Số tiền": df_filtered["số_tiền"],
                    "Khoản mục CP": df_filtered["khoản_mục_cp"],
                    "Nhân viên": df_filtered["nhân_viên"].map(lambda x: x if x else "-"),
                    "Diễn giải sao kê (Hiển thị đầy đủ)": df_filtered["nội_dung_tt"],
                    "TK Nợ": df_filtered["tk_nợ"],
                    "TK Có": df_filtered["tk_có"],
                    "Đơn vị": df_filtered["đơn_vị"],
                    "Nhận diện AI": df_filtered["gợi_ý_hệ_thống"],
                })
                st.markdown(theme.render_visual_table(df_vis_show, max_height="560px"), unsafe_allow_html=True)
                st.caption("💡 Mẹo: Bảng trực quan ở trên tự động xuống dòng và hiển thị toàn bộ nội dung diễn giải sao kê. Để chỉnh sửa từng ô dữ liệu, bạn có thể chuyển sang tab **'Bảng lưới chỉnh sửa'** bên cạnh.")

        with tab_grid:
            edited_df = st.data_editor(
                df_current,
                column_config={
                    "xuất_misa": st.column_config.CheckboxColumn("Xuất MISA", help="Tick để xuất dòng này vào file Excel MISA", default=True),
                    "stt": st.column_config.NumberColumn("STT", width="small", disabled=True),
                    "unc_dự_kiến": st.column_config.TextColumn("Số UNC dự kiến", width="medium", disabled=True),
                    "ngày": st.column_config.TextColumn("Ngày", width="medium"),
                    "số_tiền": st.column_config.NumberColumn("Số tiền (đ)", format="%d", width="medium"),
                    "nhân_viên": st.column_config.TextColumn("Nhân viên", width="medium", help="Gõ mã nhân viên (ví dụ: NV033) hoặc để trống tùy ý"),
                    "nội_dung_tt": st.column_config.TextColumn("Nội dung thanh toán", width="large", help="Người dùng có thể sửa lại nội dung thanh toán tùy ý trước khi xuất"),
                    "diễn_giải": st.column_config.TextColumn("Diễn giải chứng từ", width="large", help="Người dùng có thể sửa lại diễn giải chứng từ tùy ý trước khi xuất"),
                    "khoản_mục_cp": st.column_config.SelectboxColumn(
                        "Khoản mục chi phí (*)",
                        options=["16-WEBSITE", "31-CPCONGTAC", "DMH (331)", "Bỏ qua", "Khác"],
                        required=True,
                        width="medium"
                    ),
                    "tk_nợ": st.column_config.SelectboxColumn("TK Nợ (*)", options=["6422", "331", "6421", "6428", "1561", "1388"], width="small"),
                    "tk_có": st.column_config.TextColumn("TK Có (*)", width="small", disabled=True),
                    "mã_đt": st.column_config.TextColumn("Mã ĐT", width="small"),
                    "đơn_vị": st.column_config.SelectboxColumn("Đơn vị", options=["ACC", "PUR", "BOS", "SAL"], width="small"),
                    "đơn_mua_hàng": st.column_config.TextColumn("Đơn mua hàng", width="small"),
                    "gợi_ý_hệ_thống": st.column_config.TextColumn("Nhận diện", width="medium", disabled=True),
                    "category": None,
                },
                hide_index=True,
                use_container_width=True,
                key=f"shb_editor_{ss['shb_editor_key']}"
            )
            ss["shb_table_data"] = edited_df

        # ------------------------------------------------------------- BƯỚC 4: XUẤT FILE EXCEL MISA
        st.write("")
        df_source = ss.get("shb_table_data", df_current)
        selected_rows = df_source[df_source["xuất_misa"] == True]
        n_ready = len(selected_rows)

        theme.step(4, "Xuất file Excel nhập khẩu MISA", f"Sẵn sàng xuất **{n_ready} chứng từ** vào file Excel chuẩn MISA.")

        if n_ready == 0:
            st.warning("Chưa có dòng nào được chọn để xuất MISA. Hãy tick vào cột 'Xuất MISA' ở bảng trên.")
        else:
            # Chuẩn bị dữ liệu danh sách chứng từ từ bảng người dùng đã chỉnh sửa
            items_to_export = []
            curr_export_unc = start_num
            use_custom_kmcp = ("Bổ sung Khoản mục CP" in template_mode)

            for _, r in selected_rows.iterrows():
                unc_str = f"{prefix}{str(curr_export_unc).zfill(digits)}"
                curr_export_unc += 1

                items_to_export.append({
                    "unc": unc_str,
                    "date": r["ngày"],
                    "amount": float(r["số_tiền"]),
                    "tk_chi": ss.get("shb_tk_chi", "700001747484-BLIEN_SHIN_VS"),
                    "tk_nhan": "",
                    "ma_dt": str(r.get("mã_đt") or "BANK6").strip(),
                    "noi_dung_tt": str(r.get("nội_dung_tt") or "").strip(),
                    "nhan_vien": str(r.get("nhan_viên") or "").strip(),
                    "dien_giai": str(r.get("diễn_giải") or "").strip(),
                    "tk_no": str(r.get("tk_nợ") or "6422").strip(),
                    "tk_co": str(r.get("tk_có") or "1121").strip(),
                    "ma_dt_ct": str(r.get("mã_đt") or "BANK6").strip(),
                    "don_vi": str(r.get("đơn_vị") or "ACC").strip(),
                    "kmcp": str(r.get("khoản_mục_cp") or "31-CPCONGTAC").strip(),
                    "dmh": str(r.get("đơn_mua_hàng") or "").strip(),
                    "mr8": "",
                    "category": r.get("category", ""),
                })

            excel_bytes = shinhan_misa.generate_misa_excel(
                items=items_to_export,
                start_unc=ss.get("shb_start_unc", "UNC64638"),
                sort_ascending=sort_asc,
                use_custom_kmcp=use_custom_kmcp,
                tk_chi_default=ss.get("shb_tk_chi", "700001747484-BLIEN_SHIN_VS"),
                ma_dt_default=ss.get("shb_ma_dt", "BANK6"),
                don_vi_default=ss.get("shb_don_vi", "ACC")
            )

            file_name = f"UNC_MISA_SHINHAN_{dt.date.today():%Y%m%d_%H%M%S}.xlsx"
            c_d1, c_d2 = st.columns([3, 4])
            with c_d1:
                st.download_button(
                    label=f"Tải file Excel MISA ({n_ready} UNC)",
                    data=excel_bytes,
                    file_name=file_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    key="shb_download_btn"
                )
                st.caption(f"Định dạng: **{'Mẫu 21 cột (Có Khoản mục CP)' if use_custom_kmcp else 'Mẫu 20 cột gốc DMH (UNC66447)'}**")

            with c_d2:
                st.info(
                    "**Hướng dẫn nhập khẩu vào MISA SME:**\n"
                    "1. Mở phần mềm MISA > Phân hệ **Ngân hàng** > **Thu, chi tiền**.\n"
                    "2. Nhấp vào mũi tên cạnh nút **Thêm** > Chọn **Nhập khẩu từ Excel** (hoặc nút **Nhập khẩu** trên thanh công cụ).\n"
                    "3. Chọn loại chứng từ **Ủy nhiệm chi** > Chọn file vừa tải về.\n"
                    "4. Kiểm tra ghép cột (MISA sẽ tự động khớp 100% cột) > Bấm **Tiếp tục** đến khi hoàn tất."
                )
