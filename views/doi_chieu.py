# -*- coding: utf-8 -*-
import datetime as dt
import pandas as pd
import streamlit as st

from core import odoo_conn, runner, theme

ss = st.session_state

# ==============================================================================
# HÀM ĐỊNH DẠNG BẢNG
# ==============================================================================
SHOW_RECONCILE = {
    "need": ["Loại", "Nhóm", "Luồng thu", "Ngày", "Tài khoản", "Số chứng từ MISA", "Mã GD Odoo", "Số tiền MISA", "Số tiền Odoo",
             "Chênh lệch (MISA - Odoo)", "Gợi ý", "Ghi chú"],
    "sug": ["Mã", "Mức tin cậy", "Loại gợi ý", "Lý do", "Hành động đề xuất", "MISA: Số chứng từ", "MISA: Số tiền",
            "Odoo: Mã GD", "Odoo: Số tiền"],
    "nb": ["Trạng thái", "Nhóm", "Cách ghép", "Số chứng từ MISA", "Số tiền MISA", "TK chuyển đi (Nợ)", "Mã GD Nợ",
           "TK nhận (Có)", "Mã GD Có", "Ghi chú"],
    "dhp": ["Ngày", "Tài khoản", "Mã GD Odoo", "Số tiền Odoo", "Người hưởng/chuyển (Odoo)", "Diễn giải Odoo", "Ghi chú"],
}

SHOW_TRANS_COLS = [
    "Ngày giờ (VN)", "Ngân hàng", "Tài khoản (sổ)", "Mã giao dịch", "Chiều",
    "Ghi nợ (tiền ra)", "Ghi có (tiền vào)", "Luồng thu", "Căn cứ nhận diện",
    "Người thụ hưởng / chuyển", "Diễn giải", "Loại thu/chi", "Đối chiếu phiếu", "Phiếu MISA"
]


def fmt_table(df: pd.DataFrame, cols) -> pd.DataFrame:
    df = df[[c for c in cols if c in df.columns]].copy()
    for c in df.columns:
        if c.endswith("Ngày") or c == "Ngày":
            df[c] = pd.to_datetime(df[c], errors="coerce").dt.strftime("%d/%m/%Y")
        elif "Ngày giờ" in c:
            df[c] = pd.to_datetime(df[c], errors="coerce").dt.strftime("%d/%m/%Y %H:%M:%S")
        elif any(k in c for k in ("Số tiền", "Chênh lệch", "Ghi nợ", "Ghi có", "Số dư", "Tổng")):
            df[c] = pd.to_numeric(df[c], errors="coerce").map(lambda x: "" if (pd.isna(x) or x == 0) else f"{x:,.0f}")
    return df.fillna("").astype(str)


# ==============================================================================
# GIAO DIỆN CHÍNH
# ==============================================================================
theme.page_header(
    "Đối chiếu Odoo - MISA",
    "Tải sao kê ngân hàng từ Odoo và đối chiếu chênh lệch thu chi với MISA."
)

tab_fetch, tab_reconcile = st.tabs([
    "📥 Tải sao kê từ Odoo",
    "⚖️ Đối chiếu với MISA"
])

# ------------------------------------------------------------------------------
# TAB 1: LẤY TOÀN BỘ GIAO DỊCH TOÀN BỘ NGÂN HÀNG TỪ ODOO
# ------------------------------------------------------------------------------
with tab_fetch:
    st.markdown("### Tải sao kê ngân hàng từ Odoo")
    st.caption("Dữ liệu được lấy trực tiếp từ Odoo (`account.misa.bank.transaction`), gồm tất cả ngân hàng đã kết nối.")

    cfg_fetch = odoo_conn.status_line()
    today = dt.date.today()
    start_of_month = today.replace(day=1)

    c_f1, c_f2 = st.columns([1, 1])
    with c_f1:
        theme.step(1, "Chọn khoảng ngày", "Mặc định từ đầu tháng hiện tại đến hôm nay.")
        f_rng = st.date_input(
            "Khoảng ngày lấy sao kê",
            value=(start_of_month, today),
            format="DD/MM/YYYY",
            key="fetch_bank_range"
        )
        f_rng = tuple(f_rng) if isinstance(f_rng, (tuple, list)) else (f_rng,)
        if not f_rng or f_rng[0] is None:
            f_from, f_to = start_of_month, today
        else:
            f_from = f_rng[0]
            f_to = f_rng[-1] if f_rng[-1] is not None else f_from
        st.caption(f"Khoảng ngày chọn: từ **{f_from:%d/%m/%Y}** đến **{f_to:%d/%m/%Y}**.")

    with c_f2:
        theme.step(2, "Tùy chọn ngân hàng", "Để mặc định để lấy tất cả ngân hàng.")
        bank_choice = st.selectbox(
            "Ngân hàng",
            ["Tất cả ngân hàng (Mặc định)", "MSB", "TCB (Techcombank)", "MB (MBBank)", "SHIN (Shinhan)", "STAN (Standard Chartered)", "Khác..."],
            key="fetch_bank_choice"
        )
        filter_journal = ""
        if bank_choice.startswith("MSB"):
            filter_journal = "MSB"
        elif bank_choice.startswith("TCB"):
            filter_journal = "TCB"
        elif bank_choice.startswith("MB"):
            filter_journal = "MB"
        elif bank_choice.startswith("SHIN"):
            filter_journal = "SHIN"
        elif bank_choice.startswith("STAN"):
            filter_journal = "STAN"
        elif bank_choice == "Khác...":
            filter_journal = st.text_input("Nhập mã ngân hàng hoặc tên sổ", key="fetch_custom_bank")

        raw_opt = st.checkbox("Kèm sheet Raw (tất cả trường kỹ thuật Odoo)", value=False, key="fetch_raw_opt")

    st.write("")
    f_missing = []
    if cfg_fetch is not None and not cfg_fetch.complete:
        f_missing.append("điền đủ thông tin kết nối Odoo ở thanh bên")
    if f_from > f_to:
        f_missing.append("chọn lại khoảng ngày hợp lệ")

    btn_fetch = st.button("📥 Bắt đầu lấy dữ liệu từ Odoo", type="primary", disabled=bool(f_missing), key="btn_run_fetch_odoo")
    if f_missing:
        st.caption("Còn thiếu: " + ", ".join(f_missing) + ".")

    if btn_fetch:
        with st.status("Đang lấy dữ liệu ngân hàng từ Odoo...", expanded=True) as status:
            bank_res = runner.run_fetch_odoo_transactions(
                cfg=cfg_fetch,
                d_from=f_from,
                d_to=f_to,
                journal=filter_journal,
                raw=raw_opt,
                on_step=lambda m: st.write(m)
            )
            status.update(
                label="Hoàn tất lấy dữ liệu Odoo!" if bank_res.ok else "Có lỗi khi kết nối Odoo",
                state="complete" if bank_res.ok else "error",
                expanded=not bank_res.ok
            )
        ss["odoo_bank_result"] = bank_res
        if bank_res.ok:
            st.rerun()

    bank_res = ss.get("odoo_bank_result")
    if bank_res is not None:
        st.write("")
        st.markdown("---")
        if not bank_res.ok:
            st.error(bank_res.error)
            if bank_res.detail:
                with st.expander("Chi tiết lỗi kết nối Odoo"):
                    st.code(bank_res.detail, language=None)
        else:
            st.markdown(theme.banner_html(
                "ok",
                f"Đã lấy thành công {bank_res.total_count:,} giao dịch từ Odoo",
                f"Bao gồm dữ liệu của {bank_res.banks_count} ngân hàng trong khoảng ngày đã chọn.",
                celebrate=True
            ), unsafe_allow_html=True)

            cards = [
                theme.metric_html(f"{bank_res.total_count:,}", "Tổng giao dịch", f"{bank_res.banks_count} ngân hàng", "calm", 0, count=False),
                theme.metric_html(f"{bank_res.total_credit:,.0f} đ", "Tổng tiền vào (Có)", "Tiền thu vào", "calm", 1),
                theme.metric_html(f"{bank_res.total_debit:,.0f} đ", "Tổng tiền ra (Nợ)", "Tiền chi ra", "look", 2),
                theme.metric_html(f"{len(bank_res.df_pending):,}", "Chưa khớp phiếu MISA", "Cần đối chiếu", "note" if len(bank_res.df_pending) else "calm", 3, count=False),
            ]
            st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)

            c_d1, c_d2, c_d3 = st.columns([2, 2, 2])
            c_d1.download_button(
                "📥 Tải file Excel sao kê Odoo",
                bank_res.xlsx_bytes,
                file_name=bank_res.xlsx_name,
                type="primary",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            c_d2.download_button(
                "📄 Tải nhật ký (.log)",
                bank_res.log_text.encode("utf-8"),
                file_name=bank_res.xlsx_name.replace(".xlsx", ".log"),
                mime="text/plain"
            )
            if c_d3.button("🧹 Làm mới / Giải phóng RAM", use_container_width=True, key="btn_clear_bank_res"):
                ss.pop("odoo_bank_result", None)
                st.rerun()

            # Bảng chi tiết
            sub_t1, sub_t2, sub_t3, sub_t4 = st.tabs([
                "📊 Tóm tắt theo Ngân hàng & Tài khoản",
                f"📑 Chi tiết giao dịch ({bank_res.total_count:,})",
                f"⚠️ Chưa khớp phiếu ({len(bank_res.df_pending):,})",
                "📝 Nhật ký trích xuất"
            ])

            with sub_t1:
                if bank_res.df_summary.empty:
                    st.info("Không có bảng tóm tắt.")
                else:
                    df_s_fmt = bank_res.df_summary.copy()
                    for col in ("Tổng ghi có (vào)", "Tổng ghi nợ (ra)", "Số giao dịch", "Chưa khớp phiếu (dòng)"):
                        if col in df_s_fmt.columns:
                            df_s_fmt[col] = pd.to_numeric(df_s_fmt[col], errors="coerce").map(
                                lambda x: "" if pd.isna(x) else f"{x:,.0f}"
                            )
                    st.markdown(theme.render_visual_table(df_s_fmt.fillna("").astype(str)), unsafe_allow_html=True)

            with sub_t2:
                if bank_res.df_transactions.empty:
                    st.info("Không có giao dịch nào.")
                else:
                    col_flt1, col_flt2, col_flt3 = st.columns([2, 3, 2])
                    with col_flt1:
                        bank_list = ["Tất cả"] + sorted([b for b in bank_res.df_transactions["Ngân hàng"].dropna().unique() if b])
                        sel_b = st.selectbox("Lọc theo ngân hàng", bank_list, key="sub_filter_bank")
                    with col_flt2:
                        search_kw = st.text_input("Tìm kiếm (Mã GD, Diễn giải, Đối tác...)", "", key="sub_search_kw")
                    with col_flt3:
                        view_m = st.radio("Chế độ xem", ["Trực quan", "Data Grid"], horizontal=True, key="sub_view_m")

                    filtered_df = bank_res.df_transactions.copy()
                    if sel_b != "Tất cả":
                        filtered_df = filtered_df[filtered_df["Ngân hàng"] == sel_b]
                    if search_kw.strip():
                        kw = search_kw.strip().lower()
                        # Tìm kiếm nhanh qua các cột văn bản chính (vectorized)
                        search_cols = [c for c in [
                            "Mã giao dịch", "Diễn giải", "Người thụ hưởng / chuyển",
                            "Tài khoản (sổ)", "Ngân hàng", "Phiếu MISA", "Mã đối tác",
                            "Tên đối tác", "Mã FT", "Luồng thu", "Căn cứ nhận diện"
                        ] if c in filtered_df.columns]
                        if not search_cols:
                            search_cols = [c for c in filtered_df.columns if filtered_df[c].dtype == object]
                        if search_cols:
                            masks = [filtered_df[c].astype(str).str.lower().str.contains(kw, regex=False, na=False) for c in search_cols]
                            mask = pd.concat(masks, axis=1).any(axis=1)
                            filtered_df = filtered_df[mask]

                    st.caption(f"Đang hiển thị {len(filtered_df):,} / {bank_res.total_count:,} giao dịch.")
                    df_show = fmt_table(filtered_df, SHOW_TRANS_COLS)
                    if "Trực quan" in view_m:
                        st.markdown(theme.render_visual_table(df_show.head(100)), unsafe_allow_html=True)
                        if len(df_show) > 100:
                            st.caption(f"*(Đang hiển thị 100 dòng đầu tiên trên web để mượt mà. Xem toàn bộ {len(df_show):,} dòng trong file Excel tải về).*")
                    else:
                        st.dataframe(df_show, hide_index=True, width="stretch")

            with sub_t3:
                if bank_res.df_pending.empty:
                    st.success("Tất cả giao dịch trong khoảng thời gian này đã được khớp phiếu MISA.")
                else:
                    df_pend_show = fmt_table(bank_res.df_pending, SHOW_TRANS_COLS)
                    st.dataframe(df_pend_show, hide_index=True, width="stretch")

            with sub_t4:
                st.code(bank_res.log_text, language=None)


# ------------------------------------------------------------------------------
# TAB 2: ĐỐI CHIẾU VỚI MISA (GIỮ NGUYÊN TOÀN BỘ LOGIC CŨ)
# ------------------------------------------------------------------------------
with tab_reconcile:
    st.markdown("### Đối chiếu sao kê Odoo với phiếu thu/chi MISA")
    st.caption("So sánh chênh lệch giữa dòng tiền ghi nhận trên Odoo và chứng từ thực tế xuất từ phần mềm kế toán MISA.")

    res_dc = ss.get("dc_result")

    def show_reconcile_result(r):
        if not r.ok:
            st.error(r.error)
            if r.detail:
                with st.expander("Chi tiết kỹ thuật"):
                    st.code(r.detail, language=None)
            return

        # ======================================================================
        # 1. BẢNG KIỂM SOÁT SỐ DƯ 10 TÀI KHOẢN TRỌNG YẾU (BÁCH LIÊN)
        # ======================================================================
        if hasattr(r, "daily_balance_df") and not r.daily_balance_df.empty:
            df_bal = r.daily_balance_df.copy()
            tot_open = float(pd.to_numeric(df_bal["Số dư đầu kỳ"], errors="coerce").sum())
            tot_misa_thu = float(pd.to_numeric(df_bal["Phát sinh Nợ (Thu MISA)"], errors="coerce").sum())
            tot_misa_chi = float(pd.to_numeric(df_bal["Phát sinh Có (Chi MISA)"], errors="coerce").sum())
            tot_bank_thu = float(pd.to_numeric(df_bal["Thu (Sao kê NH)"], errors="coerce").sum())
            tot_bank_chi = float(pd.to_numeric(df_bal["Chi (Sao kê NH)"], errors="coerce").sum())
            tot_bank_close = float(pd.to_numeric(df_bal["Số dư cuối kỳ (NH)"], errors="coerce").sum())
            n_khop = int((df_bal["Tình trạng"].astype(str).str.contains("Khớp", na=False)).sum())
            n_lech = len(df_bal) - n_khop

            st.markdown("### 🏛️ Bảng Kiểm Soát Số Dư 10 Tài Khoản Trọng Yếu (Bách Liên)")
            st.caption("Dữ liệu biến động và số dư đối chiếu giữa Sao kê ngân hàng thực tế và chứng từ hạch toán MISA (kết hợp cả tab Ngân hàng & tab Quỹ cho DHP).")

            c_top1, c_top2, c_top3 = st.columns([3, 2, 1])
            if getattr(r, "daily_balance_xlsx_bytes", None):
                c_top1.download_button(
                    "📥 Tải Báo cáo Số dư (Excel Kế toán trưởng)",
                    r.daily_balance_xlsx_bytes,
                    file_name=r.daily_balance_xlsx_name or "Bao_cao_so_du_ngan_hang.xlsx",
                    type="primary",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            c_top2.download_button(
                "📊 Tải Báo cáo Đối chiếu Odoo - MISA",
                r.xlsx_bytes,
                file_name=r.xlsx_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            if c_top3.button("🧹 Làm mới", use_container_width=True, key="btn_clear_dc_res"):
                ss.pop("dc_result", None)
                st.rerun()

            diff_thu_all = tot_misa_thu - tot_bank_thu
            diff_chi_all = tot_misa_chi - tot_bank_chi
            cards_bal = [
                theme.metric_html(f"{tot_bank_close:,.0f} đ", "Tổng số dư cuối kỳ", "10 tài khoản ngân hàng", "calm", 0),
                theme.metric_html(f"{tot_bank_thu:,.0f} đ", "Tổng Thu (Sao kê NH)", f"MISA: {tot_misa_thu:,.0f} đ ({diff_thu_all:+,.0f})", "calm" if abs(diff_thu_all) < 1 else "look", 1),
                theme.metric_html(f"{tot_bank_chi:,.0f} đ", "Tổng Chi (Sao kê NH)", f"MISA: {tot_misa_chi:,.0f} đ ({diff_chi_all:+,.0f})", "calm" if abs(diff_chi_all) < 1 else "look", 2),
                theme.metric_html(f"{n_khop}/10 Khớp", "Kiểm soát số dư", "Tất cả đã khớp 100%" if n_lech == 0 else f"{n_lech} tài khoản có chênh lệch", "calm" if n_lech == 0 else "note", 3, count=False),
            ]
            st.markdown(f'<div class="metrics">{"".join(cards_bal)}</div>', unsafe_allow_html=True)

            # Bảng số dư trực quan
            show_bal_cols = [
                "STT", "Tài khoản ngân hàng", "Tên ngân hàng", "Mục đích / Đơn vị",
                "Số dư đầu kỳ", "Phát sinh Nợ (Thu MISA)", "Phát sinh Có (Chi MISA)",
                "Thu (Sao kê NH)", "Chi (Sao kê NH)", "Thu (Chênh lệch)", "Chi (Chênh lệch)",
                "Số dư cuối kỳ (NH)", "Tình trạng"
            ]
            df_bal_show = df_bal[[c for c in show_bal_cols if c in df_bal.columns]].copy()
            for num_col in ("Số dư đầu kỳ", "Phát sinh Nợ (Thu MISA)", "Phát sinh Có (Chi MISA)",
                            "Thu (Sao kê NH)", "Chi (Sao kê NH)", "Thu (Chênh lệch)", "Chi (Chênh lệch)",
                            "Số dư cuối kỳ (NH)"):
                if num_col in df_bal_show.columns:
                    df_bal_show[num_col] = pd.to_numeric(df_bal_show[num_col], errors="coerce").map(
                        lambda x: "" if (pd.isna(x) or x == 0) else f"{x:,.0f}"
                    )
            st.markdown(theme.render_visual_table(df_bal_show), unsafe_allow_html=True)

            if hasattr(r, "daily_variances_df") and not r.daily_variances_df.empty:
                with st.expander(f"🔍 Xem chi tiết giải trình chênh lệch phát sinh ({len(r.daily_variances_df)} mục)"):
                    df_v_show = r.daily_variances_df.copy()
                    if "Số tiền" in df_v_show.columns:
                        df_v_show["Số tiền"] = pd.to_numeric(df_v_show["Số tiền"], errors="coerce").map(lambda x: f"{x:,.0f}" if pd.notna(x) else "")
                    st.dataframe(df_v_show, hide_index=True, width="stretch")

            dhp_det = getattr(r, "dhp_detail_df", pd.DataFrame())
            if not dhp_det.empty:
                with st.expander(f"📑 Chi tiết chứng từ DHP đối chiếu Quỹ & Ngân hàng ({len(dhp_det)} mục)"):
                    st.caption("Các khoản chi/thu phát sinh trên phân hệ Quỹ MISA được khớp tương ứng với sao kê tài khoản DHP (19077100539016).")
                    df_dhp_show = dhp_det.copy()
                    if "Số tiền" in df_dhp_show.columns:
                        df_dhp_show["Số tiền"] = pd.to_numeric(df_dhp_show["Số tiền"], errors="coerce").map(lambda x: f"{x:,.0f}" if pd.notna(x) else "")
                    st.dataframe(df_dhp_show, hide_index=True, width="stretch")

            st.markdown("---")

        # ======================================================================
        # 2. CHI TIẾT ĐỐI CHIẾU CHỨNG TỪ ODOO - MISA
        # ======================================================================
        m = r.metrics
        if m:
            n, s, nb, w = m["n_need"] or 0, m["sum_abs"] or 0, m["nb_need"] or 0, m["n_watch"] or 0
            if m["cons_ok"]:
                st.markdown(theme.banner_html("ok", "Kiểm tra bảo toàn: đạt",
                                              m["cons_sub"] or "Mỗi dòng Odoo và MISA xuất hiện đúng 1 lần.",
                                              celebrate=not (n or nb)), unsafe_allow_html=True)
            else:
                st.markdown(theme.banner_html("bad", "Kiểm tra bảo toàn: lệch",
                                              "Có dòng nguồn bị thiếu hoặc trùng. Xem nhật ký chạy trước khi dùng kết quả."), unsafe_allow_html=True)
            cards = [
                theme.metric_html(n, "Dòng thu/chi cần xử lý", "Không còn dòng nào" if not n else "Xem tab Cần xử lý", "calm" if not n else "look", 0, True),
                theme.metric_html(f"{s:,.0f}", "Tổng chênh lệch (đồng)", "Cộng giá trị tuyệt đối từng dòng", "calm" if not s else "look", 1),
                theme.metric_html(f"{nb}/{m['nb_total'] if m['nb_total'] is not None else '?'}", "Phiếu nội bộ cần xem",
                                  "Tất cả đã khớp chắc" if not nb else "Xem tab Chuyển nội bộ", "calm" if not nb else "note", 2),
                theme.metric_html(w, "Dòng theo dõi", "Chưa cần làm gì" if not w else "Có phát sinh, chưa phải lỗi", "calm" if not w else "note", 3, True),
            ]
            st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)
        else:
            st.info("Đã đối chiếu xong. Không đọc được phần tóm tắt, hãy tải file Excel để xem chi tiết.")
        if r.subtitle:
            st.markdown(f'<p class="meta">{r.subtitle}</p>', unsafe_allow_html=True)

        if not (hasattr(r, "daily_balance_df") and not r.daily_balance_df.empty):
            c1, c2, c3 = st.columns([2, 2, 2])
            c1.download_button("Tải file Excel kết quả", r.xlsx_bytes, file_name=r.xlsx_name, type="primary",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            c2.download_button("Tải nhật ký chạy", r.log_text.encode("utf-8"), file_name=r.xlsx_name.rsplit(".", 1)[0] + ".log",
                               mime="text/plain")
            if c3.button("🧹 Làm mới / Giải phóng RAM", use_container_width=True, key="btn_clear_dc_res_bottom"):
                ss.pop("dc_result", None)
                st.rerun()

        need, sug, nbt = (r.tables.get(k, pd.DataFrame()) for k in ("need", "sug", "nb"))
        dhp = r.tables.get("dhp", pd.DataFrame())
        dhp_det = getattr(r, "dhp_detail_df", pd.DataFrame())

        col_t1, col_t2 = st.columns([5, 3])
        with col_t1:
            st.write("")
        with col_t2:
            view_mode = st.radio(
                "Chế độ hiển thị bảng",
                ["🎴 Bảng trực quan (Không bị cắt chữ)", "📊 Bảng lưới (Data Grid)"],
                horizontal=True,
                key="dc_view_mode",
                label_visibility="collapsed"
            )
        use_visual = ("Trực quan" in view_mode)

        t1, t2, t3, t4 = st.tabs([
            f"Cần xử lý ({len(need)})",
            f"Gợi ý ghép ({len(sug)})",
            f"Chuyển nội bộ ({len(nbt)})",
            "Nhật ký chạy"
        ])
        with t1:
            if need.empty:
                st.success("Không có dòng nào cần xử lý. Mọi giao dịch đã khớp.")
            else:
                df_fmt = fmt_table(need, SHOW_RECONCILE["need"])
                if use_visual:
                    st.markdown(theme.render_visual_table(df_fmt), unsafe_allow_html=True)
                else:
                    st.dataframe(df_fmt, hide_index=True, width="stretch")
        with t2:
            if sug.empty:
                st.info("Chưa có gợi ý ghép nào. Gợi ý chỉ để tham khảo, tool không tự ghép.")
            else:
                st.caption("Gợi ý chỉ để tham khảo, tool không tự ghép.")
                df_fmt = fmt_table(sug, SHOW_RECONCILE["sug"])
                if use_visual:
                    st.markdown(theme.render_visual_table(df_fmt), unsafe_allow_html=True)
                else:
                    st.dataframe(df_fmt, hide_index=True, width="stretch")
        with t3:
            if nbt.empty:
                st.info("Không có phiếu chuyển tiền nội bộ trong khoảng ngày này.")
            else:
                df_fmt = fmt_table(nbt, SHOW_RECONCILE["nb"])
                if use_visual:
                    st.markdown(theme.render_visual_table(df_fmt), unsafe_allow_html=True)
                else:
                    st.dataframe(df_fmt, hide_index=True, width="stretch")
        with t4:
            st.code(r.log_text, language=None)

    # Các bước thiết lập đối chiếu
    with st.container(key="step_date"):
        theme.step(1, "Chọn khoảng ngày", "Chọn khoảng thời gian đối chiếu giữa sao kê ngân hàng và chứng từ hạch toán.")
        rng = st.date_input("Khoảng ngày", value=(today, today), format="DD/MM/YYYY", label_visibility="collapsed", key="dc_range")
        rng = tuple(rng) if isinstance(rng, (tuple, list)) else (rng,)
        if not rng or rng[0] is None:
            d_from, d_to = today, today
        else:
            d_from = rng[0]
            d_to = rng[-1] if rng[-1] is not None else d_from
        st.caption(f"Sẽ đối chiếu từ **{d_from:%d/%m/%Y}** đến **{d_to:%d/%m/%Y}**.")

    st.write("")
    with st.container(key="step_odoo"):
        theme.step(2, "Nguồn sao kê ngân hàng", "Lấy tự động từ Odoo, dùng dữ liệu vừa tải hoặc tự tải file sao kê các Ngân hàng lên.")
        mode_options = ["Lấy tự động từ Odoo"]
        if ss.get("odoo_bank_result") and ss["odoo_bank_result"].ok:
            mode_options.append("Dùng dữ liệu Odoo vừa lấy ở Tab 1")
        mode_options.append("Tôi tự tải file sao kê các Ngân hàng lên (Hỗ trợ nhiều file: MSB, TCB, Shinhan...)")
        mode_options.append("Tôi tự tải file Excel Odoo lên (odoo_giaodich_....xlsx)")

        mode = st.radio("Nguồn dữ liệu sao kê", mode_options, horizontal=True,
                        label_visibility="collapsed", key="dc_mode")
        odoo_up, odoo_bytes_input, odoo_name_input = None, None, ""
        bank_files_input = None

        if mode == "Lấy tự động từ Odoo":
            st.caption("✨ Lấy sao kê trực tiếp từ module ngân hàng Odoo (`account.misa.bank.transaction`).")
        elif mode.startswith("Tôi tự tải file sao kê các Ngân hàng"):
            st.caption("📁 Cho phép tải lên cùng lúc nhiều file Excel sao kê trực tiếp từ MSB, Techcombank, Shinhan, MBBank, Standard Chartered... Hệ thống sẽ tự nhận diện định dạng từng ngân hàng.")
            bank_ups = st.file_uploader(
                "Kéo thả các file sao kê ngân hàng (.xlsx, .xls)",
                type=["xlsx", "xls"],
                accept_multiple_files=True,
                key="dc_bank_files_up"
            )
            if bank_ups:
                bank_files_input = [(f.name, f.getvalue()) for f in bank_ups]
                st.success(f"Đã chọn **{len(bank_files_input)}** file sao kê ngân hàng.")
        elif mode == "Dùng dữ liệu Odoo vừa lấy ở Tab 1":
            prev_b = ss["odoo_bank_result"]
            odoo_bytes_input = prev_b.xlsx_bytes
            odoo_name_input = prev_b.xlsx_name
            st.success(f"Đang sử dụng file: **{odoo_name_input}** ({prev_b.total_count:,} giao dịch)")
        elif mode.startswith("Tôi tự tải file Excel Odoo"):
            odoo_up = st.file_uploader("File Odoo (sheet 'Giao dịch', thường tên odoo_giaodich_....xlsx)", type=["xlsx"], key="dc_odoo_up")
            if odoo_up:
                odoo_bytes_input = odoo_up.getvalue()
                odoo_name_input = odoo_up.name

    st.write("")
    with st.container(key="step_misa"):
        theme.step(3, "Nguồn chứng từ hạch toán MISA", "Lấy trực tiếp từ Odoo (Sync MISA) hoặc kéo thả 2 file MISA (Ngân hàng & Quỹ).")
        misa_mode_options = [
            "Lấy tự động từ Odoo (Sync MISA - Khuyên dùng)",
            "Tôi tự tải file MISA lên (Hỗ trợ 2 ô kéo thả: Tab Ngân hàng & Tab Quỹ)"
        ]
        misa_mode = st.radio("Nguồn chứng từ MISA", misa_mode_options, horizontal=True,
                             label_visibility="collapsed", key="dc_misa_mode")
        misa_up = None
        misa_quy_up = None
        if misa_mode.startswith("Lấy tự động"):
            st.caption("✨ **Chế độ tự động hoàn toàn**: Dữ liệu chứng từ thu/chi MISA đã đồng bộ tự động lên Odoo (`account.payment`), không cần tải file thủ công.")
        else:
            c_m1, c_m2 = st.columns(2)
            with c_m1:
                st.markdown("**1. File MISA tab Ngân hàng** *(Bắt buộc)*")
                st.caption("Xuất từ MISA phân hệ Ngân hàng (Thu__chi_tien.xlsx)")
                misa_up = st.file_uploader("Kéo thả file MISA Ngân hàng", type=["xlsx"], key="dc_misa_up", label_visibility="collapsed")
            with c_m2:
                st.markdown("**2. File MISA tab Quỹ** *(Tùy chọn - DHP & Tiền mặt)*")
                st.caption("Xuất từ MISA phân hệ Quỹ (dành cho TK DHP & chi phí tiền mặt)")
                misa_quy_up = st.file_uploader("Kéo thả file MISA Quỹ", type=["xlsx"], key="dc_misa_quy_up", label_visibility="collapsed")

    # Kiểm tra cấu hình kết nối Odoo nếu cần
    need_odoo_conn = (mode == "Lấy tự động từ Odoo" or misa_mode.startswith("Lấy tự động"))
    cfg_dc = odoo_conn.status_line() if need_odoo_conn else None

    missing = []
    if need_odoo_conn and cfg_dc is not None and not cfg_dc.complete:
        missing.append("điền đủ thông tin kết nối Odoo ở thanh bên")
    if not misa_mode.startswith("Lấy tự động") and misa_up is None:
        missing.append("tải file MISA tab Ngân hàng lên")
    if mode.startswith("Tôi tự tải file Excel Odoo") and odoo_up is None:
        missing.append("tải file Excel Odoo lên")
    if mode.startswith("Tôi tự tải file sao kê các Ngân hàng") and not bank_files_input:
        missing.append("tải ít nhất 1 file sao kê ngân hàng lên")
    if d_from > d_to:
        missing.append("chọn lại khoảng ngày hợp lệ")

    st.write("")
    is_fully_auto = (mode == "Lấy tự động từ Odoo" and misa_mode.startswith("Lấy tự động"))
    btn_text = "⚡ Bắt đầu đối chiếu tự động (100% từ Odoo)" if is_fully_auto else "Bắt đầu đối chiếu"
    go = st.button(btn_text, type="primary", disabled=bool(missing), key="dc_go")
    if missing:
        st.caption("Còn thiếu: " + ", ".join(missing) + ".")
    elif is_fully_auto:
        st.caption("💡 Hệ thống sẽ tự động tải cả sao kê ngân hàng và chứng từ MISA từ Odoo để đối chiếu trọn gói.")

    if go:
        with st.status("Đang xử lý đối chiếu...", expanded=True) as status:
            res_dc = runner.run_reconcile(
                d_from=d_from, d_to=d_to,
                misa_name=misa_up.name if misa_up else "",
                misa_bytes=misa_up.getvalue() if misa_up else None,
                misa_quy_name=misa_quy_up.name if misa_quy_up else "",
                misa_quy_bytes=misa_quy_up.getvalue() if misa_quy_up else None,
                odoo_bytes=odoo_bytes_input, odoo_name=odoo_name_input,
                bank_files=bank_files_input,
                cfg=cfg_dc, on_step=lambda m: st.write(m))
            status.update(label="Hoàn tất" if res_dc.ok else "Chưa xong, có lỗi cần xem", state="complete" if res_dc.ok else "error",
                          expanded=not res_dc.ok)
        ss["dc_result"] = res_dc
        st.rerun() if res_dc.ok else None

    if res_dc is not None:
        st.write("")
        with st.container(key="result"):
            st.markdown("## Kết quả đối chiếu")
            show_reconcile_result(res_dc)
