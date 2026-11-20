# -*- coding: utf-8 -*-
"""Giao diện tích hợp: Khớp Hóa Đơn meInvoice theo Mã FT ngân hàng.

Quy trình trọn gói 3 trong 1:
1. Bóc tách Sổ phụ ngân hàng & truy vấn Odoo lấy thông tin hóa đơn.
2. Tải hóa đơn điện tử trực tiếp từ MISA meInvoice về máy tính.
3. Tự động đổi tên tệp PDF theo Mã FT ngân hàng (<Mã_FT>.pdf) và xuất Bảng kê Master Excel.
"""
import datetime as dt
import importlib
from io import BytesIO
import os
from pathlib import Path
import shutil

import pandas as pd
import streamlit as st

from core import excel_styler, ft_invoice_matcher, meinvoice, odoo_conn, pixel_icons, secrets_store, theme
from core.tach_dmh import open_folder

# -----------------------------------------------------------------------------
# 1. TIÊU ĐỀ TRANG
# -----------------------------------------------------------------------------
theme.page_header(
    "Khớp hóa đơn theo mã FT",
    "Khớp sao kê với Odoo, tải hóa đơn meInvoice và đổi tên file PDF theo mã FT.",
)

# Kiểm tra kết nối Odoo & Token meInvoice
cfg = odoo_conn.current()
saved_creds = secrets_store.load_meinvoice_creds()
cur_token = saved_creds.get("token", "").strip()

if not cfg.complete:
    st.warning("⚠️ Chưa có thông tin kết nối Odoo. Vui lòng cấu hình Email và API Key ở thanh bên trái.")

# Thư mục ổ chia sẻ IT NAS và thư mục xuất hóa đơn
default_dl_dir = r"\\10.10.100.17\ACC_INV\BLIEN\incoming"
if saved_creds.get("download_dir") and "Hóa đơn đầu vào" not in saved_creds["download_dir"] and os.path.exists(saved_creds["download_dir"]):
    default_dl_dir = saved_creds["download_dir"]

default_out_dir = r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC"
client_meinv = meinvoice.MeInvoiceClient(token=cur_token, download_dir=Path(default_dl_dir))
meinv_connected = False
meinv_user = None

if cur_token:
    cached_session = st.session_state.get("_meinv_session_cache")
    if cached_session and cached_session.get("token") == cur_token:
        client_meinv.user_info = cached_session.get("user_info")
        client_meinv.subscriber_id = cached_session.get("subscriber_id", "")
        client_meinv.organization_id = cached_session.get("organization_id", "")
        client_meinv.tax_code = cached_session.get("tax_code", "")
        if client_meinv.tax_code:
            client_meinv.session.headers["SubscriberCode"] = client_meinv.tax_code
        meinv_connected = True
        meinv_user = client_meinv.user_info
    else:
        ok_c, _ = client_meinv.init_session()
        if ok_c:
            meinv_connected = True
            meinv_user = client_meinv.user_info
            st.session_state["_meinv_session_cache"] = {
                "token": cur_token,
                "user_info": client_meinv.user_info,
                "subscriber_id": client_meinv.subscriber_id,
                "organization_id": client_meinv.organization_id,
                "tax_code": client_meinv.tax_code,
            }
        else:
            st.session_state.pop("_meinv_session_cache", None)
else:
    st.session_state.pop("_meinv_session_cache", None)

# Tạo 2 Tabs: 1 Quy trình trọn gói, 1 Tải meInvoice riêng
tab_workflow, tab_standalone = st.tabs([
    "🚀 Khớp HĐ theo mã FT (Ổ IT)",
    "🔧 meInvoice dự phòng",
])

# =============================================================================
# TAB 1: QUY TRÌNH TRỌN GÓI (3 BƯỚC)
# =============================================================================
with tab_workflow:
    st.markdown(
        """
        <div style="background: rgba(56, 189, 248, 0.06); padding: 0.9rem 1.2rem; border-radius: 8px; border-left: 4px solid #38BDF8; margin-bottom: 1.2rem; font-size: 0.92rem;">
          <b>📌 Quy trình đối chiếu & Xuất hồ sơ Ngân hàng MSB (3 bước):</b><br>
          • <b>Bước 1:</b> Tải lên file Sổ phụ ngân hàng MSB và bấm <b>Khớp nối tự động với Odoo</b>.<br>
          • <b>Bước 2:</b> Quét & kiểm tra số lượng hóa đơn trên <b>Ổ chia sẻ IT (NAS)</b> (hướng dẫn chạy tải nền Odoo nếu còn thiếu).<br>
          • <b>Bước 3:</b> Bấm <b>Tự động đổi tên theo Mã FT & Đóng gói Output</b> để xuất trọn bộ gửi Ngân hàng MSB.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # -------------------------------------------------------------------------
    # BƯỚC 1: NẠP SỔ PHỤ & ĐỐI CHIẾU ODOO
    # -------------------------------------------------------------------------
    st.markdown("### 1️⃣ Bước 1: Nạp Sổ phụ ngân hàng & Khớp nối Odoo")
    
    uploaded_file = st.file_uploader(
        "Tải lên file Sổ phụ / Sao kê ngân hàng (Excel .xlsx):",
        type=["xlsx"],
        key="wf_statement_upload",
        help="Chọn file Excel sao kê chiết xuất từ ngân hàng (MSB, VCB, MB...).",
    )

    active_source = uploaded_file

    c_b1, c_b2, _ = st.columns([1.8, 1.4, 1.8])
    with c_b1:
        btn_match_odoo = st.button(
            "🚀 Khớp nối tự động với Odoo",
            type="primary",
            use_container_width=True,
            disabled=not active_source or not cfg.complete,
            key="wf_btn_match_odoo",
        )
    if st.session_state.get("ft_df_map") is not None:
        with c_b2:
            if st.button("🧹 Làm mới phiên (Xóa RAM)", use_container_width=True, key="wf_btn_clear_ram"):
                for k in ["ft_df_map", "ft_rows", "wf_scanned_items", "wf_scanned_df", "wf_res_match"]:
                    st.session_state.pop(k, None)
                st.rerun()

    if not active_source:
        st.info("💡 Vui lòng tải lên file Excel Sổ phụ ngân hàng ở trên để bắt đầu đối chiếu.")

    if btn_match_odoo and active_source:
        with st.spinner("Đang đọc sổ phụ và khớp nối Odoo / meInvoice (khoảng 3-5 giây)..."):
            rows = ft_invoice_matcher.parse_statement(active_source)
            df_map = ft_invoice_matcher.build_ft_invoice_mapping(rows, cfg)
            st.session_state["ft_df_map"] = df_map
            st.session_state["ft_rows"] = rows
            st.success(f"🎉 Đã bóc tách thành công {len(rows)} giao dịch ({len(df_map)} dòng đối chiếu hóa đơn)!")

    df_mapping = st.session_state.get("ft_df_map")
    ft_rows = st.session_state.get("ft_rows", [])

    if df_mapping is not None and not df_mapping.empty:
        total_tx = len(ft_rows)
        total_lines = len(df_mapping)

        # Phân tích thực tế cấp độ từng giao dịch (Lệnh chi ngân hàng)
        out_target_dir = st.session_state.get("wf_out_dir_input", default_out_dir)
        analysis = ft_invoice_matcher.analyze_transaction_status(ft_rows, df_mapping, out_target_dir)
        summary = analysis["summary"]

        cards = [
            theme.rich_metric_html(
                f"{summary['total_tx']:,}",
                "Tổng Lệnh Chi Sổ Phụ",
                f"Sổ phụ gốc MSB ({total_lines:,} dòng PO)",
                badge="Sổ phụ MSB",
                tone="info",
                i=0,
            ),
            theme.rich_metric_html(
                f"{summary['required_tx']:,}",
                "Cần Cung Cấp Hóa Đơn",
                f"Đã trừ {summary['internal_tx']} GD nội bộ / tạm ứng",
                badge="Mục tiêu hồ sơ",
                tone="purple",
                i=1,
            ),
            theme.rich_metric_html(
                f"{summary['completed_tx']} / {summary['required_tx']}",
                "Đã Đủ 100% Hóa Đơn",
                f"Đạt {summary['completed_pct']}% ({summary['completed_files']} file PDF chuẩn)",
                badge="Đã hoàn tất",
                tone="ok",
                i=2,
            ),
            theme.rich_metric_html(
                f"{summary['need_attention_tx']} / {summary['required_tx']}",
                "Chưa Đủ / Cần Bổ Sung",
                f"Chiếm {summary['need_attention_pct']}% ({summary['missing_tx']} chưa có + {summary['partial_tx']} thiếu 1 phần)",
                badge="Cần bổ sung",
                tone="warn",
                i=3,
            ),
            theme.rich_metric_html(
                f"{summary['total_output_files']:,}",
                "File PDF Đã Đổi Tên",
                "Tại thư mục Trả hóa đơn MSB-TC",
                badge="Kho xuất file",
                tone="default",
                i=4,
            ),
        ]
        st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)

        st.markdown(
            f"""
            <div style="background: rgba(16, 185, 129, 0.08); border-left: 4px solid #10B981; border-radius: 8px; padding: 0.75rem 1.2rem; margin-top: 0.8rem; margin-bottom: 1.2rem; font-size: 0.9rem;">
              <b>💡 Cơ cấu đối chiếu hồ sơ:</b> Tổng <b>{summary['total_tx']}</b> lệnh chi = <b>{summary['required_tx']}</b> lệnh chi mua hàng cần cung cấp HĐ (<b>{summary['completed_tx']}</b> đã đủ 100% + <b>{summary['need_attention_tx']}</b> cần bổ sung) + <b>{summary['internal_tx']}</b> lệnh chi nội bộ/tạm ứng (miễn trừ HĐ).
            </div>
            """,
            unsafe_allow_html=True,
        )

        # Hiển thị bảng xem trước & nút xuất Excel với 3 tab rõ ràng
        with st.expander("📋 Xem Báo Cáo & Danh Sách Giao Dịch Chi Tiết", expanded=False):
            tab_need, tab_full, tab_master = st.tabs([
                f"⚠️ Giao dịch Cần Bổ Sung Hóa Đơn ({summary['need_attention_tx']} lệnh chi)",
                f"✅ Giao dịch Đã Đủ 100% HĐ ({summary['completed_tx']} lệnh chi)",
                f"📋 Toàn bộ Bảng Kê Đối Chiếu Master ({total_lines} dòng)",
            ])

            with tab_need:
                df_miss = analysis["df_need_attention"]
                if not df_miss.empty:
                    c_dl_m, c_desc_m = st.columns([1.8, 2.2])
                    with c_dl_m:
                        excel_missing_bytes = excel_styler.export_formatted_missing_excel(df_miss, summary)
                        st.download_button(
                            label=f"💾 Tải Excel {len(df_miss)} Giao Dịch Cần Bổ Sung (Layout Chuẩn)",
                            data=excel_missing_bytes,
                            file_name="DANH_SACH_GIAO_DICH_CAN_BO_SUNG_HOA_DON.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="btn_dl_missing_step1",
                        )
                    with c_desc_m:
                        st.caption("💡 Danh sách định dạng chuẩn kèm thông tin DMH & hướng xử lý để gửi cho kế toán.")
                    st.markdown(theme.render_visual_table(df_miss, max_height="350px"), unsafe_allow_html=True)
                else:
                    st.success("🎉 Tuyệt vời! Toàn bộ các giao dịch mua hàng đều đã có đầy đủ hóa đơn.")

            with tab_full:
                df_comp = analysis["df_completed"]
                c_dl_c, c_desc_c = st.columns([1.8, 2.2])
                with c_dl_c:
                    excel_comp_bytes = excel_styler.export_formatted_completed_excel(df_comp, summary)
                    st.download_button(
                        label=f"💾 Tải Excel {len(df_comp)} Giao Dịch Đã Đủ 100% HĐ",
                        data=excel_comp_bytes,
                        file_name="DANH_SACH_GIAO_DICH_DA_DU_HOA_DON.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_dl_completed_step1",
                    )
                with c_desc_c:
                    st.caption(f"💡 Danh sách {len(df_comp)} giao dịch đã hoàn tất đầy đủ 100% hóa đơn PDF chuẩn.")
                st.markdown(theme.render_visual_table(df_comp, max_height="350px"), unsafe_allow_html=True)

            with tab_master:
                c_down, c_filter = st.columns([1.8, 2.2])
                with c_down:
                    merged_manifest_path = Path(r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC\output\BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx")
                    if not merged_manifest_path.exists():
                        merged_manifest_path = Path(r"D:\WEB_PORTAL\Hóa đơn đầu vào\Trả hóa đơn MSB-TC\output\BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx")
                    if merged_manifest_path.exists():
                        with open(merged_manifest_path, "rb") as mf:
                            merged_bytes = mf.read()
                        st.download_button(
                            label="⭐ 💾 Tải Bảng Kê Đối Chiếu Đầy Đủ (File Gộp 3 trong 1)",
                            data=merged_bytes,
                            file_name="BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="btn_dl_merged_manifest",
                        )
                    else:
                        excel_master_bytes = excel_styler.export_formatted_master_excel(df_mapping, summary)
                        st.download_button(
                            label="💾 Tải Excel Bảng Kê Master (Layout Chuẩn)",
                            data=excel_master_bytes,
                            file_name="BANG_KE_HOA_DON_THEO_MA_FT.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="btn_dl_master_step1",
                        )
                with c_filter:
                    status_options = ["Tất cả"] + sorted(list(df_mapping["Trạng thái đối chiếu"].unique()))
                    selected_status = st.selectbox("Lọc theo trạng thái đối chiếu:", status_options, key="wf_filter_status")

                df_view = df_mapping if selected_status == "Tất cả" else df_mapping[df_mapping["Trạng thái đối chiếu"] == selected_status]
                display_cols = ["STT", "Mã FT", "Ngày GD", "Số tiền chi (VND)", "Người hưởng", "Mã DMH", "Ký hiệu HĐ", "Số HĐ", "MST NCC", "Trạng thái đối chiếu", "Tên file HĐ chuẩn (Mã FT)"]
                st.markdown(theme.render_visual_table(df_view[display_cols], max_height="350px"), unsafe_allow_html=True)

    st.write("")
    st.write("---")

    # -------------------------------------------------------------------------
    # BƯỚC 2: QUÉT & KIỂM TRA HÓA ĐƠN TRÊN Ổ CHIA SẺ IT (NAS)
    # -------------------------------------------------------------------------
    st.markdown("### 2️⃣ Bước 2: Kiểm tra Hóa đơn trên Ổ chia sẻ IT (NAS)")
    
    invoices_dir = st.text_input(
        "Thư mục Ổ chia sẻ IT (NAS) chứa hóa đơn PDF:",
        value=default_dl_dir,
        key="wf_invoices_dir_input",
        help="Thư mục chia sẻ qua mạng nội bộ nơi bộ phận IT tự động đồng bộ hóa đơn meInvoice từ Odoo/MISA (mặc định: \\\\10.10.100.17\\ACC_INV\\BLIEN\\incoming).",
    )
    p_invoices = Path(invoices_dir)
    nas_exists = p_invoices.exists()

    df_mapping = st.session_state.get("ft_df_map")
    ft_rows = st.session_state.get("ft_rows", [])

    check_res = None
    cache_key = f"{invoices_dir}_{len(df_mapping)}" if df_mapping is not None else ""
    if nas_exists and df_mapping is not None and not df_mapping.empty:
        if st.session_state.get("nas_check_cache_key") != cache_key:
            check_res = ft_invoice_matcher.check_invoices_availability_on_nas(invoices_dir, df_mapping)
            st.session_state["nas_check_res"] = check_res
            st.session_state["nas_check_cache_key"] = cache_key
        else:
            check_res = st.session_state.get("nas_check_res")
    elif st.session_state.get("nas_check_res") and nas_exists:
        check_res = st.session_state["nas_check_res"]

    total_nas_pdfs = check_res["total_nas_pdfs"] if check_res else 0
    pdf_count = total_nas_pdfs

    if not nas_exists:
        st.error(f"❌ Không thể truy cập thư mục: `{invoices_dir}`. Vui lòng kiểm tra lại kết nối mạng nội bộ VPN / LAN tới máy chủ IT `10.10.100.17`.")
    else:
        f_cnt = check_res["found_count"] if check_res else 0
        t_cnt = check_res["total_invoices_needed"] if check_res else 0
        pct_val = f"{check_res['found_pct']}%" if check_res else "Chờ nạp Sổ phụ"
        m_cnt = check_res["missing_count"] if check_res else 0

        nas_cards = [
            theme.rich_metric_html(
                "Đang kết nối",
                "Ổ Chia Sẻ IT (NAS)",
                f"{total_nas_pdfs:,} file PDF sẵn sàng",
                badge="10.10.100.17",
                tone="ok",
                i=0,
            ),
            theme.rich_metric_html(
                f"{f_cnt} / {t_cnt}" if t_cnt > 0 else "0",
                "Đã Có Hóa Đơn Sẵn",
                f"Tỷ lệ đáp ứng: {pct_val}",
                badge="Sẵn sàng",
                tone="info" if f_cnt > 0 else "gray",
                i=1,
            ),
            theme.rich_metric_html(
                f"{m_cnt} đơn" if t_cnt > 0 else "0 đơn",
                "Còn Thiếu Hóa Đơn",
                "Tải bù qua tool Odoo" if m_cnt > 0 else "Đầy đủ 100%",
                badge="Cần bổ sung" if m_cnt > 0 else "Hoàn tất",
                tone="warn" if m_cnt > 0 else "ok",
                i=2,
            ),
        ]
        st.markdown(f'<div class="metrics">{"".join(nas_cards)}</div>', unsafe_allow_html=True)

        if check_res and check_res["missing_count"] > 0:
            st.markdown(
                f"""
                <div style="background: rgba(245, 158, 11, 0.08); padding: 0.9rem 1.2rem; border-radius: 8px; border-left: 4px solid #F59E0B; margin-top: 0.8rem; margin-bottom: 1rem;">
                  <b>💡 Phát hiện còn thiếu {check_res['missing_count']} hóa đơn trên ổ chia sẻ:</b><br>
                  • Bộ phận IT đã tích hợp công cụ tải hóa đơn tự động trực tiếp trên Odoo.<br>
                  • Bạn mở Odoo &rarr; vào menu <b>Kế toán > Hoá đơn điện tử > Lượt tải hoá đơn nền</b> (hoặc <b>Tải tệp hoá đơn (MeInvoice)</b>) để chọn kỳ tải bù các hóa đơn còn thiếu.<br>
                  • Sau khi tool IT hoàn tất tải về ổ shared, bấm <b>Kiểm tra lại</b> bên dưới để hệ thống cập nhật tức thì!
                </div>
                """,
                unsafe_allow_html=True,
            )
            c_recheck, c_dl_miss, _ = st.columns([1.2, 1.8, 1.5])
            with c_recheck:
                if st.button("🔄 Kiểm tra lại ổ chia sẻ", key="btn_recheck_nas", use_container_width=True):
                    st.session_state.pop("nas_check_res", None)
                    st.rerun()
            with c_dl_miss:
                if not check_res["df_missing_invoices"].empty:
                    df_miss_inv = check_res["df_missing_invoices"]
                    out_b = BytesIO()
                    with pd.ExcelWriter(out_b, engine="openpyxl") as wr:
                        cols_exp = [c for c in ["STT", "Mã FT", "Ngày GD", "Số tiền chi (VND)", "Người hưởng", "Mã DMH", "Ký hiệu HĐ", "Số HĐ", "MST NCC"] if c in df_miss_inv.columns]
                        df_miss_inv[cols_exp].to_excel(wr, index=False, sheet_name="Hoa_Don_Con_Thieu")
                    st.download_button(
                        label=f"💾 Tải Excel {len(df_miss_inv)} HĐ còn thiếu",
                        data=out_b.getvalue(),
                        file_name="DANH_SACH_HOA_DON_CON_THIEU_TREN_NAS.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_dl_missing_from_nas",
                    )
        elif check_res and check_res["total_invoices_needed"] > 0:
            st.success(f"🎉 Tuyệt vời! Đã tìm thấy đầy đủ {check_res['found_count']}/{check_res['total_invoices_needed']} (100%) hóa đơn trên ổ chia sẻ IT!")

    st.write("")
    st.write("---")

    # -------------------------------------------------------------------------
    # BƯỚC 3: TỰ ĐỘNG ĐỔI TÊN PDF THEO MÃ FT & MỞ THƯ MỤC
    # -------------------------------------------------------------------------
    st.markdown("### 3️⃣ Bước 3: Tự động đổi tên tệp PDF theo Mã FT")
    
    out_dir_val = st.text_input(
        "Thư mục xuất Hóa đơn đã đổi tên (<Mã_FT>.pdf):",
        value=default_out_dir,
        key="wf_output_dir_input",
        help="Hệ thống sẽ quét kho hóa đơn từ ổ chia sẻ IT và xuất file đổi tên theo Mã FT vào thư mục này.",
    )

    c_mode, _ = st.columns([3, 1])
    with c_mode:
        rn_mode_str = st.radio(
            "Phương thức xử lý tệp hóa đơn:",
            options=[
                "📋 Nhân bản (Sao chép - Giữ nguyên file gốc trên ổ chia sẻ IT)",
                "✂️ Di chuyển (Cut - Chuyển hẳn file sang thư mục Trả hóa đơn MSB-TC)",
            ],
            index=0,
            key="wf_rename_mode_choice",
            help="Nhân bản: an toàn tuyệt đối, giữ nguyên kho hóa đơn trên ổ chia sẻ IT. Di chuyển: chuyển hẳn tệp sang thư mục mới.",
        )
    rename_mode = "copy" if "Nhân bản" in rn_mode_str else "move"

    st.markdown(
        """
        <div style="background: rgba(14, 165, 233, 0.07); padding: 0.65rem 1rem; border-radius: 6px; border-left: 3px solid #0EA5E9; margin-bottom: 0.9rem; font-size: 0.88rem;">
          <b>⚡ Tự động phân loại theo tháng & Chống trùng lặp:</b><br>
          • File PDF sẽ được tự động lưu vào các thư mục con theo tháng (ví dụ: <code>Hóa đơn tháng 9</code>, <code>Hóa đơn tháng 10</code>...) theo ngày giao dịch.<br>
          • Khi quét hoặc xuất lại lần sau, hệ thống sẽ tự động <b>bỏ qua (skip) các đơn đã có sẵn</b> để không tốn thời gian và <b>chỉ bổ sung thêm những đơn chưa có</b>.
        </div>
        """,
        unsafe_allow_html=True,
    )

    def render_output_package_ui(key_suffix: str = "main"):
        out_dir_dedicated = os.path.join(out_dir_val, "output")
        p_out_ded = Path(out_dir_dedicated)
        if not p_out_ded.exists():
            return False

        pkg_saved = st.session_state.get("wf_output_pkg")
        bank_files = list(p_out_ded.glob("Bảng kê hóa đơn *.xlsx"))
        zip_files = list(p_out_ded.glob("Hoa_don_*.zip"))
        recon_file = p_out_ded / "BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx"

        if not (recon_file.exists() or bank_files or zip_files or pkg_saved):
            return False

        p_code = pkg_saved.get("period_code") if pkg_saved else (bank_files[0].stem.replace("Bảng kê hóa đơn ", "").replace(" - MSB", "") if bank_files else "T09.26")
        bf_name = pkg_saved.get("bank_excel_name") if pkg_saved else (bank_files[0].name if bank_files else f"Bảng kê hóa đơn {p_code} - MSB.xlsx")
        bf_path = pkg_saved.get("bank_excel_path") if pkg_saved else (str(bank_files[0]) if bank_files else os.path.join(out_dir_dedicated, bf_name))

        zf_name = pkg_saved.get("zip_name") if pkg_saved else (zip_files[0].name if zip_files else f"Hoa_don_{p_code}_MSB.zip")
        zf_path = pkg_saved.get("zip_path") if pkg_saved else (str(zip_files[0]) if zip_files else os.path.join(out_dir_dedicated, zf_name))

        rf_name = "BANG_KE_DOI_CHIEU_HOA_DON_MSB.xlsx"
        rf_path = str(recon_file)

        st.markdown(
            f"""
            <div style="background: rgba(14, 165, 233, 0.08); padding: 1.1rem 1.3rem; border-radius: 10px; border: 1px solid rgba(14, 165, 233, 0.35); margin-top: 1rem; margin-bottom: 1.2rem;">
              <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.65rem;">
                <span style="font-size: 1.12rem; font-weight: 700; color: #0284C7;">📦 TRỌN BỘ HỒ SƠ ĐẦU RA (OUTPUT) ĐÃ SẴN SÀNG</span>
                <span style="font-size: 0.85rem; color: #CBD5E1; background: rgba(255,255,255,0.08); padding: 0.2rem 0.6rem; border-radius: 4px;">Kỳ: <b>{p_code}</b> | Thư mục: <code>Trả hóa đơn MSB-TC\\output</code></span>
              </div>
              <div style="font-size: 0.88rem; line-height: 1.55; color: inherit;">
                <b>✉️ 1. Bộ chứng từ gửi Ngân hàng MSB (qua email):</b><br>
                • 📄 <b>{bf_name}</b>: Bảng kê hóa đơn theo đúng template của MSB (màu vàng, công thức chênh lệch =D-F).<br>
                • 📦 <b>{zf_name}</b>: File .zip nén toàn bộ các file PDF hóa đơn trong thư mục tháng để đính kèm email.<br>
                <b>🔍 2. Bảng kê đối chiếu nội bộ:</b><br>
                • 📋 <b>{rf_name}</b>: Bảng kê đối chiếu kết quả (phân loại ngắn gọn <code>1:1</code>, <code>1:N</code>, <code>N:1</code>, <code>Nội bộ</code>, <code>Chưa có</code>) dùng để theo dõi & kiểm soát.
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        c_p1, c_p2, c_p3, c_p4 = st.columns([1.3, 1.3, 1.4, 1.0])
        with c_p1:
            if os.path.exists(bf_path):
                with open(bf_path, "rb") as f_b:
                    b_data = f_b.read()
                st.download_button(
                    label=f"📄 Bảng kê MSB (Excel)\n({len(b_data)/1024:.0f} KB)",
                    data=b_data,
                    file_name=bf_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"btn_dl_pkg_msb_excel_{key_suffix}",
                    help="File Excel bảng kê theo đúng định dạng mẫu của ngân hàng MSB để gửi email",
                )
        with c_p2:
            if os.path.exists(zf_path):
                z_size_mb = os.path.getsize(zf_path) / (1024 * 1024)
                with open(zf_path, "rb") as f_z:
                    z_data = f_z.read()
                st.download_button(
                    label=f"📦 File nén HĐ (.zip)\n({z_size_mb:.1f} MB)",
                    data=z_data,
                    file_name=zf_name,
                    mime="application/zip",
                    use_container_width=True,
                    key=f"btn_dl_pkg_msb_zip_{key_suffix}",
                    help="File zip nén toàn bộ PDF hóa đơn của tháng để đính kèm email gửi ngân hàng MSB",
                )
        with c_p3:
            if os.path.exists(rf_path):
                with open(rf_path, "rb") as f_r:
                    r_data = f_r.read()
                st.download_button(
                    label=f"📋 Bảng kê Đối chiếu\n(1:1, 1:N, N:1)",
                    data=r_data,
                    file_name=rf_name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"btn_dl_pkg_recon_excel_{key_suffix}",
                    help="Bảng kê đối chiếu kết quả nội bộ gồm 3 sheets: Gộp, Chi tiết theo hóa đơn và Đối chiếu theo mã FT",
                )
        with c_p4:
            if st.button("📂 Mở Output", use_container_width=True, key=f"btn_open_pkg_out_dir_{key_suffix}", help=f"Mở thư mục {out_dir_dedicated} bằng Windows Explorer"):
                open_folder(Path(out_dir_dedicated))
        return True

    c_rn_btn, c_rn_pkg, c_rn_open = st.columns([2, 1.8, 1.2])
    with c_rn_btn:
        btn_rename = st.button(
            "🚀 Bắt đầu đổi tên Hóa đơn theo Mã FT",
            type="primary",
            use_container_width=True,
            disabled=df_mapping is None or df_mapping.empty,
            key="wf_btn_rename_action",
        )
    with c_rn_pkg:
        btn_gen_pkg = st.button(
            "📦 Đóng gói trọn bộ hồ sơ Output",
            use_container_width=True,
            disabled=df_mapping is None or df_mapping.empty,
            key="wf_btn_gen_pkg_action",
            help="Tạo và đóng gói 3 file: Bảng kê MSB.xlsx, File ZIP hóa đơn và Bảng kê đối chiếu vào thư mục Trả hóa đơn MSB-TC\\output",
        )
    with c_rn_open:
        if st.button("📂 Mở thư mục kết quả", use_container_width=True, key="wf_btn_open_folder"):
            open_folder(Path(out_dir_val))

    if btn_gen_pkg and df_mapping is not None and not df_mapping.empty:
        target_out_dir = os.path.join(out_dir_val, "output")
        with st.spinner("Đang đóng gói trọn bộ hồ sơ đầu ra (Bảng kê MSB, File ZIP, Bảng kê đối chiếu)..."):
            pkg_res = ft_invoice_matcher.export_complete_output_package(
                rows=ft_rows,
                df_mapping=df_mapping,
                base_output_folder=out_dir_val,
                dedicated_output_folder=target_out_dir,
            )
            st.session_state["wf_output_pkg"] = pkg_res
            st.success(f"🎉 Đã đóng gói thành công trọn bộ 3 tệp hồ sơ đầu ra trong thư mục `{target_out_dir}`!")
            render_output_package_ui("gen_pkg")
            open_folder(Path(target_out_dir))

    if btn_rename and df_mapping is not None and not df_mapping.empty:
        has_src = os.path.exists(invoices_dir) and (pdf_count > 0 or bool(check_res and check_res.get("total_nas_pdfs", 0) > 0))
        has_dst = os.path.exists(out_dir_val) and bool(ft_invoice_matcher.get_existing_output_pdfs(out_dir_val))

        if not has_src and not has_dst:
            st.error(f"Thư mục nguồn `{invoices_dir}` chưa có file PDF nào. Vui lòng kiểm tra lại ổ chia sẻ IT ở Bước 2.")
        else:
            with st.spinner("Đang quét đối chiếu, phân loại theo tháng và lọc bỏ qua các file đã có..."):
                res_match = ft_invoice_matcher.match_and_rename_invoices(
                    input_folder=invoices_dir,
                    output_folder=out_dir_val,
                    df_mapping=df_mapping,
                    mode=rename_mode,
                )

            # Tự động xuất trọn bộ hồ sơ đầu ra (Output)
            target_out_dir = os.path.join(out_dir_val, "output")
            with st.spinner("Đang đóng gói hồ sơ đầu ra gửi ngân hàng (Excel MSB, File ZIP, Excel đối chiếu)..."):
                pkg_res = ft_invoice_matcher.export_complete_output_package(
                    rows=ft_rows,
                    df_mapping=df_mapping,
                    base_output_folder=out_dir_val,
                    dedicated_output_folder=target_out_dir,
                )
                st.session_state["wf_output_pkg"] = pkg_res

            st.balloons()
            action_verb = "nhân bản & đổi tên" if rename_mode == "copy" else "di chuyển & đổi tên"

            # Phân tích tình trạng sau khi đổi tên
            analysis_s3 = ft_invoice_matcher.analyze_transaction_status(ft_rows, df_mapping, out_dir_val)
            summary_s3 = analysis_s3["summary"]

            n_new = res_match.get("newly_renamed_count", 0)
            n_skip = res_match.get("skipped_count", 0)
            n_org = res_match.get("organized_count", 0)
            m_folders = res_match.get("monthly_folders", [])
            folder_tags = ", ".join([f"<code>{f}</code>" for f in m_folders]) if m_folders else "<code>Thư mục gốc</code>"

            if n_new > 0 and n_skip > 0:
                summary_msg = f"🎉 Hoàn tất! Bổ sung mới **{n_new} file**, bỏ qua **{n_skip} file** đã có sẵn."
            elif n_new > 0:
                summary_msg = f"🎉 Hoàn tất! Đã {action_verb} thành công **{n_new} file** PDF mới."
            elif n_skip > 0:
                summary_msg = f"ℹ️ Đã kiểm tra: Toàn bộ **{n_skip} file** đã có sẵn trong các thư mục tháng, hệ thống tự động bỏ qua không cần sao chép lại!"
            else:
                summary_msg = f"ℹ️ Đã hoàn tất đối chiếu thư mục."

            if n_org > 0:
                summary_msg += f" Đã phân loại **{n_org} file** vào các thư mục tháng tương ứng."

            st.success(
                f"{summary_msg}<br>"
                f"📁 Phân loại theo tháng: {folder_tags}<br>"
                f"📊 Đã đáp ứng **{summary_s3['completed_tx']} / {summary_s3['required_tx']}** lệnh chi mua hàng (Đạt {summary_s3['completed_pct']}%)!",
            )

            # Hiển thị Trọn bộ hồ sơ Output ngay tại đây
            render_output_package_ui("rename")

            # Tự động kích hoạt mở thư mục Explorer
            open_folder(Path(out_dir_val))

            # 1. BỘ LỌC CÁC TRƯỜNG HỢP CHƯA CÓ / THIẾU HÓA ĐƠN (MỞ SẴN ĐỂ XỬ LÝ NGAY)
            df_need_att = analysis_s3["df_need_attention"]
            if not df_need_att.empty:
                with st.expander(f"⚠️ DANH SÁCH {len(df_need_att)} GIAO DỊCH CHƯA CÓ / THIẾU HÓA ĐƠN CẦN BỔ SUNG", expanded=True):
                    st.markdown(
                        f"""
                        <div style="background: rgba(239, 68, 68, 0.08); padding: 0.8rem 1.2rem; border-radius: 8px; border-left: 4px solid #EF4444; margin-bottom: 1rem;">
                          <b>⚠️ Tìm thấy {len(df_need_att)} giao dịch trên sổ phụ chưa có hoặc còn thiếu file hóa đơn PDF:</b><br>
                          • Gồm <b>{summary_s3['missing_tx']}</b> giao dịch chưa có file + <b>{summary_s3['partial_tx']}</b> giao dịch mới có 1 phần hóa đơn.<br>
                          • Bạn có thể bấm nút bên dưới để tải bảng kê Excel định dạng chuẩn này gửi cho kế toán xử lý (tạo Bill trên Odoo hoặc tải meInvoice các tháng tương ứng).
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                    c_dl_miss3, c_stat_miss3 = st.columns([1.8, 2.2])
                    with c_dl_miss3:
                        excel_missing_bytes3 = excel_styler.export_formatted_missing_excel(df_need_att, summary_s3)
                        st.download_button(
                            label=f"💾 Tải Excel {len(df_need_att)} Giao Dịch Cần Bổ Sung (Layout Chuẩn)",
                            data=excel_missing_bytes3,
                            file_name="DANH_SACH_GIAO_DICH_CAN_BO_SUNG_HOA_DON.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="btn_dl_missing_step3",
                        )
                    with c_stat_miss3:
                        st.caption("💡 Các lý do chính: PO chưa tạo Bill trên Odoo (31 GD) | HĐ xuất tháng 7, 8, 10 (17 GD) | HĐ nội bộ Odoo (6 GD).")

                    st.markdown(theme.render_visual_table(df_need_att, max_height="350px"), unsafe_allow_html=True)
            else:
                st.success("🎉 Chúc mừng! Đã có đầy đủ 100% hóa đơn cho toàn bộ các giao dịch mua hàng trên sổ phụ!")

            # 2. Danh sách các file mới bổ sung trong đợt này
            if res_match.get("renamed_files"):
                with st.expander(f"✅ Danh sách {len(res_match['renamed_files'])} file PDF mới bổ sung trong đợt này", expanded=False):
                    df_ren = pd.DataFrame([
                        {
                            "Tên file chuẩn mới (Mã FT)": r.get("renamed", ""),
                            "Thư mục tháng": r.get("subfolder", ""),
                            "Tên file gốc (meInvoice)": r.get("original", ""),
                            "Thư mục nguồn": str(Path(r.get("source_path", "")).parent.name or "Kho gốc"),
                        }
                        for r in res_match["renamed_files"]
                    ])
                    st.markdown(theme.render_visual_table(df_ren, max_height="300px"), unsafe_allow_html=True)

            # 3. Danh sách các file đã có sẵn (Tự động bỏ qua)
            if res_match.get("skipped_files"):
                with st.expander(f"⏭️ Danh sách {len(res_match['skipped_files'])} file đã có sẵn (Tự động bỏ qua không quét lại)", expanded=False):
                    df_skip = pd.DataFrame([
                        {
                            "Tên file (Mã FT)": r.get("target", ""),
                            "Thư mục tháng": r.get("subfolder", ""),
                            "Trạng thái": r.get("status", "Đã có sẵn"),
                        }
                        for r in res_match["skipped_files"]
                    ])
                    st.markdown(theme.render_visual_table(df_skip, max_height="300px"), unsafe_allow_html=True)

            # 4. Danh sách các file đã tự động phân loại vào thư mục tháng
            if res_match.get("organized_files"):
                with st.expander(f"📁 Danh sách {len(res_match['organized_files'])} file đã tự động phân loại vào thư mục tháng", expanded=False):
                    df_org = pd.DataFrame([
                        {
                            "Tên file (Mã FT)": r.get("target", ""),
                            "Thư mục tháng": r.get("subfolder", ""),
                            "Vị trí mới": str(r.get("path", "")),
                        }
                        for r in res_match["organized_files"]
                    ])
                    st.markdown(theme.render_visual_table(df_org, max_height="300px"), unsafe_allow_html=True)

            # 5. File chưa khớp trong kho meInvoice
            if res_match.get("unmatched_files"):
                with st.expander(f"ℹ️ {len(res_match['unmatched_files'])} file trong kho meInvoice chưa thuộc sổ phụ này", expanded=False):
                    st.caption("Các file này thuộc về các khoản thanh toán của tháng khác hoặc chưa phát sinh chi tiền trong sổ phụ này.")
                    st.write(res_match["unmatched_files"][:50])

    if not btn_rename and not btn_gen_pkg:
        render_output_package_ui("standby")

# =============================================================================
# TAB 2: QUÉT & TẢI HÓA ĐƠN MEINVOICE (ĐỘC LẬP)
# =============================================================================
with tab_standalone:
    st.markdown(
        """
        <div style="background: rgba(16, 185, 129, 0.06); padding: 0.8rem 1.2rem; border-radius: 8px; border-left: 4px solid #10B981; margin-bottom: 1rem;">
          <b>📥 Công cụ Tải hóa đơn meInvoice độc lập:</b><br>
          Dành cho nhu cầu tra cứu, lưu trữ và đóng gói hóa đơn định kỳ theo tháng/quý mà không gắn liền với việc đối chiếu ngân hàng.
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Cấu hình Token
    with st.expander(f"🔐 Cấu hình Token MISA meInvoice {'(✅ Đã kết nối)' if meinv_connected else '(⚠️ Chưa có Token)'}", expanded=not meinv_connected):
        if meinv_connected and meinv_user:
            st.markdown(
                f"""
                <div style="background: rgba(16, 185, 129, 0.12); padding: 0.8rem 1.2rem; border-radius: 8px; border-left: 4px solid #10B981; margin-bottom: 1rem;">
                  <b style="color: #10B981;">✅ Đã xác thực thành công tài khoản meInvoice:</b><br>
                  • Người dùng: <b>{meinv_user.get('FullName')}</b> (Email: <code>{meinv_user.get('Email')}</code>)<br>
                  • Mã số thuế: <b>{meinv_user.get('TaxCode')}</b> | Vai trò: <b>{meinv_user.get('RoleName', 'Kế toán')}</b>
                </div>
                """,
                unsafe_allow_html=True,
            )

        tok_inp = st.text_area(
            "Mã Token phiên làm việc (Bearer Token)",
            value=cur_token,
            help="Dán mã token được lấy từ trình duyệt sau khi đăng nhập app3.meinvoice.vn",
            key="tab2_input_token",
            height=75,
        )

        c_tb1, c_tb2, _ = st.columns([1.5, 1.5, 3])
        with c_tb1:
            if st.button("💾 Lưu Token này", type="primary", use_container_width=True, key="tab2_btn_save_tok"):
                clean_t = tok_inp.replace("Bearer ", "").strip()
                ok, msg = secrets_store.save_meinvoice_creds("0102110410", "kt1@bachlien.net", clean_t, default_dl_dir)
                if ok:
                    st.session_state.pop("_meinv_session_cache", None)
                    st.success("Đã ghi nhớ Token an toàn trên máy!")
                    st.rerun()
                else:
                    st.error(msg)
        with c_tb2:
            if st.button("🗑️ Quên Token", use_container_width=True, key="tab2_btn_forget_tok"):
                secrets_store.forget_meinvoice_creds()
                st.session_state.pop("_meinv_session_cache", None)
                st.info("Đã xóa token đã lưu.")
                st.rerun()

    # Bộ lọc thời gian
    st.markdown("### 📅 Bộ lọc kỳ hóa đơn & Thiết lập tải")
    today = dt.date.today()
    c_df1, c_df2 = st.columns([2.2, 1.8])
    with c_df1:
        c_q1, c_q2, c_q3 = st.columns(3)
        if c_q1.button("Tháng 9/2026", use_container_width=True, key="tab2_q_sep"):
            st.session_state["tab2_d_from"] = dt.date(2026, 9, 1)
            st.session_state["tab2_d_to"] = dt.date(2026, 9, 30)
            st.rerun()
        if c_q2.button("Tháng này (T10)", use_container_width=True, key="tab2_q_oct"):
            st.session_state["tab2_d_from"] = today.replace(day=1)
            st.session_state["tab2_d_to"] = today
            st.rerun()
        if c_q3.button("Quý 3/2026", use_container_width=True, key="tab2_q_q3"):
            st.session_state["tab2_d_from"] = dt.date(2026, 7, 1)
            st.session_state["tab2_d_to"] = dt.date(2026, 9, 30)
            st.rerun()

        d_from_v = st.session_state.get("tab2_d_from", dt.date(2026, 9, 1))
        d_to_v = st.session_state.get("tab2_d_to", dt.date(2026, 9, 30))

        c_f2, c_t2 = st.columns(2)
        with c_f2:
            from_d2 = st.date_input("Từ ngày", value=d_from_v, key="tab2_from_input")
        with c_t2:
            to_d2 = st.date_input("Đến ngày", value=d_to_v, key="tab2_to_input")

        scan_all2 = st.checkbox(
            "⚡ Quét toàn bộ hóa đơn trong kỳ (Không giới hạn số lượng)",
            value=True,
            key="tab2_scan_all",
            help="Tốc độ cực nhanh ~7 giây cho toàn bộ 3.100+ hóa đơn.",
        )
        if scan_all2:
            max_lim2 = 0
        else:
            max_lim2 = st.number_input("Số lượng tối đa:", min_value=50, max_value=20000, value=1000, step=100, key="tab2_max_lim")

    with c_df2:
        data_fmt2 = st.radio(
            "Định dạng hóa đơn tải về:",
            options=["PDF", "XML", "ALL"],
            format_func=lambda x: "PDF (Hóa đơn điện tử PDF)" if x == "PDF" else ("XML (Dữ liệu gốc XML)" if x == "XML" else "Cả PDF và XML (Đầy đủ)"),
            key="tab2_fmt_radio",
        )
        folder_v2 = st.text_input("Thư mục lưu trên máy tính:", value=default_dl_dir, key="tab2_folder_inp")

    if st.button("🔍 Quét danh sách hóa đơn", type="primary", disabled=not meinv_connected, key="tab2_btn_scan"):
        f_str2 = from_d2.strftime("%Y-%m-%d")
        t_str2 = to_d2.strftime("%Y-%m-%d")
        with st.spinner("Đang quét danh sách hóa đơn từ meInvoice..."):
            ok_s2, msg_s2, raw_it2, df_inv2 = client_meinv.search_invoices(
                f_str2, t_str2, max_records=max_lim2
            )
        if ok_s2:
            st.session_state["tab2_scan_res"] = {
                "df": df_inv2,
                "raw": raw_it2,
                "from_str": f_str2,
                "to_str": t_str2,
                "fmt": data_fmt2,
            }
            st.success(f"🎉 {msg_s2}")
        else:
            st.error(f"❌ {msg_s2}")

    # Hiển thị kết quả quét Tab 2
    res_t2 = st.session_state.get("tab2_scan_res")
    if res_t2 and not res_t2["df"].empty:
        df_i2 = res_t2["df"]
        raw_l2 = res_t2["raw"]
        tot_cnt2 = len(df_i2)
        tot_vnd2 = df_i2["Tổng tiền (VND)"].sum()
        unq_sel2 = df_i2["MST Người bán"].nunique()

        c_cards = [
            theme.rich_metric_html(f"{tot_cnt2:,}", "Hóa Đơn Đầu Vào", f"Kỳ {res_t2['from_str']} → {res_t2['to_str']}", badge="meInvoice", tone="info", i=0),
            theme.rich_metric_html(f"{tot_vnd2:,.0f} ₫", "Tổng Giá Trị", "Bao gồm thuế GTGT", badge="VND", tone="ok", i=1),
            theme.rich_metric_html(f"{unq_sel2:,}", "Nhà Cung Cấp", "Đối tác phát hành", badge="MST", tone="purple", i=2),
            theme.rich_metric_html(res_t2["fmt"], "Định Dạng Sẵn Sàng", f"Thư mục: {Path(folder_v2).name}", badge="Tải về", tone="gray", i=3),
        ]
        st.markdown(f'<div class="metrics">{"".join(c_cards)}</div>', unsafe_allow_html=True)

        c_tit2, c_clr2 = st.columns([3, 1.2])
        with c_tit2:
            st.markdown("### 📋 Danh sách hóa đơn chi tiết")
        with c_clr2:
            if st.button("🧹 Xóa kết quả quét (RAM)", use_container_width=True, key="tab2_btn_clear_ram"):
                st.session_state.pop("tab2_scan_res", None)
                st.rerun()
        c_s2, c_e2 = st.columns([3, 1.5])
        with c_s2:
            f_kw2 = st.text_input("🔎 Tìm nhanh theo tên NCC, MST hoặc Số HĐ:", key="tab2_kw_search")
        with c_e2:
            buf2 = BytesIO()
            with pd.ExcelWriter(buf2, engine="openpyxl") as wr2:
                df_i2.to_excel(wr2, index=False, sheet_name="DanhSach_HoaDon")
            st.write("")
            st.download_button("💾 Tải danh sách Excel", data=buf2.getvalue(), file_name=f"DANH_SACH_HD_{res_t2['from_str']}_{res_t2['to_str']}.xlsx", use_container_width=True, key="tab2_btn_dl_excel")

        df_show2 = df_i2
        if f_kw2:
            mask2 = (
                df_i2["Người bán / Nhà cung cấp"].astype(str).str.contains(f_kw2, case=False, na=False)
                | df_i2["MST Người bán"].astype(str).str.contains(f_kw2, case=False, na=False)
                | df_i2["Số HĐ"].astype(str).str.contains(f_kw2, case=False, na=False)
            )
            df_show2 = df_i2[mask2]

        disp_cols2 = ["STT", "Ký hiệu HĐ", "Số HĐ", "Ngày HĐ", "Người bán / Nhà cung cấp", "MST Người bán", "Tổng tiền (VND)", "Có PDF gốc", "Có XML"]
        st.markdown(theme.render_visual_table(df_show2[disp_cols2], max_height="350px"), unsafe_allow_html=True)

        st.markdown("### 🚀 Tiến hành tải hóa đơn")
        items_dl2 = raw_l2
        
        c_m2, c_b2 = st.columns([1.5, 2.5])
        with c_m2:
            dl_m2 = st.radio("Phạm vi tải:", options=["Tải theo từng lô (Batch chia theo STT)", "Tải theo khoảng STT tùy chỉnh", "Tải tất cả"], horizontal=False, key="tab2_dl_mode")
        
        if dl_m2 == "Tải theo từng lô (Batch chia theo STT)":
            c_bsz2, c_bsel2 = st.columns([1.5, 2.5])
            with c_bsz2:
                bs2 = st.selectbox("Kích thước mỗi lô:", options=[100, 200, 300, 500], index=1, key="tab2_bsz_sel")
            nb2 = (tot_cnt2 + bs2 - 1) // bs2
            b_opts2 = [f"Lô {i+1}: Từ HĐ số {i*bs2 + 1:,} đến {min((i+1)*bs2, tot_cnt2):,} ({min((i+1)*bs2, tot_cnt2) - i*bs2} HĐ)" for i in range(nb2)]
            with c_bsel2:
                sel_b2 = st.selectbox("Chọn đợt/lô tải:", options=range(nb2), format_func=lambda idx: b_opts2[idx], key="tab2_sel_batch")
                items_dl2 = raw_l2[sel_b2*bs2 : min((sel_b2+1)*bs2, tot_cnt2)]
        elif dl_m2 == "Tải theo khoảng STT tùy chỉnh":
            c_r2a, c_r2b = st.columns(2)
            with c_r2a:
                stt_s2 = st.number_input("Từ HĐ số (STT):", min_value=1, max_value=tot_cnt2, value=1, step=50, key="tab2_stt_s")
            with c_r2b:
                stt_e2 = st.number_input("Đến HĐ số (STT):", min_value=int(stt_s2), max_value=tot_cnt2, value=min(int(stt_s2) + 199, tot_cnt2), step=50, key="tab2_stt_e")
            items_dl2 = raw_l2[int(stt_s2) - 1 : int(stt_e2)]
            st.caption(f"Sẽ tải **{len(items_dl2):,}** hóa đơn (từ vị trí {stt_s2} đến {stt_e2}).")
        else:
            items_dl2 = raw_l2

        c_sk2, _ = st.columns([3, 1])
        with c_sk2:
            skip_exist_tab2 = st.checkbox("⚡ Bỏ qua các file đã tải sẵn trên máy (Tránh tải trùng và tăng tốc độ)", value=True, key="tab2_skip_existing")

        c_dla2, c_dlb2 = st.columns(2)
        with c_dla2:
            btn_disk2 = st.button(f"📥 Tải về thư mục máy tính ({len(items_dl2):,} HĐ)", type="primary", use_container_width=True, key="tab2_btn_disk")
        with c_dlb2:
            btn_zip2 = st.button(f"📦 Đóng gói file ZIP tải qua trình duyệt ({len(items_dl2):,} HĐ)", use_container_width=True, key="tab2_btn_zip")

        with st.expander("📧 Tùy chọn khác: Yêu cầu MISA gom nén toàn bộ gửi email (Chuẩn MISA Cloud)", expanded=False):
            c_ema, c_emb = st.columns([2.5, 1.5])
            with c_ema:
                em_tgt2 = st.text_input("Email nhận liên kết tải xuống:", value=meinv_user.get("Email", "kt1@bachlien.net") if meinv_user else "kt1@bachlien.net", key="tab2_em_tgt")
            with c_emb:
                mrg2 = st.radio("Cấu trúc file trong ZIP:", options=["Gộp tất cả vào 1 thư mục", "Mỗi hóa đơn 1 thư mục"], key="tab2_mrg_opt")
            if st.button("🚀 Gửi lệnh yêu cầu MISA đóng gói", use_container_width=True, key="tab2_btn_req_misa"):
                with st.spinner("Đang gửi yêu cầu tới máy chủ MISA..."):
                    ok_m2, msg_m2 = client_meinv.request_misa_export_email(
                        invoice_items=raw_l2,
                        email=em_tgt2,
                        file_type=1 if data_fmt2 == "ALL" else (2 if data_fmt2 == "PDF" else 3),
                        merge_folder=(mrg2 == "Gộp tất cả vào 1 thư mục"),
                    )
                if ok_m2:
                    st.success(f"🎉 {msg_m2}")
                else:
                    st.error(f"❌ {msg_m2}")

        if btn_disk2 or btn_zip2:
            p_bar2 = st.progress(0)
            stat_b2 = st.empty()
            def on_dl_prg2(cur, tot, msg):
                pct = int((cur / tot) * 100)
                p_bar2.progress(min(pct, 100))
                stat_b2.markdown(f"**{msg}** *(Tiến độ: {cur:,}/{tot:,})*")

            with st.spinner("Đang tải dữ liệu từ máy chủ meInvoice đa luồng an toàn..."):
                target_p2 = Path(folder_v2) if btn_disk2 else None
                res_b2 = client_meinv.download_invoices_batch(
                    invoice_items=items_dl2,
                    data_type=data_fmt2,
                    target_dir=target_p2,
                    create_zip=bool(btn_zip2),
                    max_workers=4,
                    delay_between_requests=0.04,
                    skip_existing=skip_exist_tab2,
                    progress_callback=on_dl_prg2,
                )
            p_bar2.progress(100)
            stat_b2.empty()

            if res_b2["success"]:
                st.balloons()
                msg_ok2 = f"🎉 Hoàn tất! Đã tải mới **{res_b2['downloaded']:,}** HĐ"
                if res_b2.get("skipped", 0) > 0:
                    msg_ok2 += f", bỏ qua **{res_b2['skipped']:,}** HĐ đã có sẵn"
                st.success(f"{msg_ok2} / Tổng yêu cầu {res_b2['total_requested']:,} HĐ.")
                if btn_disk2 and target_p2:
                    st.info(f"📁 Thư mục lưu trên máy: `{res_b2['target_dir']}`")
                    open_folder(target_p2)
                    if st.button("📂 Mở thư mục chứa hóa đơn", type="primary", use_container_width=True, key="tab2_btn_open_fl"):
                        open_folder(target_p2)
                if res_b2.get("zip_bytes"):
                    st.download_button(
                        label="💾 Bấm vào đây để tải file ZIP về máy ngay",
                        data=res_b2["zip_bytes"],
                        file_name=f"HoaDon_meInvoice_{res_t2['from_str']}_{res_t2['to_str']}_{data_fmt2}.zip",
                        mime="application/zip",
                        use_container_width=True,
                        key="tab2_btn_dl_zip",
                    )
