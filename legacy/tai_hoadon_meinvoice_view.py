# -*- coding: utf-8 -*-
"""Giao diện Tải Hóa Đơn Điện Tử Đầu Vào từ MISA meInvoice lên Streamlit.

[LƯU Ý QUAN TRỌNG / DEPRECATION NOTICE]
Trang này hiện KHÔNG đăng ký trong core/registry.py (TOOLS) vì toàn bộ logic quét và tải hóa đơn
đã được tích hợp trực tiếp vào views/khop_hoadon_ft.py (Tab 2: "Quét & Tải hóa đơn meInvoice độc lập").
File này được giữ lại làm bản tham chiếu độc lập hoặc chạy riêng nếu cần.

Hỗ trợ:
- Quét và xem trước danh sách hóa đơn đầu vào theo khoảng ngày.
- Tải hàng loạt hóa đơn PDF/XML/ZIP về thư mục máy tính.
- Đóng gói file ZIP tải trực tiếp qua trình duyệt.
- Tự động ghi nhớ Token bằng Windows DPAPI bảo mật.
- Kết nối liền mạch sang bước "Khớp hóa đơn theo mã FT".
"""
import datetime as dt
from io import BytesIO
import importlib
import os
from pathlib import Path

import pandas as pd
import streamlit as st

from core import meinvoice, pixel_icons, secrets_store, theme
from core.tach_dmh import open_folder

# -----------------------------------------------------------------------------
# 1. TIÊU ĐỀ TRANG
# -----------------------------------------------------------------------------
theme.page_header(
    "Tải hóa đơn meInvoice",
    "Tự động kết nối MISA meInvoice, quét danh sách và tải hàng loạt hóa đơn điện tử đầu vào (PDF / XML / ZIP).",
)

# -----------------------------------------------------------------------------
# 2. ĐỌC VÀ KHỞI TẠO CẤU HÌNH TÀI KHOẢN / TOKEN
# -----------------------------------------------------------------------------
saved_creds = secrets_store.load_meinvoice_creds()

if "meinvoice_token" not in st.session_state:
    st.session_state["meinvoice_token"] = saved_creds.get("token", "")
if "meinvoice_tax" not in st.session_state:
    st.session_state["meinvoice_tax"] = saved_creds.get("tax_code", "0102110410")
if "meinvoice_user" not in st.session_state:
    st.session_state["meinvoice_user"] = saved_creds.get("username", "bachlien@meinvoice.vn")
if "meinvoice_dir" not in st.session_state:
    st.session_state["meinvoice_dir"] = saved_creds.get("download_dir", r"D:\Users\nv404\Downloads\HoaDon_meInvoice")

cur_token = st.session_state.get("meinvoice_token", "").strip()
has_token = bool(cur_token)

# Khởi tạo client
client = meinvoice.MeInvoiceClient(token=cur_token, download_dir=Path(st.session_state["meinvoice_dir"]))
user_info = None
is_connected = False

if has_token:
    ok_conn, conn_msg = client.init_session()
    if ok_conn:
        user_info = client.user_info
        is_connected = True
    else:
        st.warning(f"⚠️ {conn_msg}")

# -----------------------------------------------------------------------------
# 3. KHU VỰC CẤU HÌNH TOKEN / ĐĂNG NHẬP
# -----------------------------------------------------------------------------
user_title = ""
if is_connected and user_info:
    user_title = f"(✅ Đã kết nối: {user_info.get('FullName')} - {user_info.get('TaxCode', '0102110410')})"
else:
    user_title = "(⚠️ Chưa có Token)"

with st.expander(f"🔐 Cấu hình Token MISA meInvoice {user_title}", expanded=not is_connected):
    if is_connected and user_info:
        st.markdown(
            f"""
            <div style="background: rgba(16, 185, 129, 0.12); padding: 0.8rem 1.2rem; border-radius: 8px; border-left: 4px solid #10B981; margin-bottom: 1rem;">
              <b style="color: #10B981;">✅ Đã xác thực thành công tài khoản meInvoice:</b><br>
              • Người dùng: <b>{user_info.get('FullName')}</b> (Email: <code>{user_info.get('Email')}</code>)<br>
              • Mã số thuế: <b>{user_info.get('TaxCode')}</b> | Vai trò: <b>{user_info.get('RoleName', 'Kế toán')}</b>
            </div>
            """,
            unsafe_allow_html=True,
        )

    tok_input = st.text_area(
        "Mã Token phiên làm việc (Bearer Token)",
        value=st.session_state["meinvoice_token"],
        help="Dán mã token được lấy từ trình duyệt sau khi đăng nhập app3.meinvoice.vn",
        key="input_token_val",
        height=75,
    )

    st.markdown(
        """
        <div style="background: rgba(56, 189, 248, 0.08); padding: 0.8rem 1rem; border-radius: 8px; border-left: 3px solid #38BDF8; font-size: 0.88rem; margin: 0.5rem 0 1rem 0;">
          <b>💡 Hướng dẫn lấy Token meInvoice F12 trong 10 giây:</b><br>
          1. Mở tab trình duyệt đang đăng nhập meInvoice: <a href="https://app3.meinvoice.vn" target="_blank" style="color: #38BDF8;">https://app3.meinvoice.vn</a><br>
          2. Nhấn phím <b>F12</b>, chọn tab <b>Network (Mạng)</b> -> nhấp vào nút lọc <b>Fetch/XHR</b>.<br>
          3. Bấm vào bất kỳ dòng nào như <code>search</code> hoặc <code>v2</code> -> chọn <b>Headers</b> -> kéo xuống <b>Request Headers</b>.<br>
          4. Copy chuỗi sau chữ <code>Authorization: Bearer ...</code> (bắt đầu bằng <code>eyJ...</code>) và dán vào ô trên.
        </div>
        """,
        unsafe_allow_html=True,
    )

    c_tok_btn1, c_tok_btn2, c_tok_sp = st.columns([1.5, 1.5, 3])
    with c_tok_btn1:
        if st.button("💾 Lưu Token này", type="primary", use_container_width=True):
            clean_tok = tok_input.replace("Bearer ", "").strip()
            st.session_state["meinvoice_token"] = clean_tok
            ok, msg = secrets_store.save_meinvoice_creds(
                st.session_state["meinvoice_tax"],
                st.session_state["meinvoice_user"],
                clean_tok,
                st.session_state["meinvoice_dir"],
            )
            if ok:
                st.success("Đã ghi nhớ Token an toàn trên máy!")
                st.rerun()
            else:
                st.error(msg)
    with c_tok_btn2:
        if st.button("🗑️ Quên Token", use_container_width=True):
            secrets_store.forget_meinvoice_creds()
            st.session_state["meinvoice_token"] = ""
            st.info("Đã xóa token đã lưu.")
            st.rerun()

st.write("")

# -----------------------------------------------------------------------------
# 4. CHỌN KHOẢNG THỜI GIAN & TÙY CHỌN TẢI
# -----------------------------------------------------------------------------
st.markdown("### 📅 Bộ lọc kỳ hóa đơn & Thiết lập tải")

today = dt.date.today()
first_day_cur_month = today.replace(day=1)
last_month_end = first_day_cur_month - dt.timedelta(days=1)
last_month_start = last_month_end.replace(day=1)

c_date_sel, c_opts = st.columns([2.2, 1.8])

with c_date_sel:
    c_q1, c_q2, c_q3 = st.columns(3)
    if c_q1.button("Tháng này", use_container_width=True):
        st.session_state["meinv_from_date"] = first_day_cur_month
        st.session_state["meinv_to_date"] = today
        st.rerun()
    if c_q2.button("Tháng trước", use_container_width=True):
        st.session_state["meinv_from_date"] = last_month_start
        st.session_state["meinv_to_date"] = last_month_end
        st.rerun()
    if c_q3.button("Quý 3/2026", use_container_width=True):
        st.session_state["meinv_from_date"] = dt.date(2026, 7, 1)
        st.session_state["meinv_to_date"] = dt.date(2026, 9, 30)
        st.rerun()

    d_from_val = st.session_state.get("meinv_from_date", dt.date(2026, 9, 1))
    d_to_val = st.session_state.get("meinv_to_date", dt.date(2026, 9, 30))

    c_f, c_t = st.columns(2)
    with c_f:
        from_date = st.date_input("Từ ngày", value=d_from_val, key="d_from_input")
    with c_t:
        to_date = st.date_input("Đến ngày", value=d_to_val, key="d_to_input")

    scan_all = st.checkbox(
        "⚡ Quét toàn bộ hóa đơn trong kỳ (Không giới hạn số lượng)",
        value=True,
        help="Tự động quét tất cả hóa đơn phát sinh trong khoảng thời gian đã chọn (kể cả 3.100 hay 10.000+ hóa đơn). meInvoice phản hồi cực nhanh chỉ ~9 giây cho 3.100 hóa đơn.",
    )
    if scan_all:
        max_limit = 0  # 0 nghĩa là quét toàn bộ không giới hạn
        st.caption("ℹ️ Đang bật chế độ quét toàn bộ hóa đơn. Hệ thống sẽ quét đủ 100% hóa đơn của kỳ này.")
    else:
        max_limit = st.number_input(
            "Số lượng hóa đơn tối đa cần quét:",
            min_value=50,
            max_value=20000,
            value=1000,
            step=100,
            help="Giới hạn số lượng hóa đơn lấy về nếu bạn chỉ muốn xem mẫu thử nghiệm.",
        )

with c_opts:
    data_fmt = st.radio(
        "Định dạng hóa đơn tải về:",
        options=["PDF", "XML", "ALL"],
        format_func=lambda x: "PDF (Hóa đơn điện tử PDF)" if x == "PDF" else ("XML (Dữ liệu gốc XML)" if x == "XML" else "Cả PDF và XML (Đầy đủ)"),
        horizontal=False,
    )
    folder_val = st.text_input(
        "Thư mục lưu trên máy tính:",
        value=st.session_state["meinvoice_dir"],
        help="Hóa đơn tải về sẽ tự động được giải nén vào thư mục này.",
    )
    if folder_val != st.session_state["meinvoice_dir"]:
        st.session_state["meinvoice_dir"] = folder_val

st.write("")

# -----------------------------------------------------------------------------
# 5. NÚT QUÉT DANH SÁCH HÓA ĐƠN
# -----------------------------------------------------------------------------
c_act1, c_act_sp = st.columns([1.8, 2.2])
with c_act1:
    btn_scan = st.button("🔍 Quét danh sách hóa đơn", type="primary", use_container_width=True, disabled=not is_connected)

if not is_connected:
    st.info("💡 Vui lòng dán và lưu Token meInvoice ở phần cấu hình phía trên để bắt đầu quét.")

if btn_scan and is_connected:
    f_str = from_date.strftime("%Y-%m-%d")
    t_str = to_date.strftime("%Y-%m-%d")

    scan_progress = st.empty()

    def on_scan_progress(cur, tot, msg):
        scan_progress.caption(f"⏳ {msg}")

    with st.spinner(f"Đang quét hóa đơn từ {f_str} đến {t_str}..."):
        ok, msg, raw_items, df_invoices = client.search_invoices(
            f_str, t_str, max_records=max_limit, progress_callback=on_scan_progress
        )

    scan_progress.empty()

    if ok:
        st.session_state["meinv_results"] = {
            "df": df_invoices,
            "raw": raw_items,
            "from_str": f_str,
            "to_str": t_str,
            "fmt": data_fmt,
        }
        st.success(f"🎉 {msg}")
    else:
        st.error(f"❌ {msg}")

# -----------------------------------------------------------------------------
# 6. HIỂN THỊ KẾT QUẢ QUÉT & TẢI HÓA ĐƠN
# -----------------------------------------------------------------------------
scan_data = st.session_state.get("meinv_results")

if scan_data and not scan_data["df"].empty:
    df_inv = scan_data["df"]
    raw_list = scan_data["raw"]
    total_count = len(df_inv)
    total_vnd = df_inv["Tổng tiền (VND)"].sum()
    unique_sellers = df_inv["MST Người bán"].nunique()

    # Thẻ số liệu phong cách hiện đại
    cards = [
        theme.rich_metric_html(
            f"{total_count:,}",
            "Hóa Đơn Đầu Vào",
            f"Kỳ {scan_data['from_str']} → {scan_data['to_str']}",
            badge="meInvoice",
            tone="info",
            i=0,
        ),
        theme.rich_metric_html(
            f"{total_vnd:,.0f} ₫",
            "Tổng Giá Trị Hóa Đơn",
            "Bao gồm thuế GTGT",
            badge="VND",
            tone="ok",
            i=1,
        ),
        theme.rich_metric_html(
            f"{unique_sellers:,}",
            "Nhà Cung Cấp",
            "Đối tác phát hành hóa đơn",
            badge="MST",
            tone="purple",
            i=2,
        ),
        theme.rich_metric_html(
            scan_data["fmt"],
            "Định Dạng Sẵn Sàng",
            f"Thư mục: {Path(st.session_state['meinvoice_dir']).name}",
            badge="Tải về",
            tone="gray",
            i=3,
        ),
    ]
    st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)

    st.write("")

    # Bảng xem trước danh sách hóa đơn
    st.markdown("### 📋 Danh sách hóa đơn chi tiết")
    c_search, c_export = st.columns([3, 1.5])
    with c_search:
        filter_kw = st.text_input("🔎 Tìm nhanh theo tên NCC, MST hoặc Số HĐ:", placeholder="Nhập từ khóa...")
    with c_export:
        excel_buf = BytesIO()
        with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
            df_inv.to_excel(writer, index=False, sheet_name="DanhSach_HoaDon_meInvoice")
        st.write("")
        st.download_button(
            "💾 Tải danh sách Excel",
            data=excel_buf.getvalue(),
            file_name=f"DANH_SACH_HOA_DON_{scan_data['from_str']}_{scan_data['to_str']}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    # Lọc DataFrame hiển thị
    if filter_kw:
        mask = (
            df_inv["Người bán / Nhà cung cấp"].astype(str).str.contains(filter_kw, case=False, na=False)
            | df_inv["MST Người bán"].astype(str).str.contains(filter_kw, case=False, na=False)
            | df_inv["Số HĐ"].astype(str).str.contains(filter_kw, case=False, na=False)
        )
        df_show = df_inv[mask]
    else:
        df_show = df_inv

    display_cols = ["STT", "Ký hiệu HĐ", "Số HĐ", "Ngày HĐ", "Người bán / Nhà cung cấp", "MST Người bán", "Tổng tiền (VND)", "Có PDF gốc", "Có XML"]
    st.markdown(theme.render_visual_table(df_show[display_cols], max_height="380px"), unsafe_allow_html=True)

    st.write("")
    st.write("")

    # -------------------------------------------------------------------------
    # 7. KHU VỰC THỰC HIỆN TẢI HÀNG LOẠT
    # -------------------------------------------------------------------------
    st.markdown("### 🚀 Tiến hành tải hóa đơn")
    st.caption("Hệ thống tải song song đa luồng (8 luồng), tự động chuyển đổi PDF chuẩn đối với các hóa đơn chỉ có XML.")

    items_to_download = raw_list
    if total_count > 500:
        c_mode, c_batch = st.columns([1.5, 2.5])
        with c_mode:
            dl_mode = st.radio(
                "Phạm vi tải:",
                options=["Tải tất cả", "Tải theo đợt (Batch 500 HĐ)"],
                horizontal=False,
            )
        if dl_mode == "Tải theo đợt (Batch 500 HĐ)":
            batch_size = 500
            num_batches = (total_count + batch_size - 1) // batch_size
            batch_options = [
                f"Đợt {i+1}: Từ HĐ số {i*batch_size + 1:,} đến {min((i+1)*batch_size, total_count):,} ({min((i+1)*batch_size, total_count) - i*batch_size} HĐ)"
                for i in range(num_batches)
            ]
            with c_batch:
                selected_batch_idx = st.selectbox(
                    "Chọn đợt tải:",
                    options=range(num_batches),
                    format_func=lambda idx: batch_options[idx],
                )
                start_i = selected_batch_idx * batch_size
                end_i = min((selected_batch_idx + 1) * batch_size, total_count)
                items_to_download = raw_list[start_i:end_i]

    dl_target_cnt = len(items_to_download)

    c_dl1, c_dl2 = st.columns(2)
    with c_dl1:
        btn_dl_disk = st.button(
            f"📥 Tải về thư mục máy tính ({dl_target_cnt:,} HĐ)",
            type="primary",
            use_container_width=True,
            help="Lưu trực tiếp vào ổ đĩa. Khuyên dùng cho số lượng lớn (3.000+ HĐ), cực nhanh và không tốn RAM.",
        )
    with c_dl2:
        btn_pack_zip = st.button(
            f"📦 Đóng gói file ZIP tải qua trình duyệt ({dl_target_cnt:,} HĐ)",
            use_container_width=True,
            help="Nén thành 1 file ZIP duy nhất để tải qua trình duyệt web.",
        )

    with st.expander("📧 Tùy chọn khác: Yêu cầu MISA gom nén toàn bộ gửi link về Email (Chuẩn MISA Cloud)", expanded=False):
        st.markdown(
            """
            <i>Khi số lượng hóa đơn rất lớn (hơn 3.000 HĐ), bạn có thể gửi lệnh để <b>máy chủ MISA tự chạy ngầm gom nén file ZIP trên Cloud của họ</b> (giống tính năng Tải hóa đơn hàng loạt trên web MISA). Sau khi MISA hoàn tất, link tải file ZIP sẽ được gửi thẳng về email.</i>
            """,
            unsafe_allow_html=True,
        )
        c_em1, c_em2 = st.columns([2.5, 1.5])
        with c_em1:
            default_em = (user_info.get("Email") if user_info and user_info.get("Email") else "kt1@bachlien.net")
            target_email = st.text_input("Email nhận liên kết tải xuống:", value=default_em, key="em_target_inp")
        with c_em2:
            merge_opt = st.radio("Cấu trúc file trong ZIP:", options=["Gộp tất cả vào 1 thư mục", "Mỗi hóa đơn 1 thư mục"], horizontal=False)

        btn_req_misa = st.button("🚀 Gửi lệnh yêu cầu MISA đóng gói", use_container_width=True)
        if btn_req_misa:
            with st.spinner("Đang gửi yêu cầu tới máy chủ MISA..."):
                ok_req, msg_req = client.request_misa_export_email(
                    invoice_items=raw_list,
                    email=target_email,
                    file_type=1 if data_fmt == "ALL" else (2 if data_fmt == "PDF" else 3),
                    merge_folder=(merge_opt == "Gộp tất cả vào 1 thư mục"),
                )
            if ok_req:
                st.success(f"🎉 {msg_req}")
            else:
                st.error(f"❌ {msg_req}")

    if btn_dl_disk or btn_pack_zip:
        progress_bar = st.progress(0)
        status_box = st.empty()

        def on_dl_progress(cur_idx, total_cnt, msg):
            pct = int((cur_idx / total_cnt) * 100)
            progress_bar.progress(min(pct, 100))
            status_box.markdown(f"**{msg}** *(Tiến độ: {cur_idx:,}/{total_cnt:,})*")

        with st.spinner("Đang tải dữ liệu từ máy chủ meInvoice đa luồng..."):
            target_p = Path(st.session_state["meinvoice_dir"]) if btn_dl_disk else None
            # Nếu lưu ra đĩa: create_zip=False để tiết kiệm RAM tối đa
            # Nếu nén ZIP: create_zip=True
            res = client.download_invoices_batch(
                invoice_items=items_to_download,
                data_type=data_fmt,
                target_dir=target_p,
                create_zip=bool(btn_pack_zip),
                max_workers=4,
                delay_between_requests=0.04,
                progress_callback=on_dl_progress,
            )

        progress_bar.progress(100)
        status_box.empty()

        if res["success"]:
            st.balloons()
            st.success(
                f"🎉 Hoàn tất! Đã tải thành công **{res['downloaded']:,} / {res['total_requested']:,}** hóa đơn ({len(res['saved_files']):,} file)."
            )

            if btn_dl_disk and target_p:
                st.info(f"📁 Thư mục lưu trên máy: `{res['target_dir']}`")
                open_folder(target_p)
                if st.button("📂 Mở thư mục chứa hóa đơn", type="primary", use_container_width=True):
                    open_folder(target_p)

            if res.get("zip_bytes"):
                st.download_button(
                    label="💾 Bấm vào đây để tải file ZIP về máy ngay",
                    data=res["zip_bytes"],
                    file_name=f"HoaDon_meInvoice_{scan_data['from_str']}_{scan_data['to_str']}_{data_fmt}.zip",
                    mime="application/zip",
                    use_container_width=True,
                )

            if res["errors"]:
                with st.expander(f"Các hóa đơn chưa tải được ({len(res['errors'])})", expanded=False):
                    for e in res["errors"]:
                        st.warning(e)

            # Nút chuyển tiếp nhanh sang Khớp FT
            st.markdown(
                """
                <div style="background: rgba(139, 92, 246, 0.1); padding: 1rem 1.2rem; border-radius: 8px; border-left: 4px solid #8B5CF6; margin-top: 1.5rem;">
                  <b style="color: #C084FC;">👉 Bước tiếp theo: Khớp hóa đơn theo mã FT ngân hàng</b><br>
                  Các file PDF vừa tải đã sẵn sàng trong thư mục. Bạn có thể chuyển sang công cụ <b>Khớp hóa đơn theo mã FT</b> để tự động bóc tách DMH từ sao kê ngân hàng và đổi tên các file này thành <code>&lt;Mã_FT&gt;.pdf</code> chuẩn chỉ!
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.write("")
            st.page_link("views/khop_hoadon_ft.py", label="🚀 Chuyển sang công cụ: Khớp hóa đơn theo mã FT", icon="📑")
        else:
            st.error("Không tải được hóa đơn nào. Vui lòng kiểm tra lại Token hoặc kết nối mạng.")
            if res["errors"]:
                st.write(res["errors"])

elif scan_data and scan_data["df"].empty:
    st.info(f"Không tìm thấy hóa đơn nào trong khoảng từ {scan_data['from_str']} đến {scan_data['to_str']}.")
