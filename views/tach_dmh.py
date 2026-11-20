# -*- coding: utf-8 -*-
"""Giao diện Tách Phiếu Báo Nợ MSB theo mã DMH."""
import datetime as dt
import os
from pathlib import Path

import pandas as pd
import streamlit as st

from core import tach_dmh, theme

ss = st.session_state

BASE_OUT_DIR = Path(os.environ.get("TACH_DMH_OUT") or r"D:\Phiếu Báo Nợ")
IS_WINDOWS = os.name == "nt"
CAN_SAVE = IS_WINDOWS or bool(os.environ.get("TACH_DMH_OUT"))
CAN_OPEN = tach_dmh.can_open_folder() and os.environ.get("TACH_DMH_AUTO_OPEN", "1") != "0"

theme.page_header(
    "Tách phiếu báo nợ MSB",
    "Tách file PDF giấy báo nợ thành từng trang và đặt tên theo mã đơn mua hàng.",
)

# -----------------------------------------------------------------------------
# BƯỚC 1: CHỌN FILE VÀ CẤU HÌNH THƯ MỤC LƯU
# -----------------------------------------------------------------------------
with st.container(key="step_pdf"):
    theme.step(1, "Chọn file PDF giấy báo nợ", "Có thể chọn nhiều file cùng lúc. Các trang chuyển khoản nội bộ sẽ tự động được bỏ qua.")
    files = st.file_uploader(
        "File PDF giấy báo nợ MSB",
        type=["pdf"],
        accept_multiple_files=True,
        label_visibility="collapsed",
        key="td_files",
    )

    save = True
    target_out_dir = BASE_OUT_DIR

    if CAN_SAVE:
        st.markdown("##### 📁 Tùy chọn lưu vào thư mục máy tính:")
        save = st.checkbox(
            "Lưu bản sao vào thư mục máy tính (tự động mở & làm nổi thư mục khi hoàn tất)",
            value=True,
            key="td_save",
        )
        custom_dir = st.text_input(
            "Đường dẫn thư mục lưu:",
            value=str(BASE_OUT_DIR),
            key="td_custom_path",
            disabled=not save,
        )
        target_out_dir = Path(custom_dir)

st.write("")

# -----------------------------------------------------------------------------
# THỰC HIỆN TÁCH FILE
# -----------------------------------------------------------------------------
go = st.button("🚀 Bắt đầu tách file", type="primary", disabled=not files, key="td_go")
if not files:
    st.caption("💡 Hãy tải ít nhất một file PDF giấy báo nợ lên để bắt đầu.")

if go:
    used, exported, skipped, errors = set(), [], [], []
    bar = st.progress(0.0, text="Đang tách...")
    for fi, f in enumerate(files):
        def on_page(p, total, fi=fi, name=f.name):
            bar.progress((fi + p / max(total, 1)) / len(files), text=f"Đang tách {name}, trang {p}/{total}")
        try:
            ex, sk = tach_dmh.split_pdf(f.getvalue(), f.name, used, on_page)
            exported += ex
            skipped += sk
        except tach_dmh.PdfError as e:
            errors.append(str(e))
    bar.empty()

    saved_n, save_err = (0, "")
    opened, open_err = False, ""
    if save and exported:
        saved_n, save_err = tach_dmh.save_to_dir(exported, target_out_dir)
        if saved_n:
            opened, open_err = tach_dmh.open_folder(target_out_dir)

    zip_bytes = tach_dmh.make_zip(exported) if exported else b""

    ss["td_result"] = {
        "zip": zip_bytes,
        "exported": pd.DataFrame([{"File": e["file"], "Nguồn": e["source"], "Trang": e["page"], "Mã DMH": ", ".join(e["dmh"])} for e in exported]),
        "skipped": pd.DataFrame([{"Nguồn": s["source"], "Trang": s["page"], "Lý do": s["reason"]} for s in skipped]),
        "errors": errors,
        "saved": saved_n,
        "save_err": save_err,
        "saved_dir": str(target_out_dir) if save else "",
        "opened": opened,
        "open_err": open_err,
    }
    st.rerun()

# -----------------------------------------------------------------------------
# HIỂN THỊ KẾT QUẢ
# -----------------------------------------------------------------------------
res = ss.get("td_result")
if res is not None:
    st.write("")
    with st.container(key="result"):
        c_head_res, c_head_btn = st.columns([3, 1.2])
        with c_head_res:
            st.markdown("## Kết quả xử lý")
        with c_head_btn:
            if st.button("🧹 Làm mới / Tách đợt mới", use_container_width=True, key="td_reset_btn"):
                ss.pop("td_result", None)
                st.rerun()

        n_ok, n_skip = len(res["exported"]), len(res["skipped"])
        if n_ok:
            st.markdown(
                theme.banner_html("ok", f"Đã tách {n_ok} file thành công", "Tên file là mã DMH, nhiều mã trên cùng một trang nối bằng dấu gạch dưới."),
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                theme.banner_html("bad", "Chưa tách được file nào", "Xem lý do từng trang ở mục Trang bị bỏ qua bên dưới."),
                unsafe_allow_html=True,
            )

        cards = [
            theme.metric_html(n_ok, "File đã xuất", "Sẵn sàng tải về" if n_ok else "Chưa có file nào", "calm" if n_ok else "look", 0, True),
            theme.metric_html(n_skip, "Trang bị bỏ qua", "Không có trang nào bị bỏ" if not n_skip else "Nội bộ hoặc không có mã", "calm" if not n_skip else "note", 1, True),
            theme.metric_html(len(res["errors"]), "File lỗi", "Không có" if not res["errors"] else "Không mở được", "calm" if not res["errors"] else "look", 2, True),
        ]
        st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)

        for e in res["errors"]:
            st.error(e)

        if res["saved_dir"]:
            if res["save_err"]:
                st.warning(f"Lưu vào thư mục chưa trọn vẹn ({res['saved']} file đã lưu). {res['save_err']} Bạn vẫn tải được file ZIP bên dưới.")
            elif res["saved"]:
                st.success(f"🎉 Đã lưu **{res['saved']}** file vào thư mục: `{res['saved_dir']}`" + (" (Thư mục đã tự động mở và bật nổi lên màn hình)." if res.get("opened") else ""))

            c_act_res1, _ = st.columns([1.5, 2.5])
            with c_act_res1:
                if st.button("📂 Mở lại thư mục", key="td_open_btn", type="primary", use_container_width=True):
                    ok_open, err_open = tach_dmh.open_folder(Path(res["saved_dir"]))
                    if not ok_open:
                        st.warning(err_open)
                    else:
                        st.toast("Đã bật mở cửa sổ thư mục!")

            if res.get("open_err"):
                st.warning(res["open_err"])

        if n_ok:
            st.download_button(
                "💾 Tải tất cả file đã tách (ZIP)",
                res["zip"],
                file_name=f"phieu_bao_no_{dt.date.today():%Y%m%d}.zip",
                mime="application/zip",
            )
            st.markdown(theme.render_visual_table(res["exported"]), unsafe_allow_html=True)

        if n_skip:
            with st.expander(f"Trang bị bỏ qua ({n_skip})"):
                st.markdown(theme.render_visual_table(res["skipped"]), unsafe_allow_html=True)
