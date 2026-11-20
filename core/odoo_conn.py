# -*- coding: utf-8 -*-
"""Kết nối Odoo dùng chung cho mọi công cụ: nhập một lần ở thanh bên, các trang chỉ đọc lại.

Thứ tự ưu tiên khi mở phiên: thiết lập đã ghi nhớ trên máy > biến môi trường (cau_hinh.bat). Trong phiên, giá trị vừa lưu ở thanh bên
được giữ trong bộ nhớ của phiên đó (mất khi đóng tab), chỉ ghi ra đĩa khi bấm "Ghi nhớ trên máy này".
"""
import html
from dataclasses import asdict

import streamlit as st

from core import runner, secrets_store
from core.session import client_is_local


def current() -> runner.OdooCfg:
    ss = st.session_state
    if "odoo_cfg" not in ss:
        env = runner.odoo_defaults()
        if client_is_local():
            saved, key = secrets_store.load()
            user = saved.get("user") or env.user
        else:
            # Đồng nghiệp truy cập từ máy khác: chỉ kế thừa URL và DB, KHÔNG dùng chung user và key
            saved, _ = secrets_store.load()
            key = ""
            user = ""  # Bắt buộc người dùng nhập tài khoản Odoo của chính họ

        ss["odoo_cfg"] = asdict(runner.OdooCfg(
            url=saved.get("url") or env.url or "https://erp.vietmro.com",
            db=saved.get("db") or env.db or "vmoerp_prod",
            user=user,
            key=key,
            insecure=bool(saved.get("insecure", env.insecure))
        ))
    return runner.OdooCfg(**ss["odoo_cfg"])


def status_line():
    """Một dòng trạng thái cho các trang công cụ, thay cho việc bắt nhập lại thông tin."""
    cfg = current()
    if cfg.complete:
        st.markdown(f'<p class="meta">Kết nối Odoo: <b>{html.escape(cfg.user)}</b> tại {html.escape(cfg.url)}. '
                    'Muốn đổi, mở mục Kết nối Odoo ở thanh bên.</p>', unsafe_allow_html=True)
    else:
        st.info("Chưa có thông tin kết nối Odoo. Điền một lần ở mục Kết nối Odoo trên thanh bên, các công cụ sẽ dùng chung.")
    return cfg


def sidebar():
    cfg = current()
    can_save = secrets_store.can_persist() and client_is_local()
    chip = (f'<span class="chip ok">Odoo: {html.escape(cfg.user)}</span>' if cfg.complete
            else '<span class="chip no">Odoo: chưa kết nối</span>')
    st.markdown(f'<div class="chips" style="margin-top:1.2rem">{chip}</div>', unsafe_allow_html=True)
    with st.expander("Kết nối Odoo", expanded=not cfg.complete):
        with st.form("oc_form", border=False):
            url = st.text_input("Địa chỉ Odoo", value=cfg.url, key="oc_url")
            db = st.text_input("Database", value=cfg.db, key="oc_db")
            user = st.text_input("Email đăng nhập", value=cfg.user, key="oc_user")
            key = st.text_input("API key", type="password", key="oc_key",
                                placeholder="Đã có key, để trống nếu giữ nguyên" if cfg.key else "Dán API key Odoo")
            insecure = st.checkbox("Bỏ qua kiểm tra chứng chỉ HTTPS (chỉ mạng nội bộ)", value=cfg.insecure, key="oc_insecure")
            remember = st.checkbox("Ghi nhớ trên máy này", value=can_save and secrets_store.has_saved(), key="oc_remember",
                                   disabled=not can_save,
                                   help="Key được mã hóa theo tài khoản Windows của bạn, chỉ giải mã được trên máy này. "
                                        "Chỉ dùng được khi bạn thao tác ngay tại máy chạy công cụ.")
            if not client_is_local():
                st.caption("🔒 Bạn đang truy cập qua mạng LAN. Thông tin Odoo chỉ lưu trong phiên làm việc của bạn và tự xóa khi đóng tab.")
            c1, c2 = st.columns(2)
            save = c1.form_submit_button("Lưu", type="primary")
            forget = c2.form_submit_button("Quên")
        if save:
            new = runner.OdooCfg(url.strip(), db.strip(), user.strip(), (key or cfg.key).strip(), insecure)
            st.session_state["odoo_cfg"] = asdict(new)
            if remember and can_save:
                ok, err = secrets_store.save({"url": new.url, "db": new.db, "user": new.user, "insecure": new.insecure}, new.key)
                st.success("Đã lưu và ghi nhớ trên máy này." if ok else "Đã lưu cho phiên này. " + err)
            else:
                if can_save:
                    secrets_store.forget()
                st.success("Đã lưu cho phiên này, không ghi nhớ.")
        if forget:
            secrets_store.forget()
            env = runner.odoo_defaults()
            st.session_state["odoo_cfg"] = asdict(env)
            st.success("Đã xóa kết nối đã ghi nhớ.")
