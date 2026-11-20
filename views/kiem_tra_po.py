# -*- coding: utf-8 -*-
"""Trang: nhập mã PO của lô -> đếm số đơn, trả dãy mã theo thứ tự, liệt kê note của mua hàng.

Bước kiểm tra chỉ đọc dữ liệu. Chỉ khi bấm "Hoàn tất & ghi ok" ở cuối trang, công cụ mới ghi lên Odoo.
"""
import re

import pandas as pd
import streamlit as st

from core import odoo_conn, odoo_po, theme


def md_escape(text):
    """Tránh ký tự trong note bị hiểu thành định dạng markdown / công thức."""
    return re.sub(r"([\\`*_\[\]#>~|$<])", r"\\\1", text)


theme.page_header("Kiểm tra ghi chú PO",
                  "Xem ghi chú của phòng mua hàng theo từng mã đơn mua hàng trên Odoo.")

with st.container(key="step_po"):
    theme.step(1, "Nhập danh sách mã PO", "Mỗi dòng một mã, hoặc cách nhau bằng dấu phẩy. Chỉ gõ số thì hệ thống tự thêm tiền tố DMH.")
    cfg = odoo_conn.status_line()
    with st.form("po_form", border=False):
        raw = st.text_area(
            "Mã PO", height=170, label_visibility="collapsed",
            placeholder="104164, 105196, 105211, 103905")
        submitted = st.form_submit_button("Kiểm tra", type="primary")

if submitted:
    for k in ("po_result", "po_done", "conn"):
        st.session_state.pop(k, None)
    codes, invalid, dup = odoo_po.parse_po_codes(raw)
    if not codes:
        st.session_state.pop("po_result", None)
        st.warning("Chưa có mã PO hợp lệ nào.")
    elif not cfg.complete:
        st.warning("Chưa có thông tin kết nối Odoo. Điền ở mục Kết nối Odoo trên thanh bên rồi bấm Kiểm tra lại.")
    else:
        try:
            with st.spinner("Đang đọc dữ liệu từ Odoo…"):
                uid, call, version = odoo_po.connect(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure)
                rows = odoo_po.lookup(call, uid, codes)
            st.session_state["po_result"] = {
                "rows": rows, "invalid": invalid, "dup": dup, "version": version}
            st.session_state["conn"] = (uid, call)
            st.session_state["run_id"] = st.session_state.get("run_id", 0) + 1
        except odoo_po.OdooError as e:
            st.session_state.pop("po_result", None)
            st.error(str(e))

res = st.session_state.get("po_result")
if res:
    rows = res["rows"]
    found = [r for r in rows if r["found"]]
    missing = [r for r in rows if not r["found"]]
    with_note = [r for r in found if r["notes"]]

    st.write("")
    with st.container(key="result"):
        st.markdown("## Kết quả kiểm tra")
        cards = [
            theme.metric_html(len(rows), "Tổng số đơn", "Sau khi bỏ mã trùng", "calm", 0, True),
            theme.metric_html(len(found), "Tìm thấy trên Odoo", "Đủ cả lô" if not missing else "Thiếu một số đơn", "calm" if not missing else "note", 1, True),
            theme.metric_html(len(missing), "Không tìm thấy", "Không có" if not missing else "Kiểm tra lại mã", "calm" if not missing else "look", 2, True),
            theme.metric_html(len(with_note), "Có note", "Không có note nào" if not with_note else "Đọc kỹ trước khi hoàn tất", "calm" if not with_note else "note", 3, True),
        ]
        st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)
        if res["dup"]:
            st.info(f"Đã bỏ {res['dup']} mã bị nhập trùng (giữ lần xuất hiện đầu tiên).")
        if res["invalid"]:
            st.warning("Bỏ qua giá trị không phải mã PO: " + ", ".join(res["invalid"]))

        st.subheader("Dãy mã PO theo thứ tự nhập")
        st.code(", ".join(odoo_po.short_code(r["code"]) for r in rows), language=None)
        if missing:
            st.error("Không tìm thấy trên Odoo: "
                     + ", ".join(odoo_po.short_code(r["code"]) for r in missing)
                     + ". Kiểm tra lại mã trên bản cứng.")
            st.caption("Dãy chỉ gồm các PO tìm thấy trên Odoo:")
            st.code(", ".join(odoo_po.short_code(r["code"]) for r in found), language=None)

        st.subheader("Note theo thứ tự")
        only_notes = st.checkbox("Chỉ hiện PO có note", value=False)
        cards_html = []
        for i, r in enumerate(rows, 1):
            if only_notes and not (r["found"] and r["notes"]):
                continue
            code_str = odoo_po.short_code(r["code"])
            pl_str = f'<span class="vpill purple">{md_escape(r["phan_loai"])}</span>' if r["phan_loai"] else ""
            
            if not r["found"]:
                card = (
                    f'<div class="po-card missing">'
                    f'<div class="po-header"><div class="po-title"><span class="code">{code_str}</span> <small style="color:#94A3B8;">#{i}</small></div>'
                    f'<span class="vpill red">⚠️ Không tìm thấy trên Odoo</span></div>'
                    f'</div>'
                )
            elif not r["notes"]:
                card = (
                    f'<div class="po-card no-note">'
                    f'<div class="po-header"><div class="po-title"><span class="code">{code_str}</span> <small style="color:#94A3B8;">#{i}</small> {pl_str}</div>'
                    f'<span class="vpill gray">Không có note</span></div>'
                    f'</div>'
                )
            else:
                n_items = []
                for n in r["notes"]:
                    who = md_escape(n["author"]) + (f" · {n['when']}" if n["when"] else "")
                    kind_pill = '<span class="vpill amber">' if n["kind"] == "Ghi chú" else ('<span class="vpill purple">' if n["kind"] == "Gửi tin" else '<span class="vpill cyan">')
                    kind_pill += f'{n["kind"]}</span>'
                    n_items.append(
                        f'<div class="note-item">'
                        f'<div class="note-meta">{kind_pill} <b>{who}</b></div>'
                        f'<div>{md_escape(n["text"])}</div>'
                        f'</div>'
                    )
                card = (
                    f'<div class="po-card has-note">'
                    f'<div class="po-header"><div class="po-title"><span class="code">{code_str}</span> <small style="color:#94A3B8;">#{i}</small> {pl_str}</div>'
                    f'<span class="vpill orange">Có {len(r["notes"])} note</span></div>'
                    f'{"".join(n_items)}'
                    f'</div>'
                )
            cards_html.append(card)

        if cards_html:
            st.markdown("".join(cards_html), unsafe_allow_html=True)
        else:
            st.write("Không có PO nào có note.")
        st.caption(f"Odoo {res['version']}. Note gồm Gửi tin, Ghi chú và ghi chú trong hoạt động; "
                   "không tính tin do chính tài khoản đang đăng nhập viết và các dòng thay đổi tự động.")

    # ---------------------------------------------------------------- hoàn tất
    st.write("")
    with st.container(key="step_done"):
        theme.step(2, "Hoàn tất trên Odoo", "Bước này ghi dữ liệu lên Odoo. Chỉ bấm khi đã đối chiếu bản cứng và note ở trên.")
        done = st.session_state.get("po_done")
        if done is None:
            to_complete = [r for r in found if r["act_ids"]]
            to_note = [r for r in found if not r["act_ids"]]
            st.write(f"- **{len(to_complete)}** đơn có hoạt động “Đề nghị thanh toán” gán cho bạn: "
                     "bấm **Hoàn tất**, phản hồi “ok”.")
            st.write(f"- **{len(to_note)}** đơn không có hoạt động chờ hoàn tất (chưa gán cho bạn, "
                     "hoặc đã bấm Hoàn tất từ trước): ghi **Ghi chú** “ok”."
                     + (" Gồm: " + ", ".join(odoo_po.short_code(r["code"]) for r in to_note)
                        if to_note else ""))
            if missing:
                st.write(f"- {len(missing)} đơn không tìm thấy trên Odoo: bỏ qua.")
            confirm = st.checkbox(
                "Tôi đã đối chiếu bản cứng và note ở trên, xác nhận hoàn tất.",
                key=f"confirm_{st.session_state.get('run_id', 0)}")
            nothing = not (to_complete or to_note)
            if st.button("Hoàn tất & ghi ok", type="primary", disabled=(not confirm) or nothing):
                conn = st.session_state.get("conn")
                if not conn:
                    st.error("Phiên làm việc đã hết, hãy bấm Kiểm tra lại.")
                else:
                    with st.spinner("Đang hoàn tất trên Odoo…"):
                        st.session_state["po_done"] = odoo_po.complete(conn[1], rows)
                    st.rerun()
        else:
            ok_n = sum(1 for d in done if d["done"])
            errs = [d for d in done if d["status"].startswith("LỖI")]
            st.success(f"Đã xử lý {ok_n}/{len(done)} đơn trên Odoo.")
            if errs:
                st.error("Các đơn bị lỗi, hãy xử lý tay: "
                         + ", ".join(odoo_po.short_code(d["code"]) for d in errs))
            df_done = pd.DataFrame([
                {"STT": i, "Mã PO": odoo_po.short_code(d["code"]), "Trạng thái": d["status"]}
                for i, d in enumerate(done, 1)
            ])
            st.markdown(theme.render_visual_table(df_done), unsafe_allow_html=True)
            st.caption("Muốn xử lý lô khác, dán mã mới và bấm Kiểm tra. "
                       "Không bấm Hoàn tất lại cho cùng một lô.")
