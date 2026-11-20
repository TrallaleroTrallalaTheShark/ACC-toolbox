# -*- coding: utf-8 -*-
"""Trang: Tra cứu Hợp đồng mua bán, Hợp đồng nguyên tắc & Lập bộ hồ sơ ngân hàng.

Chức năng chính:
1. Tra cứu Hợp đồng mua bán (HĐMB) & Đơn mua hàng (DMH) có dấu 2 bên theo mã DMH.
2. Tra cứu Hợp đồng nguyên tắc (HĐNT) theo Nhà cung cấp (Tên, Mã NCC hoặc MST).
3. Lọc chặt chẽ: Chỉ lấy hợp đồng thuộc Công ty Cổ phần Bách Liên (loại trừ HTECH).
4. Kiểm tra nhanh nội dung (Quick View): Bấm vào file là xem được ngay PDF (Iframe native),
   trích xuất nhanh Số HĐ/DMH, Ngày ký/lập, Bên bán, Bên mua, Giá trị, Dấu 2 bên.
5. Tự động lập Bộ hồ sơ chứng minh giao dịch thành công cho Ngân hàng (Bank Advance Pack):
   - Đóng gói ZIP 1-click TUYỆT ĐỐI CHỈ GỒM CÁC TỆP PDF (kèm Hóa đơn GTGT PDF thật), KHÔNG CÓ TỆP TXT.
"""

import base64
import html
import re
import sys
from pathlib import Path
from typing import Optional

import pandas as pd
import streamlit as st

if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

from core import contract_finder, odoo_conn, theme


def format_vnd(amount) -> str:
    """Định dạng số tiền VND."""
    try:
        val = float(amount or 0.0)
        return f"{val:,.0f} đ".replace(",", ".")
    except Exception:
        return "0 đ"


# Cache dữ liệu PDF trong phiên làm việc để không phải tải lại từ Odoo
if "pdf_cache" not in st.session_state:
    st.session_state["pdf_cache"] = {}


def get_cached_pdf(attachment_id: int, cfg) -> Optional[bytes]:
    """Lấy dữ liệu PDF từ cache hoặc tải từ Odoo."""
    if attachment_id in st.session_state["pdf_cache"]:
        return st.session_state["pdf_cache"][attachment_id]
    b = contract_finder.get_attachment_bytes(attachment_id, cfg=cfg)
    if b:
        st.session_state["pdf_cache"][attachment_id] = b
    return b


@st.dialog("🔍 Soi nhanh Tài liệu PDF", width="large")
def preview_universal_pdf_modal(
    file_name: str,
    pdf_bytes: Optional[bytes] = None,
    attachment_id: Optional[int] = None,
    local_path: Optional[str] = None,
    folder_name: str = "",
    cfg=None,
):
    """Hộp thoại kiểm tra nhanh mọi tệp PDF (Odoo, Máy tính, hoặc Upload) và trích xuất thông số cốt lõi."""
    if not pdf_bytes:
        if attachment_id:
            with st.spinner("Đang tải dữ liệu PDF từ Odoo..."):
                pdf_bytes = get_cached_pdf(attachment_id, cfg)
        elif local_path:
            p = Path(local_path)
            if p.exists():
                with open(p, "rb") as f:
                    pdf_bytes = f.read()

    if not pdf_bytes:
        st.error("Không thể tải nội dung tệp này. Vui lòng kiểm tra lại đường dẫn hoặc kết nối Odoo.")
        return

    # Trích xuất nhanh thông số từ PDF
    meta = contract_finder.extract_contract_quick_meta(pdf_bytes)

    doc_type_lbl = meta.get("doc_type", "Tài liệu thương mại")
    st.markdown(f"### 📄 {file_name}")
    st.caption(f"📌 Phân loại: **{doc_type_lbl}** | 📁 Vị trí: `{folder_name or 'Nội bộ'}` | 📏 Dung lượng: `{len(pdf_bytes)/1024:,.1f} KB` | 📑 Số trang: `{meta.get('page_count', 1)}`")

    # Card tóm tắt nhanh điều khoản chứng từ
    badge_party = "🟢 Chuẩn Bách Liên (MST 0102110410)" if meta.get("is_bach_lien") else ("🔴 Thuộc HTECH" if meta.get("is_htech") else "🟡 Chưa rõ chủ thể")
    stamp_badge = " | 🖋️ Dấu 2 bên: <b>Đủ chữ ký & con dấu</b>" if meta.get("has_two_parties_sign") else ""

    st.markdown(f"""
    <div style="background: rgba(15, 23, 42, 0.7); border: 1px solid rgba(255, 255, 255, 0.12); border-radius: 10px; padding: 14px 18px; margin-bottom: 14px;">
        <div style="display: flex; justify-content: space-between; margin-bottom: 8px;">
            <span style="color: #94A3B8;">Số chứng từ/HĐ: <b style="color: #38BDF8;">{html.escape(meta.get('contract_no', ''))}</b></span>
            <span style="color: #94A3B8;">Ngày lập/ký: <b style="color: #F8FAFC;">{html.escape(meta.get('date', ''))}</b></span>
            <span><b>{badge_party}</b>{stamp_badge}</span>
        </div>
        <div style="display: flex; gap: 20px; font-size: 0.92rem; border-top: 1px solid rgba(255,255,255,0.08); padding-top: 8px;">
            <div style="flex: 1;">
                <span style="color: #94A3B8;">🏢 Bên bán (Bên A):</span><br>
                <b style="color: #F8FAFC;">{html.escape(meta.get('seller', ''))}</b><br>
                <small style="color: #CBD5E1;">MST: {meta.get('seller_vat') or 'Chưa rõ'} | Đại diện: {meta.get('seller_rep') or 'Chưa rõ'}</small>
            </div>
            <div style="flex: 1;">
                <span style="color: #94A3B8;">🏛️ Bên mua (Bên B):</span><br>
                <b style="color: #10B981;">{html.escape(meta.get('buyer', ''))}</b><br>
                <small style="color: #CBD5E1;">MST: {meta.get('buyer_vat') or '0102110410'} | Đại diện: {meta.get('buyer_rep') or 'Chưa rõ'}</small>
            </div>
            <div style="flex: 1;">
                <span style="color: #94A3B8;">💰 Tổng tiền / Giá trị:</span><br>
                <b style="color: #F59E0B; font-size: 1.05rem;">{meta.get('total_amount', 'Chưa rõ')}</b>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # Iframe xem PDF trực tiếp
    b64_pdf = base64.b64encode(pdf_bytes).decode("utf-8")
    pdf_html = f'<iframe src="data:application/pdf;base64,{b64_pdf}#toolbar=1&navpanes=1" width="100%" height="650" type="application/pdf" style="border-radius:10px; border:1px solid rgba(255,255,255,0.15);"></iframe>'
    st.markdown(pdf_html, unsafe_allow_html=True)

    st.write("")
    col_dl, col_space = st.columns([1, 1])
    with col_dl:
        st.download_button(
            "📥 Tải tệp PDF này về máy",
            data=pdf_bytes,
            file_name=file_name,
            mime="application/pdf",
            type="primary",
            use_container_width=True
        )


theme.page_header(
    "Tra cứu Hợp đồng & Hồ sơ NH",
    "Tìm HĐMB theo DMH, HĐNT theo NCC và tự động gom hồ sơ chứng minh trả trước cho ngân hàng (chuẩn Bách Liên)."
)

cfg = odoo_conn.status_line()

# Custom CSS cho giao diện tra cứu hợp đồng
st.markdown("""
<style>
.contract-card {
    background: linear-gradient(135deg, rgba(19, 27, 46, 0.65) 0%, rgba(15, 23, 42, 0.50) 100%) !important;
    backdrop-filter: blur(20px) saturate(180%) !important;
    -webkit-backdrop-filter: blur(20px) saturate(180%) !important;
    border: 1px solid rgba(255, 255, 255, 0.12) !important;
    border-radius: 12px;
    padding: 16px 20px;
    margin-bottom: 16px;
    box-shadow: 0 8px 24px rgba(0, 0, 0, 0.3);
}
.contract-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    border-bottom: 1px solid rgba(255, 255, 255, 0.08);
    padding-bottom: 10px;
    margin-bottom: 12px;
}
.badge-bl {
    background: rgba(16, 185, 129, 0.2);
    color: #10B981;
    border: 1px solid rgba(16, 185, 129, 0.4);
    padding: 4px 10px;
    border-radius: 6px;
    font-size: 0.82rem;
    font-weight: 600;
}
.badge-htech {
    background: rgba(239, 68, 68, 0.2);
    color: #EF4444;
    border: 1px solid rgba(239, 68, 68, 0.4);
    padding: 4px 10px;
    border-radius: 6px;
    font-size: 0.82rem;
    font-weight: 600;
}
.badge-warn {
    background: rgba(245, 158, 11, 0.2);
    color: #F59E0B;
    border: 1px solid rgba(245, 158, 11, 0.4);
    padding: 4px 10px;
    border-radius: 6px;
    font-size: 0.82rem;
    font-weight: 600;
}
.doc-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 8px 12px;
    border-radius: 8px;
    background: rgba(255, 255, 255, 0.03);
    margin-bottom: 8px;
    border: 1px solid rgba(255, 255, 255, 0.05);
}
</style>
""", unsafe_allow_html=True)

tab_hdmb, tab_hdnt, tab_bank = st.tabs([
    "🔍 Tra cứu HĐMB theo DMH",
    "📑 Tra cứu HĐNT theo NCC",
    "🏦 Hồ sơ Ngân hàng (Đơn trả trước / Cọc)"
])

# ==============================================================================
# TAB 1: TRA CỨU HỢP ĐỒNG MUA BÁN THEO MÃ DMH
# ==============================================================================
with tab_hdmb:
    theme.step(1, "Nhập danh sách mã DMH", "Nhập 1 mã hoặc nhiều mã (cách nhau bởi dấu phẩy, khoảng trắng hoặc xuống dòng).")
    with st.form("form_search_hdmb", border=False):
        c1, c2 = st.columns([4, 1])
        po_input = c1.text_area(
            "Mã Đơn mua hàng (DMH)",
            value="",
            placeholder="Ví dụ: DMH103635, DMH103646, DMH92565, 102954...",
            height=90,
            label_visibility="collapsed"
        )
        c_check1, c_check2 = st.columns([3, 1])
        bl_only_hdmb = c_check1.checkbox(
            "Chỉ lấy hợp đồng Bách Liên (loại trừ HTECH & bên thứ 3)",
            value=True,
            key="cb_bl_hdmb"
        )
        submit_hdmb = c2.form_submit_button("🔍 Tìm hợp đồng", type="primary", use_container_width=True)

    if submit_hdmb:
        if not po_input.strip():
            st.warning("Vui lòng nhập ít nhất một mã Đơn mua hàng (DMH).")
        elif not cfg.complete:
            st.warning("Chưa có thông tin kết nối Odoo. Vui lòng cấu hình ở thanh bên.")
        else:
            po_list = re.split(r"[,\s;]+", po_input.strip())
            po_list = [p for p in po_list if p]
            with st.spinner(f"Đang quét hợp đồng mua bán & DMH có dấu cho {len(po_list)} mã..."):
                try:
                    res_hdmb = contract_finder.search_purchase_contracts(
                        po_list,
                        cfg=cfg,
                        bach_lien_only=bl_only_hdmb
                    )
                    st.session_state["res_hdmb"] = res_hdmb
                except Exception as e:
                    st.error(f"Lỗi tra cứu: {e}")

    res_hdmb = st.session_state.get("res_hdmb")
    if res_hdmb:
        total_pos = len(res_hdmb)
        total_found = sum(1 for r in res_hdmb if r["documents"])
        total_missing = total_pos - total_found

        cards = [
            theme.metric_html(total_pos, "Tổng số đơn", "Danh sách đã nhập", "calm", 0, True),
            theme.metric_html(total_found, "Có chứng từ", "Đã tìm thấy file PDF", "calm" if total_found else "look", 1, True),
            theme.metric_html(total_missing, "Chưa có chứng từ", "Cần bổ sung file", "calm" if not total_missing else "note", 2, True),
        ]
        st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)
        st.write("")

        for r in res_hdmb:
            po_code = r["po_code"]
            po_info = r.get("po_info")
            p_name = r.get("partner_name") or "Chưa rõ"
            docs = r.get("documents", [])

            with st.container():
                st.markdown(f"""
                <div class="contract-card">
                    <div class="contract-header">
                        <div>
                            <span style="font-size: 1.15rem; font-weight: 700; color: #38BDF8;">📋 {po_code}</span>
                            <span style="color: #94A3B8; margin-left: 12px;">{html.escape(p_name)}</span>
                        </div>
                        <div>
                            {'<span class="badge-bl">Đã có ' + str(len(docs)) + ' file PDF</span>' if docs else '<span class="badge-warn">Chưa có file</span>'}
                        </div>
                    </div>
                """, unsafe_allow_html=True)

                if po_info:
                    amt = po_info.get("amount_total") or 0.0
                    note = po_info.get("notes") or "Không có ghi chú"
                    term = po_info.get("payment_term_id")[1] if po_info.get("payment_term_id") else "Mặc định"
                    st.caption(f"💰 Giá trị: **{format_vnd(amt)}** | 📅 Ngày đặt: **{po_info.get('date_order', '')[:10]}** | 📜 ĐKTT: **{term}**")
                    if note and note != "Không có ghi chú":
                        st.caption(f"📝 Ghi chú: *{note}*")

                if docs:
                    for idx, d in enumerate(docs):
                        badge_cls = "badge-bl" if d.get("is_bach_lien") else "badge-htech"
                        c_d1, c_d2 = st.columns([4, 1])
                        with c_d1:
                            st.markdown(f"**📄 {d['file_name']}** <span class='{badge_cls}'>{d.get('party_status')}</span>", unsafe_allow_html=True)
                            st.caption(f"📁 Vị trí: {d['folder']} | 📏 {d['file_size']/1024:,.1f} KB | 📅 {d['create_date'][:16]}")

                        with c_d2:
                            if st.button("👁️ Soi nhanh", key=f"btn_check_hdmb_{po_code}_{idx}", type="primary", use_container_width=True):
                                preview_universal_pdf_modal(
                                    file_name=d["file_name"],
                                    attachment_id=d.get("attachment_id"),
                                    local_path=d.get("local_path"),
                                    folder_name=d.get("folder", ""),
                                    cfg=cfg,
                                )
                else:
                    st.info(f"Không tìm thấy file hợp đồng mua bán hoặc Đơn mua hàng có dấu nào cho {po_code} trên Odoo và máy tính.")

                st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# TAB 2: TRA CỨU HỢP ĐỒNG NGUYÊN TẮC THEO NHÀ CUNG CẤP
# ==============================================================================
with tab_hdnt:
    theme.step(1, "Nhập thông tin Nhà cung cấp", "Hỗ trợ tìm theo Mã NCC (vd: NCC4862), Tên viết tắt (CPT, NĂNG LƯỢNG XANH), hoặc MST.")
    with st.form("form_search_hdnt", border=False):
        c_q, c_b = st.columns([4, 1])
        partner_query = c_q.text_input(
            "Từ khóa NCC",
            placeholder="Ví dụ: NCC4862, CPT, NĂNG LƯỢNG XANH, LOGARIT, 0109879269...",
            label_visibility="collapsed"
        )
        c_c1, c_c2 = st.columns([3, 1])
        bl_only_hdnt = c_c1.checkbox(
            "Chỉ lấy HĐNT Bách Liên (loại trừ HTECH & bên thứ 3)",
            value=True,
            key="cb_bl_hdnt"
        )
        submit_hdnt = c_b.form_submit_button("🔍 Tìm HĐNT", type="primary", use_container_width=True)

    if submit_hdnt:
        if not partner_query.strip():
            st.warning("Vui lòng nhập tên, mã NCC hoặc mã số thuế.")
        elif not cfg.complete:
            st.warning("Chưa có thông tin kết nối Odoo. Vui lòng cấu hình ở thanh bên.")
        else:
            with st.spinner(f"Đang quét Hợp đồng nguyên tắc cho '{partner_query.strip()}'..."):
                try:
                    res_hdnt = contract_finder.search_framework_contracts(
                        partner_query,
                        cfg=cfg,
                        bach_lien_only=bl_only_hdnt
                    )
                    st.session_state["res_hdnt"] = res_hdnt
                except Exception as e:
                    st.error(f"Lỗi tra cứu: {e}")

    res_hdnt = st.session_state.get("res_hdnt")
    if res_hdnt:
        p_obj = res_hdnt.get("partner")
        contracts = res_hdnt.get("contracts", [])

        st.write("")
        if p_obj:
            st.markdown(f"""
            <div class="contract-card">
                <div class="contract-header">
                    <div>
                        <span style="font-size: 1.15rem; font-weight: 700; color: #10B981;">🏢 {html.escape(p_obj.get('name', ''))}</span>
                        <span style="color: #94A3B8; margin-left: 12px;">Mã: <b>{p_obj.get('ref') or 'N/A'}</b> | MST: <b>{p_obj.get('vat') or 'N/A'}</b></span>
                    </div>
                    <div>
                        <span class="badge-bl">Tìm thấy {len(contracts)} văn bản</span>
                    </div>
                </div>
            """, unsafe_allow_html=True)
        else:
            st.info(f"Kết quả quét tài liệu theo từ khóa: **{res_hdnt.get('query')}**")

        if contracts:
            for idx, c in enumerate(contracts):
                badge_cls = "badge-bl" if c.get("is_bach_lien") else "badge-htech"
                c_c1, c_c2 = st.columns([4, 1])
                with c_c1:
                    st.markdown(f"**📜 {c['file_name']}** <span class='{badge_cls}'>{c.get('party_status')}</span>", unsafe_allow_html=True)
                    st.caption(f"📁 Thư mục: {c['folder']} | 📏 {c['file_size']/1024:,.1f} KB | 📅 {c['create_date'][:16]}")

                with c_c2:
                    if st.button("👁️ Soi nhanh", key=f"btn_check_hdnt_{idx}", type="primary", use_container_width=True):
                        preview_universal_pdf_modal(
                            file_name=c["file_name"],
                            attachment_id=c.get("attachment_id"),
                            folder_name=c.get("folder", ""),
                            cfg=cfg,
                        )
        else:
            st.warning("Không tìm thấy hợp đồng nguyên tắc nào phù hợp trên Odoo.")

        if p_obj:
            st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# TAB 3: BỘ HỒ SƠ NGÂN HÀNG CHO ĐƠN TRẢ TRƯỚC / CỌC (BANK ADVANCE PACK)
# ==============================================================================
with tab_bank:
    st.markdown("""
    > 💡 **Quy định giải ngân đơn trả trước / cọc**: Đối với các đơn hàng không công nợ hoặc cọc (30%, 50%...), ngân hàng yêu cầu doanh nghiệp chứng minh cơ sở thanh toán và lịch sử giao dịch thành công bằng 4 chứng từ:
    > 1. **Cơ sở thanh toán đơn hiện tại**: Đơn mua hàng (DMH) có dấu 2 bên HOẶC HĐMB của đơn được đề nghị thanh toán.
    > 2. **Hợp đồng nguyên tắc**: HĐNT Bách Liên ký với Nhà cung cấp.
    > 3. **Lịch sử giao dịch cũ**: Hợp đồng mua bán HOẶC Đơn mua hàng có dấu 2 bên trong quá khứ.
    > 4. **Hóa đơn GTGT cũ**: Bản PDF Hóa đơn điện tử gốc thật đã thanh toán thành công trong quá khứ.
    > 
    > 🔒 **Tiêu chuẩn hồ sơ Ngân hàng**: Gói ZIP tải về **TUYỆT ĐỐI 100% LÀ TỆP PDF** (không chứa bất kỳ tệp .txt nào).
    """)

    theme.step(1, "Nhập mã Đơn mua hàng (DMH) trả trước", "Hệ thống tự động quét cơ sở thanh toán, HĐNT và đối chứng giao dịch thành công cũ của Bách Liên.")
    with st.form("form_bank_pack", border=False):
        c_p1, c_p2 = st.columns([4, 1])
        po_advance = c_p1.text_input(
            "Mã DMH trả trước",
            placeholder="Ví dụ: DMH103635, DMH103646, DMH103585...",
            label_visibility="collapsed"
        )
        submit_pack = c_p2.form_submit_button("🚀 Gom hồ sơ NH", type="primary", use_container_width=True)

    if submit_pack:
        if not po_advance.strip():
            st.warning("Vui lòng nhập mã Đơn mua hàng (DMH) trả trước.")
        elif not cfg.complete:
            st.warning("Chưa có thông tin kết nối Odoo. Vui lòng cấu hình ở thanh bên.")
        else:
            # Reset custom past po code khi submit mã mới
            st.session_state["selected_past_po_code"] = None
            st.session_state["custom_curr_pdf"] = None
            st.session_state["custom_past_pdf"] = None
            with st.spinner(f"Đang phân tích Odoo và gom hồ sơ chứng minh cho {po_advance.strip()}..."):
                try:
                    pack_res = contract_finder.build_bank_advance_pack(po_advance, cfg=cfg)
                    st.session_state["bank_pack_res"] = pack_res
                except Exception as e:
                    st.error(f"Lỗi gom hồ sơ: {e}")

    pack_res = st.session_state.get("bank_pack_res")
    if pack_res:
        if not pack_res.get("success"):
            st.error(pack_res.get("error", "Không thể tạo bộ hồ sơ."))
        else:
            po_curr = pack_res["po_current"]
            p_name = pack_res["partner_name"]
            curr_c = pack_res.get("curr_contract")
            curr_bytes = pack_res.get("curr_pdf_bytes")
            hdnt_c = pack_res.get("hdnt_contract")
            hdnt_bytes = pack_res.get("hdnt_pdf_bytes")
            past_po = pack_res.get("past_po")
            all_past_pos = pack_res.get("all_past_pos", [])
            past_invoices = pack_res.get("past_invoices") or ([pack_res["past_invoice"]] if pack_res.get("past_invoice") else [])
            curr_invoices = pack_res.get("curr_invoices", [])
            past_inv = pack_res.get("past_invoice")
            past_c = pack_res.get("past_contract")
            past_c_bytes = pack_res.get("past_contract_pdf_bytes")
            inv_pdf_path = pack_res.get("invoice_pdf_path")
            total_inv_amount = pack_res.get("total_inv_amount", 0.0)
            invoices_with_pdf_count = pack_res.get("invoices_with_pdf_count", 0)
            total_invoices_count = pack_res.get("total_invoices_count", 0)
            all_invoices_have_pdf = pack_res.get("all_invoices_have_pdf", False)
            pdf_manifest = pack_res.get("pdf_manifest", [])
            manifest_txt = pack_res.get("manifest_text", "")
            zip_bytes = pack_res.get("zip_bytes")
            zip_filename = pack_res.get("zip_filename", "Ho_So_Ngan_Hang.zip")

            st.write("")
            st.success(f"🎉 Đã gom xong Bộ hồ sơ PDF nộp Ngân hàng cho **{po_curr['name']}** (Tổng cộng: **{len(pdf_manifest)} tệp PDF**)")

            # Nút tải gói ZIP nổi bật (100% file PDF)
            if zip_bytes:
                st.download_button(
                    label=f"📥 TẢI TRỌN GÓI HỒ SƠ NỘP NGÂN HÀNG (.ZIP - {len(zip_bytes)/1024:,.1f} KB - 100% FILE PDF)",
                    data=zip_bytes,
                    file_name=zip_filename,
                    mime="application/zip",
                    type="primary",
                    use_container_width=True
                )

            st.write("")
            c_box1, c_box2 = st.columns(2)

            with c_box1:
                curr_inv_html = ""
                if curr_invoices:
                    curr_inv_html = f"<p>• Hóa đơn Odoo của đơn này: <b>{len(curr_invoices)} hóa đơn</b> (<span class='badge-bl'>Đã xuất HĐ trên Odoo</span>)</p>"
                st.markdown(f"""
                <div class="contract-card">
                    <h4 style="color:#38BDF8; margin-top:0;">1. Đơn mua hàng đề nghị thanh toán hiện tại</h4>
                    <p>• Mã đơn: <b>{po_curr['name']}</b></p>
                    <p>• Nhà cung cấp: <b>{html.escape(p_name)}</b></p>
                    <p>• Giá trị đơn hàng: <b>{format_vnd(po_curr.get('amount_total', 0))}</b></p>
                    <p>• Ngày đặt hàng: <b>{str(po_curr.get('date_order', ''))[:10]}</b></p>
                    <p>• Điều khoản thanh toán: <b>{po_curr.get('payment_term_id')[1] if po_curr.get('payment_term_id') else 'Không công nợ'}</b></p>
                    <p>• Cơ sở thanh toán: <b>{curr_c['file_name'] if curr_c else '<span style=\"color:#EF4444\">Chưa có file PDF DMH có dấu/HĐMB</span>'}</b></p>
                    <p>• Hợp đồng nguyên tắc: <b>{hdnt_c['file_name'] if hdnt_c else '<span style=\"color:#F59E0B\">Chưa có trên hệ thống</span>'}</b></p>
                    {curr_inv_html}
                </div>
                """, unsafe_allow_html=True)
                if curr_invoices:
                    st.caption(f"💡 *Đơn {po_curr['name']} đã có {len(curr_invoices)} HĐ trên Odoo. Mục bên dưới đang gom chứng từ quá khứ đối chứng ({past_po['name'] if past_po else ''}) theo quy định giải ngân trả trước của Ngân hàng.*")

            with c_box2:
                past_po_code = past_po['name'] if past_po else 'Không tìm thấy'
                past_po_amt = format_vnd(past_po.get('amount_total', 0)) if past_po else '0 đ'
                past_c_name = past_c['file_name'] if past_c else 'Chưa có file'

                if total_invoices_count > 1:
                    inv_title_info = f"{total_invoices_count} hóa đơn (Tổng: {format_vnd(total_inv_amount)})"
                    inv_badge_cls = "badge-bl" if all_invoices_have_pdf else "badge-warn"
                    inv_badge_text = f"Đủ {invoices_with_pdf_count}/{total_invoices_count} file PDF gốc" if all_invoices_have_pdf else f"Có {invoices_with_pdf_count}/{total_invoices_count} file PDF gốc"
                elif total_invoices_count == 1:
                    first_inv = past_invoices[0]
                    inv_title_info = f"{first_inv['name']} ({format_vnd(total_inv_amount)})"
                    inv_badge_cls = "badge-bl" if first_inv.get("has_pdf") else "badge-warn"
                    inv_badge_text = f"Đã có file PDF gốc ({first_inv['file_name']})" if first_inv.get("has_pdf") else "Chưa có file PDF trên máy"
                else:
                    inv_title_info = "Chưa có HĐ"
                    inv_badge_cls = "badge-warn"
                    inv_badge_text = "Chưa có file PDF"

                st.markdown(f"""
                <div class="contract-card">
                    <h4 style="color:#10B981; margin-top:0;">2. Giao dịch quá khứ đối chứng (Chuẩn Bách Liên)</h4>
                    <p>• Đơn mua hàng cũ: <b>{past_po_code}</b> (Giá trị: <b>{past_po_amt}</b>)</p>
                    <p>• HĐMB / DMH có dấu cũ: <b>{past_c_name if past_c else '<span style=\"color:#F59E0B\">Cần bổ sung file</span>'}</b></p>
                    <p>• Hóa đơn GTGT cũ: <b>{inv_title_info}</b></p>
                    <p>• Tệp PDF hóa đơn: <b><span class="{inv_badge_cls}">{inv_badge_text}</span></b></p>
                    <p>• Trạng thái HĐ GTGT: <b><span class="{'badge-bl' if total_invoices_count > 0 else 'badge-warn'}">{'ĐÃ THANH TOÁN HOÀN TẤT' if total_invoices_count > 0 else 'CHƯA CÓ DỮ LIỆU HÓA ĐƠN'}</span></b></p>
                    <p>• Xác thực chủ thể: <b><span class="badge-bl">100% BÁCH LIÊN (MST 0102110410)</span></b></p>
                </div>
                """, unsafe_allow_html=True)

            # ==============================================================
            # BỘ CHỌN ĐƠN QUÁ KHỨ & UPLOAD CHỨNG TỪ BỔ SUNG
            # ==============================================================
            with st.expander("⚙️ Tùy chỉnh đơn quá khứ & Tải lên chứng từ bổ sung (nếu cần)", expanded=not bool(past_c_bytes)):
                st.caption("Ngân hàng yêu cầu đơn quá khứ phải có cả **Hóa đơn GTGT PDF thật** và **HĐMB / DMH có dấu 2 bên**. Bạn có thể chọn đơn cũ khác hoặc tải lên file scan trực tiếp bên dưới:")
                
                col_sel1, col_sel2 = st.columns([3, 1])
                po_choices = [p["name"] for p in all_past_pos]
                current_sel_idx = 0
                if past_po and past_po["name"] in po_choices:
                    current_sel_idx = po_choices.index(past_po["name"])

                def format_po_choice(po_name: str) -> str:
                    p_rec = next((p for p in all_past_pos if p["name"] == po_name), None)
                    if not p_rec:
                        return po_name
                    inv_ids = p_rec.get("invoice_ids", [])
                    amt = format_vnd(p_rec.get("amount_total", 0))
                    date_str = str(p_rec.get("date_order", ""))[:10]
                    if inv_ids:
                        return f"{po_name} ({amt} - {len(inv_ids)} HĐ - Ngày {date_str})"
                    return f"{po_name} ({amt} - ⚠️ Chưa có HĐ)"

                if po_choices:
                    selected_po_choice = col_sel1.selectbox(
                        "Chọn Đơn mua hàng quá khứ của NCC này để đối chứng:",
                        options=po_choices,
                        index=current_sel_idx,
                        format_func=format_po_choice,
                        help="Hệ thống liệt kê toàn bộ các PO quá khứ chuẩn Bách Liên của NCC này, ưu tiên đơn đã có hóa đơn."
                    )
                else:
                    col_sel1.info("NCC này chưa có đơn mua hàng quá khứ nào khác trên Odoo.")
                    selected_po_choice = None

                btn_apply_po = col_sel2.button("Áp dụng đơn này", type="secondary", use_container_width=True, disabled=not bool(po_choices))
                if selected_po_choice and (btn_apply_po or (selected_po_choice != (past_po["name"] if past_po else ""))):
                    with st.spinner(f"Đang đổi sang đơn đối chứng {selected_po_choice}..."):
                        st.session_state["selected_past_po_code"] = selected_po_choice
                        # Reset custom past pdf khi chuyển sang đơn quá khứ mới
                        st.session_state["custom_past_pdf"] = None
                        pack_res = contract_finder.build_bank_advance_pack(
                            po_code=po_curr["name"],
                            cfg=cfg,
                            target_past_po_code=selected_po_choice,
                            custom_curr_pdf_bytes=st.session_state.get("custom_curr_pdf") or curr_bytes,
                        )
                        st.session_state["bank_pack_res"] = pack_res
                        st.rerun()

                c_up1, c_up2 = st.columns(2)
                with c_up1:
                    st.markdown("**📤 Tải lên PDF Đơn mua hàng có dấu 2 bên (Đơn hiện tại)**:")
                    up_curr = st.file_uploader(
                        f"Tải lên file PDF DMH có dấu cho {po_curr['name']}",
                        type=["pdf"],
                        key=f"uploader_curr_{po_curr['name']}",
                        label_visibility="collapsed"
                    )
                    if up_curr is not None:
                        # Lưu vào thư mục máy tính và cập nhật gói hồ sơ
                        save_dir = Path(r"D:\WEB_PORTAL\Hợp đồng & Đơn mua hàng")
                        save_dir.mkdir(parents=True, exist_ok=True)
                        save_path = save_dir / f"{po_curr['name']}_{up_curr.name}"
                        with open(save_path, "wb") as f_save:
                            f_save.write(up_curr.getvalue())
                        
                        st.session_state["custom_curr_pdf"] = up_curr.getvalue()
                        st.success(f"Đã lưu file {save_path.name}!")
                        pack_res = contract_finder.build_bank_advance_pack(
                            po_code=po_curr["name"],
                            cfg=cfg,
                            target_past_po_code=st.session_state.get("selected_past_po_code") or (past_po["name"] if past_po else None),
                            custom_curr_pdf_bytes=up_curr.getvalue(),
                            custom_curr_filename=up_curr.name,
                            custom_past_pdf_bytes=st.session_state.get("custom_past_pdf")
                        )
                        st.session_state["bank_pack_res"] = pack_res
                        st.rerun()

                with c_up2:
                    past_po_name_tag = past_po['name'] if past_po else 'đơn cũ'
                    st.markdown(f"**📤 Tải lên PDF HĐMB / DMH có dấu 2 bên ({past_po_name_tag})**:")
                    up_past = st.file_uploader(
                        f"Tải lên file PDF DMH có dấu cho {past_po_name_tag}",
                        type=["pdf"],
                        key=f"uploader_past_{past_po_name_tag}",
                        label_visibility="collapsed"
                    )
                    if up_past is not None:
                        save_dir = Path(r"D:\WEB_PORTAL\Hợp đồng & Đơn mua hàng")
                        save_dir.mkdir(parents=True, exist_ok=True)
                        save_path = save_dir / f"{past_po_name_tag}_{up_past.name}"
                        with open(save_path, "wb") as f_save:
                            f_save.write(up_past.getvalue())

                        st.session_state["custom_past_pdf"] = up_past.getvalue()
                        st.success(f"Đã lưu file {save_path.name}!")
                        pack_res = contract_finder.build_bank_advance_pack(
                            po_code=po_curr["name"],
                            cfg=cfg,
                            target_past_po_code=st.session_state.get("selected_past_po_code") or (past_po["name"] if past_po else None),
                            custom_curr_pdf_bytes=st.session_state.get("custom_curr_pdf") or curr_bytes,
                            custom_past_pdf_bytes=up_past.getvalue(),
                            custom_past_filename=up_past.name,
                        )
                        st.session_state["bank_pack_res"] = pack_res
                        st.rerun()

            # ==============================================================
            # DANH MỤC 4 TỆP PDF TRONG GÓI HỒ SƠ NGÂN HÀNG
            # ==============================================================
            st.markdown("### 📑 Danh mục các tệp PDF nộp Ngân hàng:")
            
            # File 1: Cơ sở thanh toán đơn hiện tại
            c_f1, c_f2 = st.columns([4, 1])
            if curr_bytes or curr_c:
                doc_lbl = "Đơn mua hàng có dấu 2 bên" if pack_res.get("is_curr_dmh") else "Hợp đồng mua bán"
                c_f1.markdown(f"1. **📄 Cơ sở thanh toán đơn hiện tại ({doc_lbl}):** `{curr_c['file_name'] if curr_c else po_curr['name'] + '.pdf'}` <span class='badge-bl'>🟢 Sẵn sàng</span>", unsafe_allow_html=True)
                if c_f2.button("👁️ Soi nhanh", key="btn_view_pack_curr", use_container_width=True):
                    preview_universal_pdf_modal(
                        file_name=curr_c["file_name"] if curr_c else f"DMH_{po_curr['name']}.pdf",
                        pdf_bytes=curr_bytes,
                        attachment_id=curr_c.get("attachment_id") if curr_c else None,
                        local_path=curr_c.get("local_path") if curr_c else None,
                        folder_name=curr_c.get("folder", "") if curr_c else "",
                        cfg=cfg,
                    )
            else:
                c_f1.markdown(f"1. **📄 Cơ sở thanh toán đơn hiện tại:** `<Chưa có file PDF DMH có dấu/HĐMB>` <span class='badge-warn'>🟠 Cần tải lên</span>", unsafe_allow_html=True)

            # File 2: HĐNT Bách Liên
            c_f1, c_f2 = st.columns([4, 1])
            if hdnt_c and (hdnt_bytes or hdnt_c.get("attachment_id")):
                c_f1.markdown(f"2. **📜 Hợp đồng nguyên tắc Bách Liên:** `{hdnt_c['file_name']}` <span class='badge-bl'>🟢 Sẵn sàng</span>", unsafe_allow_html=True)
                if c_f2.button("👁️ Soi nhanh", key="btn_view_pack_hdnt", use_container_width=True):
                    preview_universal_pdf_modal(
                        file_name=hdnt_c["file_name"],
                        pdf_bytes=hdnt_bytes,
                        attachment_id=hdnt_c.get("attachment_id"),
                        folder_name=hdnt_c.get("folder", ""),
                        cfg=cfg,
                    )
            else:
                c_f1.markdown(f"2. **📜 Hợp đồng nguyên tắc Bách Liên:** `<Chưa có file trên hệ thống>` <span class='badge-warn'>🟠 Chưa có file</span>", unsafe_allow_html=True)

            # File 3: HĐMB / DMH có dấu đơn cũ đối chứng
            c_f1, c_f2 = st.columns([4, 1])
            if past_c and (past_c_bytes or past_c.get("attachment_id") or past_c.get("local_path")):
                doc_past_lbl = "Đơn mua hàng có dấu 2 bên" if pack_res.get("is_past_dmh") else "HĐMB đối chứng"
                past_tag = f" (Đơn {past_po['name']})" if past_po else ""
                c_f1.markdown(f"3. **📄 Chứng từ đối chứng quá khứ ({doc_past_lbl}):** `{past_c['file_name']}`{past_tag} <span class='badge-bl'>🟢 Sẵn sàng</span>", unsafe_allow_html=True)
                if c_f2.button("👁️ Soi nhanh", key="btn_view_pack_past_c", use_container_width=True):
                    preview_universal_pdf_modal(
                        file_name=past_c["file_name"],
                        pdf_bytes=past_c_bytes,
                        attachment_id=past_c.get("attachment_id"),
                        local_path=past_c.get("local_path"),
                        folder_name=past_c.get("folder", ""),
                        cfg=cfg,
                    )
            else:
                c_f1.markdown(f"3. **📄 Chứng từ đối chứng quá khứ:** `Cần bổ sung PDF DMH có dấu / HĐMB cho đơn {past_po['name'] if past_po else ''}` <span class='badge-warn'>🟠 Cần tải lên</span>", unsafe_allow_html=True)

            # File 4: Hóa đơn GTGT đơn cũ đối chứng (PDF thật - Hỗ trợ đầy đủ 1 hoặc nhiều HĐ)
            if not past_invoices:
                c_f1, c_f2 = st.columns([4, 1])
                c_f1.markdown("4. **🧾 Hóa đơn GTGT đối chứng (PDF thật):** `<Chưa có hóa đơn nào trên hệ thống>` <span class='badge-warn'>🟠 Thiếu file</span>", unsafe_allow_html=True)
            elif len(past_invoices) == 1:
                inv_item = past_invoices[0]
                p_inv = inv_item.get("pdf_path")
                c_f1, c_f2 = st.columns([4, 1])
                amt_txt = format_vnd(inv_item.get("amount_total", 0))
                date_txt = inv_item.get("invoice_date") or ""
                if p_inv and p_inv.exists():
                    c_f1.markdown(f"4. **🧾 Hóa đơn GTGT đối chứng (PDF thật):** `{p_inv.name}` (Số tiền: **{amt_txt}** | Ngày: **{date_txt}**) <span class='badge-bl'>🟢 Sẵn sàng</span>", unsafe_allow_html=True)
                    if c_f2.button("👁️ Soi nhanh", key="btn_view_pack_inv", use_container_width=True):
                        preview_universal_pdf_modal(
                            file_name=p_inv.name,
                            local_path=str(p_inv),
                            folder_name="Kho hóa đơn máy tính",
                            cfg=cfg,
                        )
                else:
                    c_f1.markdown(f"4. **🧾 Hóa đơn GTGT đối chứng (PDF thật):** `<Chưa tìm thấy file PDF hóa đơn gốc trên máy>` <span class='badge-warn'>🟠 Thiếu file</span>", unsafe_allow_html=True)
            else:
                # Có từ 2 hóa đơn trở lên (1:N)
                st.markdown(f"4. **🧾 Bộ {len(past_invoices)} Hóa đơn GTGT đối chứng (PDF thật - Tổng tiền: {format_vnd(total_inv_amount)}):**")
                for idx, inv_item in enumerate(past_invoices, 1):
                    c_f1, c_f2 = st.columns([4, 1])
                    p_inv = inv_item.get("pdf_path")
                    amt_txt = format_vnd(inv_item.get("amount_total", 0))
                    date_txt = inv_item.get("invoice_date") or ""
                    inv_lbl = inv_item.get("name") or f"HĐ {idx}"
                    if p_inv and p_inv.exists():
                        c_f1.markdown(f"&nbsp;&nbsp;&nbsp;&nbsp;4.{idx} 🧾 **Hóa đơn {idx}:** `{p_inv.name}` (Số tiền: **{amt_txt}** | Ngày: **{date_txt}**) <span class='badge-bl'>🟢 Sẵn sàng</span>", unsafe_allow_html=True)
                        if c_f2.button(f"👁️ Soi nhanh HĐ {idx}", key=f"btn_view_pack_inv_{idx}", use_container_width=True):
                            preview_universal_pdf_modal(
                                file_name=p_inv.name,
                                local_path=str(p_inv),
                                folder_name="Kho hóa đơn máy tính",
                                cfg=cfg,
                            )
                    else:
                        c_f1.markdown(f"&nbsp;&nbsp;&nbsp;&nbsp;4.{idx} 🧾 **Hóa đơn {idx} ({inv_lbl}):** Giá trị **{amt_txt}** <span class='badge-warn'>🟠 Chưa có file PDF</span>", unsafe_allow_html=True)

            with st.expander("📋 Xem bản tóm tắt giải trình giao dịch (Chỉ xem trên màn hình - hoàn toàn không nén file .txt vào ZIP)"):
                st.code(manifest_txt, language=None)
