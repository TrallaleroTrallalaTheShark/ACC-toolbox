# -*- coding: utf-8 -*-
"""Trang: Tra cứu 360° FT - PO - Hóa đơn.

Truy vết toàn diện chuỗi chứng từ đa chiều:
- Giao dịch ngân hàng (Mã FT, STK, Diễn giải)
- Đối tác pháp nhân, MST, STK ngân hàng
- Đơn mua hàng (PO/DMH) & Ghi chú mua hàng
- Hóa đơn điện tử meInvoice & tải file PDF gốc
- Chứng từ thanh toán & Tính toán bù trừ cọc
"""

import os
import re
import sys
from pathlib import Path

import pandas as pd
import streamlit as st

if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

from core import document_tracer, odoo_conn, theme


def format_vnd(amount) -> str:
    """Định dạng số tiền VND."""
    try:
        val = float(amount or 0.0)
        return f"{val:,.0f} đ".replace(",", ".")
    except Exception:
        return "0 đ"


theme.page_header(
    "Tra cứu chứng từ",
    "Tra cứu nhanh theo mã FT ngân hàng, mã PO, số hóa đơn hoặc tên đối tác."
)

cfg = odoo_conn.status_line()

# Custom CSS tương thích 100% Dark Glass Theme
st.markdown("""
<style>
.tracer-info-card {
    background: linear-gradient(135deg, rgba(19, 27, 46, 0.65) 0%, rgba(15, 23, 42, 0.50) 100%) !important;
    backdrop-filter: blur(20px) saturate(180%) !important;
    -webkit-backdrop-filter: blur(20px) saturate(180%) !important;
    border: 1px solid rgba(255, 255, 255, 0.12) !important;
    border-radius: 14px;
    padding: 16px 20px;
    margin-bottom: 16px;
    box-shadow: 0 10px 30px rgba(0, 0, 0, 0.35);
}
.tracer-kv-row {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding: 9px 0;
    border-bottom: 1px solid rgba(255, 255, 255, 0.08);
    font-size: 0.93rem;
    gap: 16px;
}
.tracer-kv-row:last-child {
    border-bottom: none;
}
.tracer-kv-label {
    color: #94A3B8 !important;
    font-weight: 500;
    flex: 0 0 32%;
}
.tracer-kv-value {
    color: #F8FAFC !important;
    font-weight: 600;
    text-align: right;
    flex: 1;
    word-break: break-word;
}
</style>
""", unsafe_allow_html=True)

# Khởi tạo trạng thái query
if "tracer_query" not in st.session_state:
    st.session_state["tracer_query"] = ""

with st.container(key="tracer_input_container"):
    theme.step(1, "Nhập từ khóa tra cứu", "Hỗ trợ mã FT, mã PO, số hóa đơn, mã số thuế hoặc tên đối tác.")
    with st.form("tracer_form", border=False):
        c_in, c_btn = st.columns([4, 1])
        search_query = c_in.text_input(
            "Từ khóa tra cứu",
            value=st.session_state.get("tracer_query", ""),
            placeholder="Ví dụ: FT26304600730332, DMH92827, 3009, 1C26TAA-00006711, STECH...",
            label_visibility="collapsed"
        )
        submit_btn = c_btn.form_submit_button("🔍 Tra cứu", type="primary", use_container_width=True)

if submit_btn:
    if not search_query.strip():
        st.warning("Vui lòng nhập từ khóa chứng từ cần tra cứu.")
    elif not cfg.complete:
        st.warning("Chưa có thông tin kết nối Odoo. Vui lòng kiểm tra mục Kết nối Odoo trên thanh bên.")
    else:
        st.session_state["tracer_query"] = search_query.strip()
        with st.spinner(f"Đang phân tích và truy vết đa chiều cho '{search_query.strip()}'..."):
            try:
                res = document_tracer.trace_document(search_query.strip(), cfg)
                st.session_state["tracer_result"] = res
            except Exception as e:
                st.error(f"Lỗi khi thực hiện truy vết: {e}")

# =============================================================================
# HIỂN THỊ KẾT QUẢ TRUY VẾT
# =============================================================================
res = st.session_state.get("tracer_result")
if res and res.get("ok"):
    st.markdown("---")
    
    # 1. Flow banner chuẩn Liquid Glass của Theme
    flow_type = res.get("flow_type", "other")
    flow_label = res.get("flow_label", "Giao dịch ngân hàng")
    banner_kind = "ok" if flow_type == "ncc_refund" else ("calm" if flow_type == "customer_pay" else ("note" if flow_type == "vendor_pay" else "calm"))
    
    st.markdown(
        theme.banner_html(
            banner_kind,
            flow_label,
            f"Khớp nối chứng từ cho từ khóa: <code>{res.get('query', '')}</code>",
        ),
        unsafe_allow_html=True,
    )

    # 2. Bù trừ cọc (Math Card) dạng Liquid Glass tương phản cao
    math_info = res.get("math")
    if math_info:
        st.markdown(f"""
        <div style="background: linear-gradient(135deg, rgba(245, 158, 11, 0.14) 0%, rgba(19, 27, 46, 0.70) 100%) !important; border: 1.5px dashed rgba(245, 158, 11, 0.6) !important; border-radius: 14px; padding: 18px 20px; margin-bottom: 18px; backdrop-filter: blur(20px);">
            <div style="font-size: 1.08rem; font-weight: 700; color: #FBBF24 !important; margin-bottom: 10px; display: flex; align-items: center; gap: 8px;">
                <span>🧮</span> Tự động bù trừ cọc & hóa đơn dịch vụ
            </div>
            <div style="background: rgba(0, 0, 0, 0.45); border: 1px solid rgba(245, 158, 11, 0.35); padding: 10px 14px; border-radius: 8px; font-family: ui-monospace, monospace; font-size: 1.02rem; font-weight: 700; color: #FEF08A !important; margin-bottom: 12px; letter-spacing: 0.02em;">
                {math_info['formula']}
            </div>
            <div style="font-size: 0.93rem; color: #E2E8F0 !important; line-height: 1.7;">
                • <b>Khoản đặt cọc ban đầu</b>: <span style="color:#60A5FA; font-weight:600;">{format_vnd(math_info['deposit_amount'])}</span> (Chứng từ <code>{math_info['deposit_voucher']}</code> ngày {math_info['deposit_date']})<br/>
                • <b>Hóa đơn chi phí dịch vụ</b>: <span style="color:#F87171; font-weight:600;">{format_vnd(math_info['invoice_amount'])}</span> (Hóa đơn <code>{math_info['invoice_name']}</code> ngày {math_info['invoice_date']})<br/>
                • <b>Số tiền thực hoàn về tài khoản</b>: <span style="color:#34D399; font-weight:700; font-size:1.02rem;">{format_vnd(math_info['refund_amount'])}</span>
            </div>
        </div>
        """, unsafe_allow_html=True)

    # 3. Khuyến nghị hạch toán Liquid Glass
    action_note = res.get("action_note")
    if action_note:
        st.markdown(f"""
        <div style="background: rgba(56, 189, 248, 0.10); border: 1px solid rgba(56, 189, 248, 0.32); border-radius: 12px; padding: 14px 18px; margin-bottom: 16px; backdrop-filter: blur(16px);">
            <div style="display: flex; align-items: flex-start; gap: 10px;">
                <span style="font-size: 1.25rem; line-height: 1.3;">💡</span>
                <div style="color: #E2E8F0 !important; font-size: 0.93rem; line-height: 1.6;">
                    {action_note.replace(chr(10), '<br/>')}
                </div>
            </div>
        </div>
        """, unsafe_allow_html=True)

    # 4. Metric cards tổng quan
    tx = res.get("tx")
    partner = res.get("partner")
    pos = res.get("pos", [])
    invoices = res.get("invoices", [])
    payments = res.get("payments", [])

    m1_val = format_vnd(tx.get("credit_amount") or tx.get("debit_amount") or 0.0) if tx else "—"
    m1_sub = f"Mã GD: {tx.get('trans_serial', '')}" if tx else "Chưa gắn GD ngân hàng"

    m2_val = partner.get("ref", "—") if partner else "Chưa rõ"
    m2_sub = partner.get("name", "")[:32] + "..." if partner and len(partner.get("name", "")) > 32 else (partner.get("name", "") if partner else "Không tìm thấy đối tác")

    m3_val = str(len(pos))
    m3_sub = f"Đơn mua hàng liên quan ({sum(p.get('amount_total', 0) for p in pos):,.0f} đ)" if pos else "Không có PO"

    m4_val = str(len(invoices))
    has_pdf_cnt = sum(1 for inv in invoices if inv.get("has_pdf"))
    m4_sub = f"Đã có {has_pdf_cnt}/{len(invoices)} file PDF máy tính" if invoices else "Không có HĐ"

    cards = [
        theme.metric_html(m1_val, "Giao dịch ngân hàng", m1_sub, "calm" if tx else "look", 0, True),
        theme.metric_html(m2_val, "Đối tác Odoo", m2_sub, "calm" if partner else "note", 1, True),
        theme.metric_html(m3_val, "Đơn mua hàng (PO)", m3_sub, "calm" if pos else "look", 2, True),
        theme.metric_html(m4_val, "Hóa đơn liên kết", m4_sub, "calm" if has_pdf_cnt > 0 else "note", 3, True),
    ]
    st.markdown(f'<div class="metrics">{"".join(cards)}</div>', unsafe_allow_html=True)
    st.write("")

    # 5. Chi tiết 5 Tabs
    tab_tx, tab_partner, tab_po, tab_inv, tab_pay = st.tabs([
        "🏦 Giao dịch ngân hàng",
        "🏢 Hồ sơ Đối tác",
        f"📋 Đơn mua hàng ({len(pos)})",
        f"📑 Hóa đơn & PDF ({len(invoices)})",
        f"💳 Chứng từ thanh toán ({len(payments)})",
    ])

    # Tab 1: Giao dịch ngân hàng
    with tab_tx:
        if tx:
            c1, c2 = st.columns([1, 1])
            is_credit = tx.get("dc_sign") == "C" or float(tx.get("credit_amount") or 0) > 0
            with c1:
                st.markdown(f"""
                <div class="tracer-info-card">
                    <div class="tracer-kv-row"><span class="tracer-kv-label">Mã giao dịch / Mã FT</span><span class="tracer-kv-value vcode">{tx.get('trans_serial', '')}</span></div>
                    <div class="tracer-kv-row"><span class="tracer-kv-label">Thời gian giao dịch</span><span class="tracer-kv-value">{tx.get('trans_time_vn', tx.get('trans_time', ''))} (Giờ VN)</span></div>
                    <div class="tracer-kv-row"><span class="tracer-kv-label">Tài khoản công ty</span><span class="tracer-kv-value vcode">{tx.get('bank_account_desc', '')}</span></div>
                    <div class="tracer-kv-row"><span class="tracer-kv-label">Chiều dòng tiền</span><span class="tracer-kv-value">{'Thu (Báo có / C)' if is_credit else 'Chi (Báo nợ / D)'}</span></div>
                    <div class="tracer-kv-row"><span class="tracer-kv-label">Số tiền giao dịch</span><span class="tracer-kv-value" style="color: {'#34D399' if is_credit else '#F87171'}; font-size: 1.15rem; font-weight: 800;">{format_vnd(tx.get('credit_amount') or tx.get('debit_amount'))}</span></div>
                </div>
                """, unsafe_allow_html=True)
            with c2:
                st.markdown(f"""
                <div class="tracer-info-card">
                    <div class="tracer-kv-row"><span class="tracer-kv-label">Người hưởng / Chuyển</span><span class="tracer-kv-value" style="font-weight: 700;">{tx.get('beneficiary_acct_name') or 'Chưa có thông tin'}</span></div>
                    <div class="tracer-kv-row"><span class="tracer-kv-label">STK đối tác</span><span class="tracer-kv-value"><span class="vcode">{tx.get('beneficiary_acct_no') or '—'}</span> <small style="color:#94A3B8;">({tx.get('beneficiary_acct_bank') or '—'})</small></span></div>
                    <div class="tracer-kv-row"><span class="tracer-kv-label">Diễn giải ngân hàng</span><span class="tracer-kv-value" style="font-family: ui-monospace, monospace; font-size: 0.88rem; color: #CBD5E1;">{tx.get('remark', '')}</span></div>
                    <div class="tracer-kv-row"><span class="tracer-kv-label">Khớp phiếu Odoo</span><span class="tracer-kv-value">{tx.get('matched_payment_ref') or 'Chưa khớp phiếu thanh toán'}</span></div>
                </div>
                """, unsafe_allow_html=True)
        else:
            st.info("Không tìm thấy giao dịch ngân hàng khớp chính xác với từ khóa tra cứu. (Bạn đang tra cứu trực tiếp theo PO / Hóa đơn / Đối tác).")

    # Tab 2: Hồ sơ Đối tác
    with tab_partner:
        if partner:
            st.markdown(f"""
            <div class="tracer-info-card">
                <div class="tracer-kv-row"><span class="tracer-kv-label">Tên pháp nhân</span><span class="tracer-kv-value" style="font-weight: 700; font-size: 1rem;">{partner.get('name', '')}</span></div>
                <div class="tracer-kv-row"><span class="tracer-kv-label">Mã đối tác (Ref)</span><span class="tracer-kv-value"><span class="vpill purple">{partner.get('ref', '—')}</span> <small style="color:#94A3B8;">(ID Odoo: <code>{partner.get('id')}</code>)</small></span></div>
                <div class="tracer-kv-row"><span class="tracer-kv-label">Mã số thuế (MST)</span><span class="tracer-kv-value vcode">{partner.get('vat') or 'Chưa lưu MST'}</span></div>
                <div class="tracer-kv-row"><span class="tracer-kv-label">Phân loại đối tác</span><span class="tracer-kv-value"><span class="vpill blue">NCC rank: {partner.get('supplier_rank', 0)}</span> <span class="vpill orange">KH rank: {partner.get('customer_rank', 0)}</span></span></div>
                <div class="tracer-kv-row"><span class="tracer-kv-label">STK ngân hàng lưu Odoo</span><span class="tracer-kv-value" style="color: #CBD5E1;">{partner.get('bank_display', 'Chưa lưu STK')}</span></div>
            </div>
            """, unsafe_allow_html=True)
        else:
            st.info("Không định vị được hồ sơ đối tác trên Odoo.")

    # Tab 3: Đơn mua hàng (PO)
    with tab_po:
        if pos:
            for idx, po in enumerate(pos, 1):
                st.markdown(f"""
                <div style="display: flex; align-items: baseline; justify-content: space-between; margin-bottom: 8px; flex-wrap: wrap; gap: 8px;">
                    <div style="font-size: 1.12rem; font-weight: 700; color: #F8FAFC;">
                        Đơn mua hàng #{idx}: <span class="vcode">{po.get('name')}</span>
                    </div>
                    <div style="font-size: 0.92rem; color: #94A3B8;">
                        Ngày đặt: <b>{po.get('date_str')}</b> | Tổng tiền: <b style="color: #FF5A1F; font-size: 1.05rem;">{format_vnd(po.get('amount_total'))}</b>
                    </div>
                </div>
                """, unsafe_allow_html=True)
                
                # Ghi chú của team mua hàng (Glass Amber note box)
                if po.get("notes_clean"):
                    st.markdown(f"""
                    <div class="po-card has-note" style="margin-bottom: 12px; background: rgba(245, 158, 11, 0.12) !important; border: 1px solid rgba(245, 158, 11, 0.35) !important; border-left: 4px solid #F59E0B !important;">
                        <div style="display: flex; align-items: center; gap: 8px; margin-bottom: 6px;">
                            <span style="font-size: 1.1rem;">📝</span>
                            <b style="color: #FBBF24 !important; font-size: 0.95rem;">Ghi chú của team mua hàng:</b>
                        </div>
                        <div style="color: #F8FAFC !important; font-size: 0.93rem; line-height: 1.6; padding-left: 4px;">
                            {po.get('notes_clean')}
                        </div>
                    </div>
                    """, unsafe_allow_html=True)
                
                # Chi tiết dòng sản phẩm
                lines = po.get("lines", [])
                if lines:
                    df_lines = pd.DataFrame([{
                        "Sản phẩm / Dịch vụ": l.get("name"),
                        "Số lượng": l.get("product_qty"),
                        "Đơn giá": format_vnd(l.get("price_unit")),
                        "Thành tiền": format_vnd(l.get("price_subtotal")),
                    } for l in lines])
                    st.dataframe(df_lines, use_container_width=True, hide_index=True)
                st.markdown("---")
        else:
            st.info("Không có đơn mua hàng (PO) nào liên quan.")

    # Tab 4: Hóa đơn & File meInvoice gốc
    with tab_inv:
        if invoices:
            for idx, inv in enumerate(invoices, 1):
                inv_name = inv.get("name", "")
                inv_total = float(inv.get("amount_total", 0.0))
                inv_date = inv.get("date_str", "")
                pdf_path = inv.get("pdf_path")
                has_pdf = inv.get("has_pdf")

                c_info, c_action = st.columns([3, 1])
                with c_info:
                    st.markdown(f"""
                    <div style="display: flex; align-items: baseline; gap: 10px; margin-bottom: 4px;">
                        <span style="font-size: 1.05rem; font-weight: 700; color: #F8FAFC;">#{idx} Hóa đơn:</span>
                        <span class="vcode">{inv_name}</span>
                        <span style="font-size: 0.9rem; color: #94A3B8;">Ngày: <b>{inv_date}</b></span>
                        <span style="font-size: 1rem; font-weight: 700; color: #38BDF8;">Tổng: {format_vnd(inv_total)}</span>
                    </div>
                    """, unsafe_allow_html=True)
                    st.caption(f"Trạng thái Odoo: `{inv.get('payment_state', 'not_paid')}` | Loại: `{inv.get('move_type', '')}`")
                    if has_pdf:
                        st.markdown(f"📁 <small style='color: #CBD5E1;'>Vị trí file PDF cục bộ: <code>{pdf_path}</code></small>", unsafe_allow_html=True)
                    else:
                        st.caption("⚠️ Chưa tìm thấy file PDF hóa đơn này trong kho máy tính cục bộ.")

                with c_action:
                    if has_pdf and os.path.exists(pdf_path):
                        with open(pdf_path, "rb") as f_pdf:
                            pdf_bytes = f_pdf.read()
                        st.download_button(
                            label=f"⬇️ Tải PDF ({os.path.basename(pdf_path)})",
                            data=pdf_bytes,
                            file_name=os.path.basename(pdf_path),
                            mime="application/pdf",
                            key=f"dl_pdf_{inv.get('id', idx)}",
                            use_container_width=True
                        )

                # Dòng chi tiết hóa đơn
                lines = inv.get("lines", [])
                if lines:
                    df_inv_lines = pd.DataFrame([{
                        "Nội dung hàng hóa / Dịch vụ": l.get("name"),
                        "Số lượng": l.get("quantity"),
                        "Đơn giá": format_vnd(l.get("price_unit")),
                        "Thành tiền": format_vnd(l.get("price_subtotal")),
                    } for l in lines])
                    st.dataframe(df_inv_lines, use_container_width=True, hide_index=True)
                st.markdown("---")
        else:
            st.info("Không có hóa đơn nào liên quan.")

    # Tab 5: Chứng từ thanh toán & Đặt cọc
    with tab_pay:
        if payments:
            df_pay = pd.DataFrame([{
                "Mã phiếu": p.get("name"),
                "Ngày lập": p.get("date_str"),
                "Loại": "Chi thanh toán (Outbound)" if p.get("payment_type") == "outbound" else "Thu tiền (Inbound)",
                "Số tiền": format_vnd(p.get("amount")),
                "Diễn giải / Tham chiếu": p.get("ref") or "—",
                "Trạng thái": p.get("state"),
            } for p in payments])
            st.dataframe(df_pay, use_container_width=True, hide_index=True)
        else:
            st.info("Không có chứng từ thanh toán nào liên quan.")

elif res and not res.get("ok"):
    st.error(res.get("message", "Đã có lỗi xảy ra khi tra cứu."))
