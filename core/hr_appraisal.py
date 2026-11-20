# -*- coding: utf-8 -*-
"""Module xử lý nghiệp vụ Tự động hóa Đánh giá nhân sự hàng tháng (HR Appraisal) trên Odoo.

Tích hợp:
1. Thu thập dữ liệu thực tế trong tháng: Phiếu báo nợ, số lượng PO/DMH, tổng tiền thanh toán,
   đơn gấp TASK_GAP, giờ công Timesheet Odoo (PJ2728), đối chiếu sao kê & hóa đơn meInvoice.
2. AI Copilot (Google Gemini API): Soạn thảo văn phong tự đánh giá chuyên nghiệp, chuẩn mực kế toán
   theo mẫu số 97 (Mẫu đánh giá tháng Phòng Kế Toán - Thanh toán) và phong cách phiếu DG1980.
3. Đồng bộ Odoo XML-RPC: Tạo mới hoặc cập nhật bản ghi hr.appraisal, đăng phản hồi gửi Quản lý.
"""
import calendar
import datetime as dt
import html
import json
import logging
import re
from pathlib import Path

import requests

from core import odoo_po, runner, secrets_store, timesheet_kpi

logger = logging.getLogger(__name__)

APPRAISAL_TEMPLATE_ID = 97  # Mẫu đánh giá tháng Phòng Kế Toán (Thanh toán)
DEFAULT_EMPLOYEE_ID = 2920   # [NV404] Lê Quốc An
DEFAULT_MANAGER_ID = 142    # Trưởng phòng Kế toán

PBN_DIR = Path(r"D:\Phiếu Báo Nợ")
HOA_DON_DIR = Path(r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC")


# -----------------------------------------------------------------------------
# 1. TỔNG HỢP SỐ LIỆU NGHIỆP VỤ THỰC TẾ TRONG THÁNG
# -----------------------------------------------------------------------------
def get_monthly_metrics(year: int, month: int, cfg: runner.OdooCfg = None) -> dict:
    """Quét thư mục Phiếu báo nợ và Odoo để tổng hợp toàn bộ số liệu công việc trong tháng."""
    month_pattern = re.compile(rf"^0?(\d{{1,2}})\.0?{month}\.(?:{year % 100:02d}|{year})$")
    
    working_days = []
    total_dmh_count = 0
    total_payment_amount = 0.0
    all_unique_codes = set()
    daily_stats = []

    if PBN_DIR.exists():
        for d in sorted(PBN_DIR.iterdir()):
            if not d.is_dir():
                continue
            m = month_pattern.match(d.name)
            if m:
                day = int(m.group(1))
                try:
                    d_obj = dt.date(year, month, day)
                    s = timesheet_kpi.get_daily_pbn_summary(d_obj)
                    working_days.append(d_obj)
                    dmh_cnt = s.get("total_dmh_count", 0)
                    amt = s.get("total_payment_amount", 0.0)
                    total_dmh_count += dmh_cnt
                    total_payment_amount += amt
                    codes = s.get("unique_codes", [])
                    all_unique_codes.update(codes)
                    daily_stats.append({
                        "date": d_obj,
                        "folder": d.name,
                        "count": dmh_cnt,
                        "amount": amt,
                    })
                except Exception as e:
                    logger.warning(f"Lỗi đọc PBN ngày {d.name}: {e}")

    days_count = len(working_days)
    avg_dmh_per_day = round(total_dmh_count / days_count, 1) if days_count > 0 else 0.0

    # Đếm số hóa đơn meInvoice MSB khớp trong tháng
    ft_invoices_matched = 0
    candidate_msb_dirs = [
        Path(r"D:\WEB_PORTAL\Trả hóa đơn MSB-TC"),
        Path(r"D:\WEB_PORTAL\Hóa đơn đầu vào\Trả hóa đơn MSB-TC"),
    ]
    for msb_tc in candidate_msb_dirs:
        msb_month_dir = msb_tc / f"Hóa đơn tháng {month}"
        if msb_month_dir.exists():
            ft_invoices_matched = len(list(msb_month_dir.glob("*.pdf")))
            if ft_invoices_matched > 0:
                break
        elif msb_tc.exists():
            ft_invoices_matched = len(list(msb_tc.glob("*.pdf")))
            if ft_invoices_matched > 0:
                break

    # Tra cứu Odoo Timesheet & Đơn gấp nếu có kết nối
    timesheet_hours = 0.0
    timesheet_entries = 0
    urgent_count = 0

    if cfg and cfg.complete:
        try:
            uid, call, _ = odoo_po.connect(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure)
            _, last_day = calendar.monthrange(year, month)
            date_from = f"{year:04d}-{month:02d}-01"
            date_to = f"{year:04d}-{month:02d}-{last_day:02d}"

            # Timesheet hours
            lines = call("account.analytic.line", "search_read", [
                [("user_id", "=", uid), ("date", ">=", date_from), ("date", "<=", date_to)]
            ], fields=["unit_amount", "task_id"])
            timesheet_entries = len(lines)
            timesheet_hours = sum(l.get("unit_amount", 0.0) for l in lines)

            # Đơn gấp
            if all_unique_codes:
                po_info = timesheet_kpi.fetch_odoo_po_details(cfg, list(all_unique_codes)[:300])
                urgent_count = po_info.get("urgent_count", 0)
        except Exception as e:
            logger.warning(f"Lỗi tra cứu Odoo khi tổng hợp tháng {month}/{year}: {e}")

    return {
        "year": year,
        "month": month,
        "working_days": days_count,
        "total_dmh_count": total_dmh_count,
        "unique_codes_count": len(all_unique_codes),
        "total_payment_amount": total_payment_amount,
        "avg_dmh_per_day": avg_dmh_per_day,
        "timesheet_hours": round(timesheet_hours, 1),
        "timesheet_entries": timesheet_entries,
        "urgent_count": urgent_count,
        "ft_invoices_matched": ft_invoices_matched,
    }


# -----------------------------------------------------------------------------
# 2. AI COPILOT: SOẠN THẢO BẢN NHÁP BẰNG GEMINI API
# -----------------------------------------------------------------------------
GEMINI_MODELS = ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-1.5-flash", "gemini-3.1-flash-lite", "gemini-3.5-flash-lite"]


def generate_appraisal_answers(
    metrics: dict,
    custom_notes: str = "",
    colleague_vote: str = "Hoàng Linh Chi",
    colleague_dept: str = "Kế toán thanh toán",
    colleague_reason: str = "Hỗ trợ công việc kế toán thanh toán",
    stars: str = "⭐⭐⭐⭐⭐",
    feedback_colleague: str = "",
) -> dict:
    """Sinh 10 câu trả lời đánh giá bằng Gemini API (hoặc fallback Smart Template)."""
    gemini_key = secrets_store.load_gemini_key()
    
    if gemini_key:
        try:
            answers = _call_gemini_api(
                gemini_key, metrics, custom_notes,
                colleague_vote, colleague_dept, colleague_reason, stars, feedback_colleague
            )
            if answers and "q1_cong_viec" in answers:
                return answers
        except Exception as e:
            logger.error(f"Lỗi gọi Gemini API: {e}. Chuyển sang Smart Fallback Template.")

    # Smart Fallback
    return _smart_fallback_answers(
        metrics, custom_notes,
        colleague_vote, colleague_dept, colleague_reason, stars, feedback_colleague
    )


def _call_gemini_api(
    key: str, metrics: dict, custom_notes: str,
    colleague_vote: str, colleague_dept: str, colleague_reason: str, stars: str, feedback_colleague: str
) -> dict:
    """Gọi Gemini API theo danh sách model fallback."""
    month = metrics.get("month", dt.date.today().month)
    year = metrics.get("year", dt.date.today().year)
    total_dmh = metrics.get("total_dmh_count", 0)
    unique_codes = metrics.get("unique_codes_count", 0)
    amount_str = f"{metrics.get('total_payment_amount', 0.0) / 1e9:.2f} tỷ đồng" if metrics.get('total_payment_amount', 0.0) >= 1e9 else f"{metrics.get('total_payment_amount', 0.0):,.0f} đ"
    avg_day = metrics.get("avg_dmh_per_day", 0.0)
    days = metrics.get("working_days", 0)
    ts_h = metrics.get("timesheet_hours", 0.0)
    urgent = metrics.get("urgent_count", 0)
    ft_invoices = metrics.get("ft_invoices_matched", 0)

    prompt = f"""Bạn là trợ lý AI chuyên nghiệp cho Kế toán thanh toán công ty Bách Liên / VietMRO (nhân viên Lê Quốc An, mã NV404).
Nhiệm vụ: Soạn thảo bản tự đánh giá nhân sự tháng {month}/{year} theo biểu mẫu quy định của công ty.
Văn phong: Nghiêm túc, chính xác, trung thực, khiêm tốn nhưng nêu bật được khối lượng công việc lớn và các cải tiến tự động hóa công nghệ đã thực hiện.

DỮ LIỆU CÔNG VIỆC THỰC TẾ THÁNG {month}/{year}:
- Số ngày làm việc: {days} ngày
- Tổng số lượt chứng từ/PO xử lý: {total_dmh:,} đơn ({unique_codes:,} mã DMH duy nhất)
- Hiệu suất trung bình: {avg_day} đơn/ngày
- Tổng giá trị thanh toán: {amount_str}
- Đơn gấp (TASK_GAP): {urgent} đơn (ưu tiên thanh toán kịp thời 100%)
- Giờ công Timesheet đã ghi nhận trên Odoo: {ts_h} giờ
- Số hóa đơn meInvoice bóc tách và khớp theo mã FT: {ft_invoices} hóa đơn (chuẩn hóa bảng kê MSB)
- Tự động hóa: Ứng dụng Web Portal nội bộ đối chiếu sao kê Odoo - MISA hàng ngày, auto-pairing chuyển tiền nội bộ, bóc tách sao kê thẻ Shinhan 6422.
- Ghi chú bổ sung từ nhân viên: {custom_notes if custom_notes else "Không có phát sinh đặc biệt, công việc vận hành ổn định."}

THÔNG TIN BÌNH CHỌN ĐỒNG NGHIỆP:
- Đồng nghiệp hỗ trợ tốt: {colleague_vote} (Phòng: {colleague_dept})
- Nội dung hỗ trợ: {colleague_reason}
- Đánh giá sao: {stars}
- Góp ý đồng nghiệp khác: {feedback_colleague if feedback_colleague else "Không có"}

HÃY TRẢ VỀ DUY NHẤT MỘT ĐỐI TƯỢNG JSON (không kèm bất kỳ văn bản giải thích hay markdown nào ngoài JSON) gồm 10 keys:
{{
  "q1_cong_viec": "Nội dung trả lời Câu 1.1: Báo cáo tổng quát công việc đã xử lý trong tháng...",
  "q2_kiem_tra_ct": "Nội dung trả lời Câu 2.1 - 2.6: Quy trình kiểm tra chứng từ, thẩm quyền phê duyệt, đảm bảo không thanh toán thừa, kiểm soát hợp đồng, deadline...",
  "q3_bao_cao_dinh_ky": "Nội dung trả lời Câu 3.1 & 3.2: Lập và gửi báo cáo định kỳ đến quản lý, đối chiếu sao kê ngân hàng hàng ngày...",
  "q4_luu_tru": "Nội dung trả lời Câu 4.1: Sắp xếp và lưu trữ chứng từ thanh toán gọn gàng...",
  "q5_y_kien_cai_tien": "Nội dung trả lời Câu 5.1 - 5.4: Ý kiến đóng góp, vướng mắc, cải tiến quy trình công việc...",
  "q6_muc_tieu": "Nội dung trả lời Câu 6.1: Mục tiêu, dự định trong ngắn hạn tháng tới...",
  "q7_van_hoa_hanh_vi": "Nội dung Phần 2: Chia sẻ về văn hóa ứng xử, phối hợp giữa các bộ phận...",
  "q8_van_hoa_moi_truong": "Nội dung Phần 2: Mong muốn cải thiện môi trường làm việc của công ty...",
  "q9_binh_chon_dong_nghiep": "Họ tên: ...\\nPhòng ban: ...\\nNội dung hỗ trợ cụ thể: ...\\nTặng sao: ...",
  "q10_gop_y_dong_nghiep": "Họ tên: ...\\nPhòng ban: ...\\nNội dung góp ý: ..."
}}
"""

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.3,
            "responseMimeType": "application/json"
        }
    }

    last_error = ""
    for model in GEMINI_MODELS:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={key}"
        try:
            r = requests.post(url, json=payload, timeout=25)
            if r.status_code == 200:
                txt = r.json()["candidates"][0]["content"]["parts"][0]["text"].strip()
                # Gỡ markdown nếu có
                if txt.startswith("```"):
                    txt = re.sub(r"^```(?:json)?\s*", "", txt)
                    txt = re.sub(r"\s*```$", "", txt)
                return json.loads(txt)
            else:
                last_error = f"{model} status {r.status_code}: {r.text[:150]}"
        except Exception as e:
            last_error = f"{model} error: {e}"

    raise RuntimeError(f"Không thể gọi Gemini API: {last_error}")


def _smart_fallback_answers(
    metrics: dict, custom_notes: str,
    colleague_vote: str, colleague_dept: str, colleague_reason: str, stars: str, feedback_colleague: str
) -> dict:
    """Bản nháp mặc định dựa trên khung phiếu mẫu DG1980 chuẩn kết hợp số liệu tháng thực tế."""
    month = metrics.get("month", dt.date.today().month)
    year = metrics.get("year", dt.date.today().year)
    total_dmh = metrics.get("total_dmh_count", 0)
    unique_codes = metrics.get("unique_codes_count", 0)
    amt = metrics.get("total_payment_amount", 0.0)
    amt_str = f"{amt / 1e9:.2f} tỷ đồng" if amt >= 1e9 else f"{amt:,.0f} VNĐ"
    avg_day = metrics.get("avg_dmh_per_day", 0.0)
    days = metrics.get("working_days", 0)
    ts_h = metrics.get("timesheet_hours", 0.0)
    ft_cnt = metrics.get("ft_invoices_matched", 0)

    q1 = (
        f"Trong tháng {month}/{year}, em đã hoàn thành toàn diện các nhiệm vụ thanh toán và đối chiếu kế toán được giao:\n"
        f"1. Thanh toán PO trong nước: Xử lý tổng cộng {total_dmh:,} lượt chứng từ PO ({unique_codes:,} mã DMH duy nhất) "
        f"trong {days} ngày làm việc (trung bình ~{avg_day:.0f} PO/ngày) với tổng giá trị thanh toán đạt hơn {amt_str}. "
        f"Kiểm tra khớp đúng số tiền giữa MISA, PO bản cứng và Odoo trước khi duyệt lệnh chi.\n"
        f"2. Báo cáo & Timesheet: Hoàn thành nộp {ts_h} giờ công làm việc ghi nhận trên hệ thống Odoo (Project PJ2728).\n"
        f"3. Đối chiếu sao kê ngân hàng: Hàng ngày đồng bộ và chạy đối chiếu tự động sao kê các ngân hàng (MSB, Odoo, MISA) để kịp thời phát hiện sai lệch.\n"
        f"4. Bóc tách hóa đơn meInvoice theo mã FT: Đã chuẩn hóa và khớp nối {ft_cnt} hóa đơn điện tử phục vụ báo cáo ngân hàng MSB.\n"
        f"5. Thanh toán theo công nợ: Theo dõi lịch thanh toán hạn 15 & 30 hàng tháng, đảm bảo không trễ hạn NCC."
    )

    q2 = (
        "Câu 2.1: Em đã nắm vững và thực hiện nghiêm túc quy định về thẩm quyền phê duyệt các loại chứng từ thanh toán hiện tại.\n"
        "Câu 2.2: Luồng luân chuyển chứng từ vận hành thông suốt, các bên phối hợp nhịp nhàng.\n"
        "Câu 2.3: Trong tháng không phát sinh bất kỳ trường hợp thanh toán thừa, thanh toán sai người nhận nào. "
        "Mỗi lệnh chi đều được đối chiếu cẩn thận STK, tên thụ hưởng và số tiền trước khi duyệt lô.\n"
        "Câu 2.4: Đảm bảo thanh toán kịp thời, đúng deadline (đợt sáng trước 11h40, đợt chiều trước 17h00).\n"
        "Câu 2.5: Thường xuyên chủ động thông báo cho team mua hàng về các đơn gấp hoặc các đơn tạm hoãn do thiếu chứng từ.\n"
        "Câu 2.6: Khi dòng tiền hạn hẹp, em luôn ưu tiên thanh toán đơn gấp (TASK_GAP), đơn hàng giao ngay và đơn công nợ đến hạn chót."
    )

    q3 = (
        "Câu 3.1: Em thực hiện đối chiếu số chi tiền hàng ngày so với sao kê ngân hàng và phần mềm MISA, đảm bảo số liệu luôn khớp đúng 100%.\n"
        "Câu 3.2: Thực hiện lưu trữ và phối hợp gửi chứng từ đầy đủ khi có yêu cầu từ ngân hàng hoặc quản lý."
    )

    q4 = (
        "Câu 4.1: Chứng từ thanh toán, ủy nhiệm chi và phiếu báo nợ được phân loại khoa học theo ngày, lưu trữ đầy đủ cả bản cứng và bản số hóa, "
        "dễ dàng truy xuất và đối chiếu khi cần kiểm tra."
    )

    q5 = (
        f"Câu 5.1: Tiếp tục hoàn thiện ứng dụng Web Portal nội bộ (ACC-toolbox) giúp tự động hóa khâu đối chiếu Odoo - MISA, "
        f"bóc tách chi phí thẻ Shinhan và khớp hóa đơn meInvoice, giảm thiểu thao tác thủ công.\n"
        "Câu 5.2: Không để xảy ra sự cố hay vi phạm quy trình nào trong tháng.\n"
        "Câu 5.3: Tiếp tục tối ưu hóa quy trình kiểm soát PO và theo dõi công nợ nhà cung cấp.\n"
        "Câu 5.4: Mong muốn tiếp tục được học hỏi và tiếp cận thêm các nghiệp vụ nâng cao như thanh toán quốc tế và dòng tiền ngoại tệ."
    )

    q6 = (
        f"Câu 6.1: Trong tháng {month + 1 if month < 12 else 1}/{year if month < 12 else year + 1}, em đặt mục tiêu tiếp tục duy trì tiến độ thanh toán chuẩn xác 100%, "
        "nâng cao tốc độ xử lý đơn hàng và phối hợp chặt chẽ với team mua hàng cùng các phòng ban liên quan."
    )

    q7 = (
        "Môi trường làm việc cởi mở, chuyên nghiệp. Các phòng ban phối hợp tốt, trao đổi công việc nhanh chóng và hỗ trợ lẫn nhau khi có phát sinh gấp."
    )

    q8 = (
        "Mong muốn công ty tiếp tục duy trì tinh thần phối hợp gắn kết và văn hóa cải tiến công nghệ, tự động hóa để tăng năng suất làm việc."
    )

    q9 = (
        f"Họ tên: {colleague_vote}\n"
        f"Phòng ban: {colleague_dept}\n"
        f"Nội dung hỗ trợ cụ thể: {colleague_reason}\n"
        f"Tặng sao: {stars}"
    )

    q10 = (
        f"Họ tên: {feedback_colleague.splitlines()[0] if feedback_colleague else ''}\n"
        f"Phòng ban: \n"
        f"Nội dung góp ý: {feedback_colleague if feedback_colleague else ''}"
    )

    return {
        "q1_cong_viec": q1,
        "q2_kiem_tra_ct": q2,
        "q3_bao_cao_dinh_ky": q3,
        "q4_luu_tru": q4,
        "q5_y_kien_cai_tien": q5,
        "q6_muc_tieu": q6,
        "q7_van_hoa_hanh_vi": q7,
        "q8_van_hoa_moi_truong": q8,
        "q9_binh_chon_dong_nghiep": q9,
        "q10_gop_y_dong_nghiep": q10,
    }


FULL_QUESTIONS = {
    "q1": {
        "num": "Câu 1",
        "title": "Báo cáo tổng quát các công việc đã thực hiện trong tháng (Câu 1.1)",
        "details": [
            "<b>Câu 1.1:</b> Liệt kê các công việc bạn đã xử lý trong tháng. Có công việc nào phát sinh mới/ được giao thêm không?"
        ]
    },
    "q2": {
        "num": "Câu 2",
        "title": "Báo cáo về công việc check chứng từ thanh toán và đẩy thanh toán (Câu 2.1 - 2.6)",
        "details": [
            "<b>Câu 2.1:</b> Bạn đã nắm đầy đủ, chính xác và thực hiện đúng quy định về thẩm quyền phê duyệt các loại chứng từ thanh toán chưa?",
            "<b>Câu 2.2:</b> Có khó khăn, vướng mắc gì trong việc thực hiện quy định về thẩm quyền phê duyệt chứng từ thanh toán hiện tại đang áp dụng không?",
            "<b>Câu 2.3:</b> Bạn đã check chứng từ thanh toán sát sao và kỹ càng chưa?<br>&nbsp;&nbsp;&nbsp;&nbsp;• <i>Đã đảm bảo thanh toán đúng số tiền chưa, trong tháng có phát sinh thanh toán thừa trường hợp nào không? Nếu có ghi rõ nguyên nhân, NCC, DMH, PO.</i><br>&nbsp;&nbsp;&nbsp;&nbsp;• <i>Nắm được đầy đủ, chính xác các quy định liên quan đến hợp đồng khi mua hàng hóa dịch vụ chưa? Bạn có check hợp đồng theo đúng quy định không?</i>",
            "<b>Câu 2.4:</b> Bạn có thanh toán kịp thời, đúng deadline (sáng gửi UNC từ 11h40, buổi chiều gửi UNC từ 17h) hoàn thành thanh toán trong ngày không?",
            "<b>Câu 2.5:</b> Bạn có thông báo kịp thời trong ngày cho người lập đề nghị thanh toán về các Đơn mua hàng/ đề nghị thanh toán chưa được xử lý trong ngày không?",
            "<b>Câu 2.6:</b> Nêu các kinh nghiệm của bạn đã thực hiện trong việc điều phối, cân đối, ưu tiên thanh toán khi dòng tiền hạn hẹp."
        ]
    },
    "q3": {
        "num": "Câu 3",
        "title": "Báo cáo về việc lập và gửi báo cáo định kỳ đến quản lý (Câu 3.1 & 3.2)",
        "details": [
            "<b>Câu 3.1:</b> Bạn có thực hiện đối chiếu số chi tiền hàng tuần/hàng ngày so với sao kê ngân hàng và nộp báo cáo tuần/tháng đúng hạn không?",
            "<b>Câu 3.2:</b> Bạn có gửi các chứng từ nợ đúng hạn cho ngân hàng không? Trong tháng có phát sinh các trường hợp nào không gửi đúng hạn làm ảnh hưởng đến công việc của các phòng ban khác không?"
        ]
    },
    "q4": {
        "num": "Câu 4",
        "title": "Báo cáo về lưu trữ chứng từ thanh toán (Câu 4.1)",
        "details": [
            "<b>Câu 4.1:</b> Bạn đã sắp xếp chứng từ phát sinh trong tháng gọn gàng, dễ tra cứu chưa?"
        ]
    },
    "q5": {
        "num": "Câu 5",
        "title": "Các ý kiến đóng góp, vướng mắc, cải tiến (Câu 5.1 - 5.4)",
        "details": [
            "<b>Câu 5.1:</b> Nêu ít nhất 01 khó khăn vướng mắc mà bạn đang gặp phải. Bạn đã có phương án để cải tiến và khắc phục chưa?",
            "<b>Câu 5.2:</b> Trong tháng bạn có mắc phải sai sót nào trong quá trình xử lý công việc không? Nếu có thì cách phòng ngừa sai sót của bạn là gì?",
            "<b>Câu 5.3:</b> Nêu ít nhất 01 cải tiến để góp phần nâng cao hiệu quả trong công việc.",
            "<b>Câu 5.4:</b> Bạn có mong muốn được đào tạo thêm kỹ năng/ kiến thức chuyên môn gì để giúp hoàn thành tốt công việc được giao?"
        ]
    },
    "q6": {
        "num": "Câu 6",
        "title": "Mục tiêu, dự định trong ngắn hạn (Câu 6.1)",
        "details": [
            "<b>Câu 6.1:</b> Nêu ít nhất một mục tiêu, dự định bạn muốn thực hiện/ khắc phục/ cải tiến trong tháng tới."
        ]
    },
    "q7": {
        "num": "Phần 2 - Câu 7",
        "title": "Chia sẻ về văn hóa ứng xử nơi công sở",
        "details": [
            "Hãy chia sẻ về hành vi (hoặc cá nhân) trong công ty mà bạn thấy có những ứng xử chưa phù hợp với môi trường làm việc và văn hóa nơi đây (hoặc chia sẻ câu chuyện góp ý cho văn hóa ứng xử của công ty)."
        ]
    },
    "q8": {
        "num": "Phần 2 - Câu 8",
        "title": "Cải thiện môi trường làm việc",
        "details": [
            "Hãy chia sẻ về mong muốn của bạn để cải thiện môi trường làm việc của công ty."
        ]
    },
    "q9": {
        "num": "Phần 3 - Câu 9",
        "title": "Bình chọn đồng nghiệp hỗ trợ hiệu quả nhất (Tặng sao ⭐)",
        "details": [
            "Hãy nêu tên đồng nghiệp đã hỗ trợ bạn hiệu quả nhất (giúp giải quyết vướng mắc, nỗ lực đạt được đơn hàng, đóng góp ý kiến giúp bạn làm việc tốt hơn) và tặng sao ⭐ (từ 1 đến 5 sao).",
            "<i>Lưu ý: Hãy bình chọn đồng nghiệp khác phòng ban của bạn nhé.</i>"
        ]
    },
    "q10": {
        "num": "Phần 3 - Câu 10",
        "title": "Góp ý đồng nghiệp (nếu có)",
        "details": [
            "Hãy nêu tên đồng nghiệp mà bạn muốn góp ý (lý do: thiếu trách nhiệm trong công việc, thiếu ý thức hỗ trợ đồng nghiệp...).",
            "<i>(Nếu không có ai cần góp ý, bạn có thể để trống).</i>"
        ]
    }
}


def render_question_box_html(q_key: str) -> str:
    """Tạo thẻ HTML hiển thị câu hỏi và các câu hỏi phụ chi tiết một cách trực quan."""
    info = FULL_QUESTIONS.get(q_key)
    if not info:
        return ""
    details_html = "".join(f"<div style='margin-top: 4px; font-size: 0.86rem; color: #CBD5E1; line-height: 1.5;'>• {d}</div>" for d in info["details"])
    return f"""<div style="background: rgba(30, 41, 59, 0.55); border-left: 3px solid #FF5A1F; border-radius: 6px; padding: 10px 14px; margin-top: 14px; margin-bottom: 6px;">
    <div style="font-size: 0.95rem; font-weight: 700; color: #F8FAFC;">
        <span style="color: #FF5A1F;">{info['num']}:</span> {info['title']}
    </div>
    {details_html}
</div>"""


QUESTION_TITLES = {
    "q1_cong_viec": "Câu 1: Báo cáo tổng quát các công việc đã thực hiện trong tháng (Câu 1.1)",
    "q2_kiem_tra_ct": "Câu 2: Báo cáo về công việc check chứng từ thanh toán và đẩy thanh toán (Câu 2.1 - 2.6)",
    "q3_bao_cao_dinh_ky": "Câu 3: Báo cáo về việc lập và gửi báo cáo định kỳ đến quản lý (Câu 3.1 & 3.2)",
    "q4_luu_tru": "Câu 4: Báo cáo về lưu trữ chứng từ thanh toán (Câu 4.1)",
    "q5_y_kien_cai_tien": "Câu 5: Các ý kiến đóng góp, vướng mắc, cải tiến (Câu 5.1 - 5.4)",
    "q6_muc_tieu": "Câu 6: Mục tiêu, dự định trong ngắn hạn (Câu 6.1)",
    "q7_van_hoa_hanh_vi": "Phần 2: Chia sẻ về hành vi hoặc câu chuyện góp ý văn hóa ứng xử",
    "q8_van_hoa_moi_truong": "Phần 2: Mong muốn để cải thiện môi trường làm việc của công ty",
    "q9_binh_chon_dong_nghiep": "Phần 3: Bình chọn đồng nghiệp hỗ trợ hiệu quả nhất & Tặng sao",
    "q10_gop_y_dong_nghiep": "Phần 3: Góp ý đồng nghiệp (nếu có)",
}


def refine_single_question(question_key: str, current_text: str, user_instruction: str, metrics: dict) -> str:
    """Dùng AI Gemini viết lại hoặc tinh chỉnh 1 câu hỏi cụ thể theo yêu cầu của người dùng."""
    gemini_key = secrets_store.load_gemini_key()
    if not gemini_key:
        return current_text

    q_title = QUESTION_TITLES.get(question_key, question_key)
    month = metrics.get("month", dt.date.today().month)
    year = metrics.get("year", dt.date.today().year)
    total_dmh = metrics.get("total_dmh_count", 0)
    amount_str = f"{metrics.get('total_payment_amount', 0.0) / 1e9:.2f} tỷ đồng" if metrics.get('total_payment_amount', 0.0) >= 1e9 else f"{metrics.get('total_payment_amount', 0.0):,.0f} đ"
    days = metrics.get("working_days", 0)
    avg_day = metrics.get("avg_dmh_per_day", 0.0)
    ts_h = metrics.get("timesheet_hours", 0.0)
    urgent = metrics.get("urgent_count", 0)

    prompt = f"""Bạn là trợ lý AI chuyên nghiệp cho Kế toán thanh toán Lê Quốc An (NV404 - Công ty Bách Liên / VietMRO).
Nhiệm vụ: Viết lại hoặc tinh chỉnh câu trả lời cho mục sau trong Bản tự đánh giá nhân sự tháng {month}/{year}:
MỤC ĐÁNH GIÁ: {q_title}

NỘI DUNG HIỆN TẠI:
{current_text}

YÊU CẦU CHỈNH SỬA TỪ NHÂN VIÊN:
{user_instruction if user_instruction else "Hãy trau chuốt lại câu chữ cho mượt mà, gãy gọn, chuyên nghiệp, khiêm tốn nhưng nêu bật được hiệu quả công việc."}

DỮ LIỆU CÔNG VIỆC THÁNG {month}/{year}:
- Số ngày làm việc: {days} ngày
- Số đơn PO: {total_dmh:,} đơn (trung bình {avg_day} đơn/ngày)
- Tổng tiền thanh toán: {amount_str}
- Đơn gấp: {urgent} đơn
- Giờ công Timesheet Odoo: {ts_h} giờ

QUY TẮC BẮT BUỘC:
- Đáp ứng chính xác yêu cầu chỉnh sửa của nhân viên.
- Giữ phong cách kế toán chuyên nghiệp, trung thực, logic.
- CHỈ TRẢ VỀ NỘI DUNG CÂU TRẢ LỜI MỚI, không bọc markdown ``` hay thêm lời chào/giải thích nào.
"""

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.3}
    }

    for model in GEMINI_MODELS:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={gemini_key}"
        try:
            r = requests.post(url, json=payload, timeout=20)
            if r.status_code == 200:
                txt = r.json()["candidates"][0]["content"]["parts"][0]["text"].strip()
                if txt.startswith("```"):
                    txt = re.sub(r"^```[a-zA-Z]*\s*", "", txt)
                    txt = re.sub(r"\s*```$", "", txt)
                return txt.strip()
        except Exception as e:
            logger.warning(f"Lỗi refine {model}: {e}")

    return current_text


def refine_section(section_num: int, current_answers: dict, user_instruction: str, metrics: dict) -> dict:
    """Dùng AI Gemini viết lại toàn bộ một Phần (Phần 1: Công việc, Phần 2: Văn hóa, hoặc Phần 3: Đồng nghiệp)."""
    gemini_key = secrets_store.load_gemini_key()
    if not gemini_key:
        return current_answers

    month = metrics.get("month", dt.date.today().month)
    year = metrics.get("year", dt.date.today().year)
    total_dmh = metrics.get("total_dmh_count", 0)
    amount_str = f"{metrics.get('total_payment_amount', 0.0) / 1e9:.2f} tỷ đồng" if metrics.get('total_payment_amount', 0.0) >= 1e9 else f"{metrics.get('total_payment_amount', 0.0):,.0f} đ"
    days = metrics.get("working_days", 0)
    avg_day = metrics.get("avg_dmh_per_day", 0.0)

    if section_num == 1:
        sec_name = "PHẦN 1: CÂU HỎI ĐÁNH GIÁ CÔNG VIỆC (Câu 1 đến Câu 6)"
        keys_needed = ["q1_cong_viec", "q2_kiem_tra_ct", "q3_bao_cao_dinh_ky", "q4_luu_tru", "q5_y_kien_cai_tien", "q6_muc_tieu"]
    elif section_num == 2:
        sec_name = "PHẦN 2: CHIA SẺ VỀ VĂN HÓA CÔNG TY (Câu 7 và Câu 8)"
        keys_needed = ["q7_van_hoa_hanh_vi", "q8_van_hoa_moi_truong"]
    else:
        sec_name = "PHẦN 3: BÌNH CHỌN / GÓP Ý ĐỒNG NGHIỆP (Câu 9 và Câu 10)"
        keys_needed = ["q9_binh_chon_dong_nghiep", "q10_gop_y_dong_nghiep"]

    curr_sub = {k: current_answers.get(k, "") for k in keys_needed}

    prompt = f"""Bạn là trợ lý AI chuyên nghiệp cho Kế toán thanh toán Lê Quốc An (NV404 - Công ty Bách Liên / VietMRO).
Nhiệm vụ: Viết lại hoặc tinh chỉnh toàn bộ {sec_name} trong Bản tự đánh giá nhân sự tháng {month}/{year}.

NỘI DUNG HIỆN TẠI:
{json.dumps(curr_sub, ensure_ascii=False, indent=2)}

YÊU CẦU CHỈNH SỬA TỪ NHÂN VIÊN CHO PHẦN NÀY:
{user_instruction if user_instruction else "Hãy trau chuốt lại câu chữ cho mượt mà, gãy gọn, chuyên nghiệp và súc tích hơn."}

DỮ LIỆU CÔNG VIỆC THÁNG {month}/{year}:
- Số ngày làm việc: {days} ngày
- Số đơn PO: {total_dmh:,} đơn (trung bình {avg_day} đơn/ngày)
- Tổng tiền thanh toán: {amount_str}

HÃY TRẢ VỀ DUY NHẤT MỘT ĐỐI TƯỢNG JSON với các key: {keys_needed}
Không kèm bất kỳ markdown hay văn bản nào khác ngoài JSON.
"""

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.3,
            "responseMimeType": "application/json"
        }
    }

    for model in GEMINI_MODELS:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={gemini_key}"
        try:
            r = requests.post(url, json=payload, timeout=25)
            if r.status_code == 200:
                txt = r.json()["candidates"][0]["content"]["parts"][0]["text"].strip()
                if txt.startswith("```"):
                    txt = re.sub(r"^```(?:json)?\s*", "", txt)
                    txt = re.sub(r"\s*```$", "", txt)
                data = json.loads(txt)
                res = dict(current_answers)
                res.update(data)
                return res
        except Exception as e:
            logger.warning(f"Lỗi refine section {model}: {e}")

    return current_answers


# -----------------------------------------------------------------------------
# 3. LẮP RÁP BẢN FEEDBACK HTML CHUẨN ODOO (TEMPLATE 97)
# -----------------------------------------------------------------------------
def render_appraisal_feedback_html(answers: dict) -> str:
    """Tạo chuỗi HTML bảng đánh giá 2 cột theo đúng cấu trúc Template 97 của Odoo."""
    def p_wrap(text: str) -> str:
        if not text:
            return "<p><br></p>"
        lines = text.strip().split("\n")
        paragraphs = []
        for line in lines:
            line_s = line.strip()
            if line_s:
                paragraphs.append(f"<p>{html.escape(line_s)}</p>")
        return "".join(paragraphs) if paragraphs else "<p><br></p>"

    # 10 câu trả lời (hỗ trợ cả biến thể tên key từ AI)
    a1 = p_wrap(answers.get("q1_cong_viec", ""))
    a2 = p_wrap(answers.get("q2_kiem_tra_ct", ""))
    a3 = p_wrap(answers.get("q3_bao_cao_dinh_ky", ""))
    a4 = p_wrap(answers.get("q4_luu_tru", ""))
    a5 = p_wrap(answers.get("q5_y_kien_cai_tien", ""))
    a6 = p_wrap(answers.get("q6_muc_tieu", ""))
    a7 = p_wrap(answers.get("q7_van_hoa_hanh_vi") or answers.get("q7_van_hoa_hanhvi", ""))
    a8 = p_wrap(answers.get("q8_van_hoa_moi_truong") or answers.get("q8_van_hoa_moitruong", ""))
    a9 = p_wrap(answers.get("q9_binh_chon_dong_nghiep", ""))
    a10 = p_wrap(answers.get("q10_gop_y_dong_nghiep", ""))

    html_content = f"""<div class="alert alert-info d-flex align-items-center gap-2" data-oe-protected="false">
    <i class="fs-4 fa fa-info-circle"></i>
    <h2 class="m-0">PHẢN HỒI CỦA NHÂN VIÊN (👩‍💼)</h2>
</div>
<table class="table table-bordered o_table" style="width: 1164.31px; margin-left: 5.5px;">
    <tbody>
        <tr style="height: 39.875px;">
            <td style="width: 493.859px; background-color: rgb(156, 198, 239);"><h3>Phần 1: Câu hỏi đánh giá công việc</h3></td>
            <td style="width: 669.465px; background-color: rgb(156, 198, 239);"><p><br></p></td>
        </tr>
        <tr style="height: 55.875px;">
            <td style="width: 317.922px;">
                <h5><span class="h5-fs"><strong>1.&nbsp;Báo cáo tổng quát các công việc đã thực hiện trong tháng</strong></span></h5>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 1.1: Liệt kê các công việc bạn đã xử lý trong tháng. Có công việc nào phát sinh mới/ được giao thêm không?</p>
            </td>
            <td style="width: 388.578px;">
                {a1}
            </td>
        </tr>
        <tr style="height: 172.797px;">
            <td style="width: 45%;">
                <h5><strong>2. Báo cáo về công việc check chứng từ thanh toán và đẩy thanh toán</strong></h5>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 2.1: Bạn đã nắm đầy đủ, chính xác và thực hiện đúng quy định về thẩm quyền phê duyệt các loại chứng từ thanh toán chưa?</p>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 2.2: Có khó khăn, vướng mắc gì trong việc thực hiện quy định về thẩm quyền phê duyệt chứng từ thanh toán hiện tại đang áp dụng không?</p>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 2.3: Bạn đã check chứng từ thanh toán sát sao và kỹ càng chưa?</p>
                <p>- Đã đảm bảo thanh toán đúng số tiền chưa, trong tháng có phát sinh thanh toán thừa trường hợp nào không? Nếu có ghi rõ nguyên nhân, NCC, DMH, PO</p>
                <p>- Nắm được đầy đủ, chính xác các quy định liên quan đến hợp đồng khi mua hàng hóa dịch vụ chưa? Bạn có thực hiện check hợp đồng theo đúng quy định khi check chứng từ thanh toán không?</p>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 2.4: Bạn có thanh toán kịp thời, đúng deadline (sáng gửi UNC từ 11h40, buổi chiều gửi UNC từ 17h) hoàn thành thanh toán trong ngày không?</p>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 2.5: Bạn có thông báo kịp thời trong ngày cho người lập đề nghị thanh toán về các Đơn mua hàng/ đề nghị thanh toán chưa được xử lý trong ngày không?</p>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 2.6: Nêu các kinh nghiệm của bạn đã thực hiện trong việc điều phối, cân đối, ưu tiên thanh toán khi dòng tiền hạn hẹp.</p>
            </td>
            <td style="width: 55%;">
                {a2}
            </td>
        </tr>
        <tr style="height: 61.875px;">
            <td style="width: 45%;">
                <h5><strong>3. Báo cáo về việc lập và gửi báo cáo định kỳ đến quản lý</strong></h5>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 3.1: Bạn có thực hiện đối chiếu số chi tiền hàng tuần so với sao kê ngân hàng và nộp báo cáo tuần/ tháng đúng hạn không?</p>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 3.2: Bạn có thực hiện gửi chứng từ nợ cho ngân hàng đúng hạn không?</p>
            </td>
            <td style="width: 55%;">
                {a3}
            </td>
        </tr>
        <tr style="height: 43.875px;">
            <td style="width: 45%;">
                <h5><strong>4. Báo cáo về lưu trữ chứng từ thanh toán</strong></h5>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 4.1: Bạn đã sắp xếp chứng từ phát sinh trong tháng gọn gàng, dễ tra cứu chưa?</p>
            </td>
            <td style="width: 55%;">
                {a4}
            </td>
        </tr>
        <tr style="height: 77.875px;">
            <td style="width: 45%;">
                <h5><strong>5. Các ý kiến đóng góp, vướng mắc, cải tiến</strong>&nbsp;</h5>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 5.1: Nêu ít nhất 01 khó khăn vướng mắc mà bạn đang gặp phải. Bạn đã có phương án để cải tiến và khắc phục chưa?</p>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 5.2: Trong tháng bạn có mắc phải lỗi/ sai sót gì trong công việc không? Bạn đã làm gì để khắc phục và hạn chế lặp lại?</p>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 5.3: Nêu ít nhất 01 đóng góp, cải tiến của bạn cho quy trình công việc bạn đang thực hiện để công việc hiệu quả hơn.</p>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 5.4: Nêu các đề xuất đào tạo về chuyên môn để bạn thực hiện công việc tốt hơn.</p>
            </td>
            <td style="width: 55%;">
                {a5}
            </td>
        </tr>
        <tr style="height: 43.875px;">
            <td style="width: 45%;">
                <h5><strong>6. Mục tiêu, dự định trong ngắn hạn</strong>&nbsp;</h5>
                <p>·&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Câu 6.1: Nêu ít nhất một mục tiêu, dự định bạn muốn thực hiện/ khắc phục/ cải tiến trong tháng tới</p>
            </td>
            <td style="width: 55%;">
                {a6}
            </td>
        </tr>
        <tr style="height: 39.875px;">
            <td style="width: 45%; background-color: rgb(156, 198, 239);"><h3>Phần 2: Chia sẻ về văn hóa công ty</h3></td>
            <td style="width: 55%; background-color: rgb(156, 198, 239);"><p><br></p></td>
        </tr>
        <tr style="height: 77.875px;">
            <td style="width: 45%;">
                <p>Hãy chia sẻ về hành vi (hoặc) cá nhân trong công ty mà bạn thấy có những ứng xử chưa phù hợp với môi trường làm việc và văn hóa nơi đây.(hoặc bạn có thể chia sẻ câu chuyện góp ý cho văn hóa ứng xử của công ty)</p>
            </td>
            <td style="width: 55%;">
                {a7}
            </td>
        </tr>
        <tr style="height: 59.875px;">
            <td style="width: 45%;">
                <p>Hãy chia sẻ về mong muốn của bạn để cải thiện môi trường làm việc của công ty</p>
            </td>
            <td style="width: 55%;">
                {a8}
            </td>
        </tr>
        <tr style="height: 39.875px;">
            <td style="width: 45%; background-color: rgb(156, 198, 239);"><h3>Phần 3: Bình chọn/Góp ý đồng nghiệp</h3></td>
            <td style="width: 55%; background-color: rgb(156, 198, 239);"><p><strong>Câu trả lời "Bắt buộc"</strong></p></td>
        </tr>
        <tr style="height: 107.875px;">
            <td style="width: 45%;">
                <p>Hãy nêu tên đồng nghiệp đã hỗ trợ bạn hiệu quả nhất.(Sự hỗ trợ này có thể về: giúp giải quyết vướng mắc, nỗ lực đạt được đơn hàng, đóng góp ý kiến giúp bạn làm viêc tốt hơn.)</p>
                <p>Bạn hãy tặng ⭐ cho đồng nghiệp đó, theo mức độ đánh giá của bạn:</p>
                <p>⭐ ⭐ ⭐ ⭐ ⭐: Hỗ trợ hiệu quả cao, cực nhanh, rõ ràng.</p>
                <p>⭐ ⭐ ⭐ ⭐ : Hỗ trợ hiệu quả đủ, nhanh vừa, rõ ràng.</p>
                <p>⭐ ⭐ ⭐ : Hỗ trợ hiệu quả đủ, chưa nhanh, rõ ràng,</p>
                <p>⭐ ⭐ : Hỗ trợ hiệu quả 1 phần, chưa nhanh, rõ ràng.</p>
                <p>⭐ : Hỗ trợ hiệu quả 1 phần, chưa nhanh, chưa rõ ràng.</p>
            </td>
            <td style="width: 55%;">
                {a9}
            </td>
        </tr>
        <tr style="height: 43.875px;">
            <td style="width: 45%;">
                <p>Hãy nêu tên đồng nghiệp mà bạn muốn góp ý.(Lý do góp ý có thể vì thiếu trách nhiệm trong công việc, thiếu ý thức hỗ trợ đồng nghiệp trong công việc...)</p>
            </td>
            <td style="width: 55%;">
                {a10}
            </td>
        </tr>
    </tbody>
</table>"""
    return html_content


def extract_answers_from_feedback_html(feedback_html: str) -> dict:
    """Bóc tách các câu trả lời từ chuỗi HTML employee_feedback của Odoo thành dict 10 câu hỏi."""
    if not feedback_html:
        return {}

    def html_to_plain(h: str) -> str:
        h = re.sub(r'<br\s*/?>', '\n', h, flags=re.I)
        h = re.sub(r'</?(p|div|li)[^>]*>', '\n', h, flags=re.I)
        h = re.sub(r'<[^>]+>', '', h)
        h = html.unescape(h)
        lines = [line.strip() for line in h.split('\n')]
        res = []
        for l in lines:
            if l or (res and res[-1]):
                res.append(l)
        return '\n'.join(res).strip()

    rows = re.findall(r'<tr[^>]*>(.*?)</tr>', feedback_html, re.DOTALL)
    extracted = {}
    row_map = {
        1: "q1_cong_viec",
        2: "q2_kiem_tra_ct",
        3: "q3_bao_cao_dinh_ky",
        4: "q4_luu_tru",
        5: "q5_y_kien_cai_tien",
        6: "q6_muc_tieu",
        8: "q7_van_hoa_hanh_vi",
        9: "q8_van_hoa_moi_truong",
        11: "q9_binh_chon_dong_nghiep",
        12: "q10_gop_y_dong_nghiep",
    }
    for idx, key in row_map.items():
        if idx < len(rows):
            cols = re.findall(r'<td[^>]*>(.*?)</td>', rows[idx], re.DOTALL)
            if len(cols) >= 2:
                ans_text = html_to_plain(cols[1])
                if ans_text:
                    extracted[key] = ans_text
    return extracted


# -----------------------------------------------------------------------------
# 4. KẾT NỐI ODOO: TÌM KIẾM, TẠO MỚI & LƯU PHIẾU ĐÁNH GIÁ (HR.APPRAISAL)
# -----------------------------------------------------------------------------
def get_user_employee_info(cfg: runner.OdooCfg) -> dict:
    """Lấy thông tin nhân viên của tài khoản Odoo hiện tại."""
    if not cfg or not cfg.complete:
        return {"id": DEFAULT_EMPLOYEE_ID, "name": "Lê Quốc An", "job_id": 269, "department_id": 43}
    try:
        uid, call, _ = odoo_po.connect(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure)
        emps = call("hr.employee", "search_read", [[("user_id", "=", uid)]], fields=["id", "name", "job_id", "department_id"])
        if emps:
            return emps[0]
    except Exception as e:
        logger.warning(f"Không lấy được thông tin employee: {e}")
    return {"id": DEFAULT_EMPLOYEE_ID, "name": "Lê Quốc An", "job_id": 269, "department_id": 43}


def get_appraisal_month_year(record: dict) -> tuple[int, int]:
    """Xác định tháng/năm đánh giá từ ngày tạo của phiếu.
    
    Quy ước nghiệp vụ chuẩn:
    - Phiếu tạo từ ngày 15 đến cuối tháng M -> Đánh giá cho tháng M (ví dụ tạo 29/09 -> Tháng 9).
    - Phiếu tạo từ ngày 1 đến ngày 14 của tháng M -> Đánh giá cho tháng M - 1 (ví dụ tạo 02/11 -> Tháng 10).
    """
    c_date_str = (record.get("create_date") or "")[:10]
    if not c_date_str:
        return 0, 0
    try:
        c_date = dt.date.fromisoformat(c_date_str)
        if c_date.day >= 15:
            return c_date.year, c_date.month
        else:
            prev_month = 12 if c_date.month == 1 else c_date.month - 1
            prev_year = c_date.year - 1 if c_date.month == 1 else c_date.year
            return prev_year, prev_month
    except Exception:
        return 0, 0


def find_monthly_appraisal(cfg: runner.OdooCfg, year: int, month: int) -> dict | None:
    """Tìm bản ghi đánh giá tháng của nhân viên trên Odoo."""
    if not cfg or not cfg.complete:
        return None
    try:
        uid, call, _ = odoo_po.connect(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure)
        emp = get_user_employee_info(cfg)
        emp_id = emp["id"]

        # Tìm theo feedback_template_id 97
        domain = [
            ("employee_id", "=", emp_id),
            ("feedback_template_id", "=", APPRAISAL_TEMPLATE_ID),
        ]
        records = call("hr.appraisal", "search_read", [domain], fields=[
            "id", "name", "display_name", "date_close", "state",
            "employee_feedback_published", "create_date", "employee_feedback"
        ], order="id desc")

        for r in records:
            r_year, r_month = get_appraisal_month_year(r)
            if r_year == year and r_month == month:
                return r

    except Exception as e:
        logger.error(f"Lỗi tìm kiếm appraisal trên Odoo: {e}")
    return None


def sync_appraisal_to_odoo(
    cfg: runner.OdooCfg,
    year: int,
    month: int,
    answers: dict,
    publish: bool = False,
    existing_id: int = None
) -> tuple[bool, str, int, str]:
    """Tạo mới hoặc cập nhật bản ghi hr.appraisal lên Odoo.
    
    Returns:
        (success, message, appraisal_id, odoo_url)
    """
    if not cfg or not cfg.complete:
        return False, "Chưa có thông tin kết nối Odoo.", 0, ""

    try:
        uid, call, _ = odoo_po.connect(cfg.url, cfg.db, cfg.user, cfg.key, cfg.insecure)
        emp = get_user_employee_info(cfg)
        emp_id = emp["id"]

        feedback_html = render_appraisal_feedback_html(answers)

        app_id = existing_id
        if not app_id:
            # Kiểm tra xem đã có bản ghi nào chưa
            found = find_monthly_appraisal(cfg, year, month)
            if found:
                app_id = found["id"]

        deadline = (dt.date.today() + dt.timedelta(days=30)).isoformat()

        if app_id:
            # Cập nhật bản ghi có sẵn
            vals = {"employee_feedback": feedback_html}
            if publish:
                vals["employee_feedback_published"] = True
            call("hr.appraisal", "write", [[app_id], vals])
            msg = f"Đã cập nhật thành công bản đánh giá #{app_id} trên Odoo!"
            if publish:
                msg += " (Đã đăng phản hồi gửi Quản lý duyệt)"
        else:
            # Đọc manager feedback template từ template 97
            tpl = call("hr.appraisal.template", "read", [APPRAISAL_TEMPLATE_ID], fields=["manager_feedback"])[0]
            mgr_fb = tpl.get("manager_feedback") or ""

            # Tạo mới bản ghi
            vals = {
                "employee_id": emp_id,
                "feedback_template_id": APPRAISAL_TEMPLATE_ID,
                "date_close": deadline,
                "manager_ids": [(6, 0, [DEFAULT_MANAGER_ID])],
                "employee_feedback": feedback_html,
                "manager_feedback": mgr_fb,
            }
            if publish:
                vals["employee_feedback_published"] = True

            app_id = call("hr.appraisal", "create", [vals])
            msg = f"Đã tạo mới thành công bản đánh giá #{app_id} trên Odoo!"
            if publish:
                msg += " (Đã đăng phản hồi gửi Quản lý duyệt)"

        odoo_url = f"{cfg.url.rstrip('/')}/web#id={app_id}&model=hr.appraisal&view_type=form"
        return True, msg, app_id, odoo_url

    except Exception as e:
        logger.error(f"Lỗi đồng bộ appraisal lên Odoo: {e}")
        return False, f"Lỗi đồng bộ Odoo: {e}", 0, ""
