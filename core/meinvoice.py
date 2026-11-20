# -*- coding: utf-8 -*-
"""Module tích hợp và tương tác API với MISA meInvoice InBot (Hóa đơn đầu vào).

Hỗ trợ:
1. Tự động xác thực JWT Token phiên web và nạp SubscriberId, OrganizationId từ /users/info.
2. Tra cứu & Quét danh sách hóa đơn đầu vào theo khoảng ngày qua endpoint /inbot/api/g1/.../invoices/v2.
3. Tải file PDF gốc hoặc in PDF trực tiếp từ máy chủ MISA.
4. Tải file XML hóa đơn gốc.
5. Đóng gói ZIP nén và lưu vào thư mục máy tính hoặc gửi qua trình duyệt.
"""
from concurrent.futures import ThreadPoolExecutor, as_completed
import datetime as dt
from io import BytesIO
import json
import os
from pathlib import Path
import re
import threading
import time
from typing import Any, Callable, Dict, List, Optional, Tuple
import zipfile

import pandas as pd
import requests

from core import secrets_store

DEFAULT_DOWNLOAD_DIR = Path("D:/Users/nv404/Downloads/HoaDon_meInvoice")

MISA_CLIENT_ID = "6004f9c46e59894da52e9d3a"
MISA_CLIENT_SECRET = "bWlzYS1pbmJvdC1hcHAtcHJvZHVjdGlvbi0yMDIx"
MISA_HEADER_KEY = "Zv9RaKV77DtHRNjUSRK996UX6"


class MeInvoiceClient:
    """Client giao tiếp trực tiếp với hệ thống hóa đơn MISA meInvoice InBot."""

    def __init__(
        self,
        token: str = "",
        base_url: str = "https://app3.meinvoice.vn",
        download_dir: Optional[Path] = None,
    ):
        self.base_url = base_url.rstrip("/")
        self.download_dir = Path(download_dir) if download_dir else DEFAULT_DOWNLOAD_DIR
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "vi",
            "ClientId": MISA_CLIENT_ID,
            "Client-Secret": MISA_CLIENT_SECRET,
            "Ue6ChgtmXQGMHvZw4BURFQxpg": MISA_HEADER_KEY,
        })
        self.token = ""
        self.user_info: Dict[str, Any] = {}
        self.subscriber_id: str = ""
        self.organization_id: str = ""
        self.tax_code: str = ""
        if token:
            self.set_token(token)

    def set_token(self, token: str):
        self.token = token.replace("Bearer ", "").strip()
        if self.token:
            self.session.headers["Authorization"] = f"Bearer {self.token}"
        elif "Authorization" in self.session.headers:
            del self.session.headers["Authorization"]

    def init_session(self) -> Tuple[bool, str]:
        """Gọi API /users/info để lấy SubscriberId, OrgId và thông tin người dùng."""
        if not self.token:
            return False, "Chưa cấu hình Token meInvoice."

        info_url = f"{self.base_url}/inbot/api/g1/users/info"
        try:
            r = self.session.get(info_url, timeout=15)
            if r.status_code == 200:
                data = r.json().get("Data", {})
                self.user_info = data
                self.subscriber_id = data.get("SubscriberId", "")
                orgs = data.get("AccessOnOrgs", [])
                self.organization_id = orgs[0] if orgs else ""
                self.tax_code = data.get("TaxCode", "")
                if self.tax_code:
                    self.session.headers["SubscriberCode"] = self.tax_code
                return True, f"Xác thực thành công người dùng: {data.get('FullName')} ({self.tax_code})"
            elif r.status_code in (401, 403):
                return False, f"Token meInvoice đã hết hạn ({r.status_code}). Vui lòng lấy Token mới."
            return False, f"Không thể kết nối meInvoice ({r.status_code}): {r.text[:200]}"
        except Exception as e:
            return False, f"Lỗi kết nối tới {self.base_url}: {e}"

    def search_invoices(
        self,
        from_date: str,
        to_date: str,
        page_size: int = 100,
        max_records: int = 0,
        progress_callback: Optional[Callable[[int, int, str], None]] = None,
    ) -> Tuple[bool, str, List[Dict[str, Any]], pd.DataFrame]:
        """
        Tìm kiếm danh sách hóa đơn đầu vào theo khoảng ngày (YYYY-MM-DD).
        - page_size: Mặc định 100 (tối đa theo chuẩn MISA API, giúp quét nhanh nhất).
        - max_records: Số lượng hóa đơn tối đa cần lấy. Nếu <= 0: Quét toàn bộ không giới hạn.
        """
        if not self.subscriber_id or not self.organization_id:
            ok, msg = self.init_session()
            if not ok:
                return False, msg, [], pd.DataFrame()

        url = f"{self.base_url}/inbot/api/g1/{self.subscriber_id}/{self.organization_id}/invoices/v2"

        f_iso = f"{from_date}T00:00:00"
        t_iso = f"{to_date}T23:59:59"

        all_items: List[Dict[str, Any]] = []
        skip = 0
        total = 0
        take_size = min(max(page_size, 1), 100)

        try:
            while True:
                params = {
                    "skip": skip,
                    "take": take_size,
                    "FromDate": f_iso,
                    "ToDate": t_iso,
                    "IsGetTotal": "true" if skip == 0 else "false",
                }
                r = self.session.get(url, params=params, timeout=25)
                if r.status_code != 200:
                    return False, f"Lỗi máy chủ meInvoice ({r.status_code}): {r.text[:200]}", [], pd.DataFrame()

                res = r.json()
                if not res.get("Success"):
                    return False, res.get("Message", "Lỗi tra cứu hóa đơn."), [], pd.DataFrame()

                data_block = res.get("Data", {})
                if skip == 0:
                    total = data_block.get("Total", 0)

                items = data_block.get("Data", [])
                if not items:
                    break

                all_items.extend(items)
                target_limit = min(total, max_records) if max_records > 0 else total
                if progress_callback:
                    progress_callback(
                        len(all_items),
                        target_limit if target_limit > 0 else len(all_items),
                        f"Đã quét {len(all_items):,}/{total:,} hóa đơn...",
                    )

                if len(all_items) >= total:
                    break
                if max_records > 0 and len(all_items) >= max_records:
                    break
                skip += take_size

            # Chuẩn hóa DataFrame
            rows = []
            for idx, it in enumerate(all_items, start=1):
                inv_id = it.get("InvoiceId") or it.get("Id", "")
                inv_no = str(it.get("InvoiceNo") or "").strip()
                inv_series = str(it.get("Series") or it.get("InvoiceSeries") or "").strip()

                raw_date = str(it.get("InvoiceDate") or "")
                date_str = raw_date.split("T")[0] if "T" in raw_date else raw_date

                seller_name = it.get("SellerName") or ""
                seller_tax = it.get("SellerTaxCode") or ""

                amt = it.get("TotalAmount") or 0.0
                try:
                    amt = float(amt)
                except (ValueError, TypeError):
                    amt = 0.0

                has_pdf = bool(it.get("IsHasPdf") or it.get("IsHasPdfClient"))
                has_xml = bool(it.get("IsHasXml", True))

                rows.append({
                    "STT": idx,
                    "Ký hiệu HĐ": inv_series,
                    "Số HĐ": inv_no,
                    "Ngày HĐ": date_str,
                    "Người bán / Nhà cung cấp": seller_name,
                    "MST Người bán": seller_tax,
                    "Tổng tiền (VND)": amt,
                    "Có PDF gốc": "Có" if has_pdf else "Tạo tự động",
                    "Có XML": "Có" if has_xml else "Không",
                    "ID meInvoice": inv_id,
                })

            df = pd.DataFrame(rows)
            return True, f"Tìm thấy {len(all_items):,} hóa đơn (Tổng trên hệ thống: {total:,} HĐ).", all_items, df

        except Exception as e:
            return False, f"Lỗi trong quá trình quét hóa đơn: {e}", [], pd.DataFrame()

    def download_single_invoice(
        self,
        invoice_item: Dict[str, Any],
        data_type: str = "PDF",
    ) -> List[Tuple[str, bytes]]:
        """
        Tải 1 hóa đơn. Trả về danh sách tuple (filename, bytes_content).
        Hỗ trợ định dạng: PDF, XML, ALL.
        """
        results = []
        inv_id = invoice_item.get("InvoiceId") or invoice_item.get("Id", "")
        if not inv_id:
            return results

        inv_no = str(invoice_item.get("InvoiceNo") or "").strip()
        series = str(invoice_item.get("Series") or invoice_item.get("InvoiceSeries") or "").strip()
        seller_tax = str(invoice_item.get("SellerTaxCode") or "").strip()

        base_name = f"{seller_tax}_{series}_{inv_no}" if seller_tax and inv_no else f"Invoice_{inv_id[:8]}"

        # 1. Tải PDF
        if data_type.upper() in ("PDF", "ALL"):
            has_pdf = bool(invoice_item.get("IsHasPdf") or invoice_item.get("IsHasPdfClient"))
            pdf_bytes = None
            if has_pdf:
                # Tải PDF nhà cung cấp phát hành
                u_pdf = f"{self.base_url}/inbot/api/g1/{self.subscriber_id}/{self.organization_id}/download/{inv_id}/pdf"
                try:
                    r = self.session.get(u_pdf, timeout=30)
                    if r.status_code == 429:
                        time.sleep(2.0)
                        r = self.session.get(u_pdf, timeout=30)
                    if r.status_code == 200 and ("pdf" in r.headers.get("Content-Type", "") or r.content.startswith(b"%PDF")):
                        pdf_bytes = r.content
                except Exception:
                    pass

            if not pdf_bytes:
                # Nếu không có PDF gốc từ NCC, gọi API in PDF từ dữ liệu XML chuẩn meInvoice
                u_print = f"{self.base_url}/inbot/api/g1/{self.subscriber_id}/{self.organization_id}/invoices/print-pdf"
                try:
                    r = self.session.get(u_print, params={"invoiceId": inv_id}, timeout=30)
                    if r.status_code == 429:
                        time.sleep(2.0)
                        r = self.session.get(u_print, params={"invoiceId": inv_id}, timeout=30)
                    if r.status_code == 200 and ("pdf" in r.headers.get("Content-Type", "") or r.content.startswith(b"%PDF")):
                        pdf_bytes = r.content
                except Exception:
                    pass

            if pdf_bytes:
                results.append((f"{base_name}.pdf", pdf_bytes))

        # 2. Tải XML
        if data_type.upper() in ("XML", "ALL"):
            u_xml = f"{self.base_url}/inbot/api/g1/{self.subscriber_id}/{self.organization_id}/download/{inv_id}/xml"
            try:
                r = self.session.get(u_xml, timeout=30)
                if r.status_code == 429:
                    time.sleep(2.0)
                    r = self.session.get(u_xml, timeout=30)
                if r.status_code == 200:
                    results.append((f"{base_name}.xml", r.content))
            except Exception:
                pass

        return results

    def download_invoices_batch(
        self,
        invoice_items: List[Dict[str, Any]],
        data_type: str = "PDF",
        target_dir: Optional[Path] = None,
        create_zip: bool = True,
        max_workers: int = 4,
        delay_between_requests: float = 0.04,
        skip_existing: bool = True,
        progress_callback: Optional[Callable[[int, int, str], None]] = None,
    ) -> Dict[str, Any]:
        """
        Tải danh sách hóa đơn đa luồng an toàn (Polite Multi-threading).
        - max_workers: Mặc định 4 luồng (vừa nhanh vừa hoàn toàn an toàn, không kích hoạt WAF/Rate Limiting của MISA).
        - delay_between_requests: Giãn cách nhẹ 0.04s giữa các lượt gọi.
        - skip_existing: Nếu file đã tồn tại trong target_dir (> 500 bytes) thì tự động bỏ qua không tải lại mạng.
        - create_zip: Nếu False, chỉ lưu trực tiếp ra ổ đĩa target_dir (tiết kiệm RAM tối đa).
        - progress_callback: Được gọi trực tiếp từ Main Thread giúp cập nhật mượt mà UI Streamlit.
        """
        if not self.subscriber_id or not self.organization_id:
            ok, msg = self.init_session()
            if not ok:
                return {"success": False, "message": msg, "downloaded": 0, "skipped": 0, "zip_bytes": None, "saved_files": [], "errors": [msg]}

        out_dir = Path(target_dir) if target_dir else (None if create_zip else self.download_dir)
        if out_dir:
            out_dir.mkdir(parents=True, exist_ok=True)

        total_invoices = len(invoice_items)
        if total_invoices == 0:
            return {"success": True, "downloaded": 0, "skipped": 0, "total_requested": 0, "saved_files": [], "zip_bytes": None, "target_dir": str(out_dir or ""), "errors": []}

        # Cấu hình pool kết nối cho đa luồng
        pool_size = max(max_workers * 2, 16)
        adapter = requests.adapters.HTTPAdapter(pool_connections=pool_size, pool_maxsize=pool_size, max_retries=2)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

        zip_buf = BytesIO() if create_zip else None
        master_zip = zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) if create_zip else None
        zip_lock = threading.Lock()

        saved_files: List[str] = []
        errors: List[str] = []
        skipped_count = 0
        success_count = 0

        def _worker(item: Dict[str, Any]):
            inv_no = str(item.get("InvoiceNo") or "").strip()
            series = str(item.get("Series") or item.get("InvoiceSeries") or "").strip()
            seller_tax = str(item.get("SellerTaxCode") or "").strip()
            inv_id = str(item.get("InvoiceId") or item.get("Id", "")).strip()
            base_name = f"{seller_tax}_{series}_{inv_no}" if seller_tax and inv_no else f"Invoice_{inv_id[:8]}"

            # Kiểm tra xem file đã có sẵn trên máy chưa nếu skip_existing=True
            if out_dir and skip_existing:
                ext = ".pdf" if data_type.upper() == "PDF" else (".xml" if data_type.upper() == "XML" else "")
                if ext:
                    expected_p = out_dir / f"{base_name}{ext}"
                    if expected_p.exists() and expected_p.stat().st_size > 500:
                        return True, [f"{base_name}{ext}"], None, True
                else:
                    # Cả PDF và XML
                    p_pdf = out_dir / f"{base_name}.pdf"
                    p_xml = out_dir / f"{base_name}.xml"
                    if p_pdf.exists() and p_xml.exists() and p_pdf.stat().st_size > 500:
                        return True, [f"{base_name}.pdf", f"{base_name}.xml"], None, True

            if delay_between_requests > 0:
                time.sleep(delay_between_requests)

            try:
                files = self.download_single_invoice(item, data_type=data_type)
                if files:
                    written_names = []
                    for fname, content in files:
                        if out_dir:
                            f_path = out_dir / fname
                            f_path.write_bytes(content)
                            written_names.append(fname)
                        if master_zip:
                            with zip_lock:
                                master_zip.writestr(fname, content)
                            written_names.append(fname)
                    return True, written_names, None, False
                else:
                    return False, [], f"HĐ số {inv_no}: Máy chủ không trả về file.", False
            except Exception as e:
                return False, [], f"HĐ số {inv_no}: Lỗi {e}", False

        completed_count = 0
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            future_to_item = {executor.submit(_worker, it): it for it in invoice_items}
            for f in as_completed(future_to_item):
                completed_count += 1
                it = future_to_item[f]
                inv_no = str(it.get("InvoiceNo") or "").strip()
                seller = str(it.get("SellerName") or "").strip()
                short_seller = (seller[:25] + "...") if len(seller) > 25 else seller

                try:
                    ok, fnames, err, is_skipped = f.result()
                    if ok:
                        success_count += 1
                        if is_skipped:
                            skipped_count += 1
                        else:
                            saved_files.extend(fnames)
                    else:
                        if err:
                            errors.append(err)
                except Exception as e:
                    errors.append(f"HĐ số {inv_no}: Lỗi {e}")

                # GỌI CALLBACK TỪ MAIN THREAD - Streamlit cập nhật 100% thời gian thực
                if progress_callback:
                    status_note = "Đã có sẵn trên máy" if (ok and is_skipped) else short_seller
                    progress_callback(
                        completed_count,
                        total_invoices,
                        f"Đang xử lý {completed_count:,}/{total_invoices:,} (HĐ: {inv_no} - {status_note})",
                    )

        if master_zip:
            with zip_lock:
                master_zip.close()
            zip_buf.seek(0)
            zip_bytes = zip_buf.getvalue() if success_count > 0 else None
        else:
            zip_bytes = None

        return {
            "success": success_count > 0,
            "downloaded": success_count - skipped_count,
            "skipped": skipped_count,
            "total_requested": total_invoices,
            "saved_files": saved_files,
            "zip_bytes": zip_bytes,
            "target_dir": str(out_dir or ""),
            "errors": errors,
        }

    def request_misa_export_email(
        self,
        invoice_items: List[Dict[str, Any]],
        email: str,
        file_type: int = 1,
        merge_folder: bool = True,
    ) -> Tuple[bool, str]:
        """
        Gửi yêu cầu lên máy chủ MISA để nén toàn bộ hóa đơn chạy ngầm trên Cloud
        và gửi liên kết tải file ZIP về email (tương tự chức năng Tải hóa đơn hàng loạt của MISA).
        - file_type: 1 (Bản thể hiện và XML), 2 (Chỉ PDF), 3 (Chỉ XML).
        - merge_folder: True (gộp tất cả vào 1 thư mục), False (mỗi HĐ là 1 thư mục).
        """
        if not self.subscriber_id or not self.organization_id:
            ok, msg = self.init_session()
            if not ok:
                return False, msg

        url = f"{self.base_url}/inbot/api/g1/{self.subscriber_id}/{self.organization_id}/download/v2/zip"
        inv_ids = [it.get("InvoiceId") or it.get("Id") for it in invoice_items if (it.get("InvoiceId") or it.get("Id"))]
        if not inv_ids:
            return False, "Không có hóa đơn nào được chọn để đóng gói."

        full_name = self.user_info.get("FullName", "Kế toán")
        payload = {
            "LstInvID": inv_ids,
            "FileType": file_type,
            "FileInFolder": 2 if merge_folder else 1,
            "ListEmail": [email.strip()],
            "IsBackGround": True,
            "CustomerName": full_name,
            "DateDownload": dt.datetime.now().isoformat(),
            "IsCheckThirdParty": False,
            "IsInbot": True,
        }
        try:
            r = self.session.post(url, json=payload, timeout=25)
            if r.status_code == 200:
                res = r.json()
                if res.get("Success"):
                    return True, f"MISA đã tiếp nhận yêu cầu đóng gói {len(inv_ids):,} hóa đơn. Link tải file ZIP sẽ được MISA gửi tới email {email} sau vài phút."
                return False, res.get("Message", "MISA từ chối tạo gói tải hàng loạt.")
            return False, f"Lỗi máy chủ MISA ({r.status_code}): {r.text[:200]}"
        except Exception as e:
            return False, f"Lỗi gửi yêu cầu: {e}"
