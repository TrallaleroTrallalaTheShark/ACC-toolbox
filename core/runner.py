"""Chạy các script có sẵn trong thư mục tạm riêng cho mỗi lượt, rồi xóa thư mục đó ngay khi có kết quả."""
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
from core import bank_balance_report

ROOT = Path(__file__).resolve().parent.parent
TOOLS_DIR = ROOT / "tools"
WORK_ROOT = Path(os.environ.get("DOICHIEU_WORK") or tempfile.gettempdir()) / "doichieu_jobs"
STALE_SECONDS = 2 * 3600  # thư mục tạm sót lại (do server tắt giữa chừng) quá 2 giờ thì bị dọn
TIMEOUT = 900
ODOO_MODEL = "account.misa.bank.transaction"


@dataclass
class OdooCfg:
    url: str = ""
    db: str = ""
    user: str = ""
    key: str = ""
    insecure: bool = False

    @property
    def complete(self):
        return all((self.url, self.db, self.user, self.key))


def odoo_defaults() -> OdooCfg:
    e = os.environ.get
    return OdooCfg(e("ODOO_URL", ""), e("ODOO_DB", ""), e("ODOO_USER", ""), e("ODOO_API_KEY", ""),
                   e("ODOO_INSECURE", "").lower() in ("1", "true", "yes"))


@dataclass
class JobResult:
    ok: bool
    error: str = ""
    detail: str = ""                 # đầu ra console để mở ra xem khi lỗi
    xlsx_name: str = ""
    xlsx_bytes: bytes = b""
    log_text: str = ""
    subtitle: str = ""
    metrics: dict = field(default_factory=dict)
    tables: dict = field(default_factory=dict)
    daily_balance_df: pd.DataFrame = field(default_factory=pd.DataFrame)
    daily_balance_xlsx_bytes: bytes = b""
    daily_balance_xlsx_name: str = ""
    daily_variances_df: pd.DataFrame = field(default_factory=pd.DataFrame)
    dhp_detail_df: pd.DataFrame = field(default_factory=pd.DataFrame)


@dataclass
class OdooBankResult:
    ok: bool
    error: str = ""
    detail: str = ""
    xlsx_name: str = ""
    xlsx_bytes: bytes = b""
    log_text: str = ""
    total_count: int = 0
    total_credit: float = 0.0
    total_debit: float = 0.0
    banks_count: int = 0
    df_summary: pd.DataFrame = field(default_factory=pd.DataFrame)
    df_transactions: pd.DataFrame = field(default_factory=pd.DataFrame)
    df_pending: pd.DataFrame = field(default_factory=pd.DataFrame)


def cleanup_old():
    if not WORK_ROOT.exists():
        return
    now = time.time()
    for d in WORK_ROOT.iterdir():
        try:
            if d.is_dir() and now - d.stat().st_mtime > STALE_SECONDS:
                shutil.rmtree(d, ignore_errors=True)
        except OSError:
            pass


def _safe_name(name: str, default: str) -> str:
    base = re.sub(r'[\\/:*?"<>|]', "_", os.path.basename(name or "")).strip()
    return base or default


def _run_py(script, args, env_extra=None, secrets=()):
    env = {**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1", **(env_extra or {})}
    p = subprocess.run([sys.executable, str(TOOLS_DIR / script), *map(str, args)], capture_output=True,
                       env=env, timeout=TIMEOUT, cwd=str(TOOLS_DIR))
    out = (p.stdout.decode("utf-8", "replace") + "\n" + p.stderr.decode("utf-8", "replace")).strip()
    for s in secrets:
        if s:
            out = out.replace(s, "***")
    return p.returncode, out


def _last_line(out: str) -> str:
    lines = [l.strip() for l in out.splitlines() if l.strip()]
    return lines[-1] if lines else "Không có thông báo lỗi."


def _check_misa(path: Path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if "Data" in wb.sheetnames:
        return None
    seen = " ".join(str(c) for ws in wb.worksheets[:1] for r in ws.iter_rows(min_row=1, max_row=15, values_only=True)
                    for c in r if c is not None)
    if "Số chứng từ" not in seen:
        return "File này không giống file Thu/chi tiền xuất từ MISA (không thấy cột 'Số chứng từ'). Hãy xuất lại từ MISA."


def _check_odoo(path: Path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    if not ({"Giao dịch", "Data"} & set(wb.sheetnames)):
        return "File Odoo cần có sheet 'Giao dịch' (hoặc 'Data'). Đó là file do công cụ lấy dữ liệu Odoo xuất ra."


def _num(x):
    try:
        return int(str(x).replace(",", "").replace(".", "").strip())
    except ValueError:
        return None


def load_result(path: Path):
    """Đọc phần tóm tắt và các bảng cần xem từ file Excel kết quả."""
    import openpyxl
    metrics, subtitle = {}, ""
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        rows = list(wb["Tóm tắt"].iter_rows(values_only=True))
        subtitle = str(rows[1][0] or "")
        i = next(i for i, r in enumerate(rows) if r and r[0] and "KIỂM TRA BẢO TOÀN" in str(r[0]).upper())
        v, sub = rows[i + 1], rows[i + 2] if i + 2 < len(rows) else ()
        nb = str(v[5] or "").split("/")
        metrics = {
            "cons_ok": "ĐẠT" in str(v[0]).upper() and "KHÔNG" not in str(v[0]).upper(),
            "cons_text": str(v[0] or ""), "cons_sub": str(sub[0] or "") if sub else "",
            "n_need": _num(v[1]), "sum_abs": _num(v[3]),
            "nb_need": _num(nb[0]) if nb else None, "nb_total": _num(nb[1]) if len(nb) > 1 else None,
            "n_watch": _num(v[7]),
        }
    except Exception:
        metrics = {}
    tables = {}
    try:
        with pd.ExcelFile(path) as xls:
            for key, sheet, header in (
                ("need", "Cần xử lý", 0),
                ("sug", "Gợi ý ghép", 1),
                ("nb", "Chuyển nội bộ", 0),
                ("chi", "Chi - Tất cả", 0),
                ("thu", "Thu (Có)", 0),
            ):
                if sheet in xls.sheet_names:
                    df = pd.read_excel(xls, sheet_name=sheet, header=header, dtype=object)
                    df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
                    tables[key] = df
                else:
                    tables[key] = pd.DataFrame()
            if "Chi TK DHP (tab Quỹ)" in xls.sheet_names:
                df_dhp = pd.read_excel(xls, sheet_name="Chi TK DHP (tab Quỹ)", header=0, dtype=object)
                tables["dhp"] = df_dhp.dropna(axis=1, how="all").dropna(axis=0, how="all")
            elif "Chi - Tất cả" in xls.sheet_names and not tables["chi"].empty:
                df_chi_all = tables["chi"]
                tables["dhp"] = df_chi_all[df_chi_all["Nhóm"] == "Chi TK DHP (hạch toán tab Quỹ MISA)"].dropna(axis=1, how="all").dropna(axis=0, how="all")
            else:
                tables["dhp"] = pd.DataFrame()
    except Exception:
        tables = {k: pd.DataFrame() for k in ("need", "sug", "nb", "chi", "thu", "dhp")}
    return metrics, subtitle, tables


def run_reconcile(*, d_from, d_to, misa_name="", misa_bytes=None,
                  misa_quy_name="", misa_quy_bytes=None,
                  odoo_bytes=None, odoo_name="",
                  bank_files: list | None = None,
                  cfg: OdooCfg | None = None,
                  on_step=None) -> JobResult:
    say = on_step or (lambda m: None)
    cleanup_old()
    job = WORK_ROOT / uuid.uuid4().hex
    job.mkdir(parents=True, exist_ok=True)
    secrets = (cfg.key,) if cfg else ()
    try:
        # 1. Nạp / Lấy file MISA tab Ngân hàng
        if misa_bytes is None:
            say(f"Đang lấy chứng từ hạch toán MISA từ Odoo ({d_from:%d/%m/%Y} đến {d_to:%d/%m/%Y})...")
            misa_path = job / f"odoo_phieu_{d_from}_{d_to}.xlsx"
            args_misa = ["--model", "account.payment", "--from", f"{d_from}", "--to", f"{d_to}", "--out", misa_path]
            if cfg and cfg.insecure:
                args_misa.append("--insecure")
            code_m, out_m = _run_py("odoo_lay_giaodich.py", args_misa,
                                    {"ODOO_URL": cfg.url, "ODOO_DB": cfg.db, "ODOO_USER": cfg.user, "ODOO_API_KEY": cfg.key},
                                    secrets)
            if code_m != 0 or not misa_path.exists():
                return JobResult(False, "Không lấy được chứng từ hạch toán từ Odoo: " + _last_line(out_m), out_m)
            m_cnt = re.search(r"Đã xuất ([\d,\.]+) phiếu", out_m)
            say(f"Đã lấy {m_cnt.group(1)} chứng từ MISA từ Odoo." if m_cnt else "Đã lấy xong chứng từ MISA từ Odoo.")
        else:
            misa_path = job / _safe_name(misa_name, "MISA.xlsx")
            misa_path.write_bytes(misa_bytes)
            say("Đang kiểm tra file MISA...")
            try:
                err = _check_misa(misa_path)
            except Exception:
                err = "Không mở được file MISA. Hãy kiểm tra đó là file .xlsx nguyên bản, chưa bị hỏng."
            if err:
                return JobResult(False, err)

        # 2. Nạp file MISA tab Quỹ (nếu có)
        df_misa_quy = None
        misa_quy_path = None
        if misa_quy_bytes:
            say("Đang nạp file MISA tab Quỹ (phân hệ tiền mặt / DHP)...")
            misa_quy_path = job / _safe_name(misa_quy_name, "DHP_Quy.xlsx")
            misa_quy_path.write_bytes(misa_quy_bytes)
            try:
                df_misa_quy = bank_balance_report.load_misa_file(misa_quy_path, is_quy=True)
            except Exception as e:
                say(f"Cảnh báo: Không nạp được file MISA Quỹ ({e}), sẽ bỏ qua.")

        # 3. Nạp / Lấy file sao kê ngân hàng
        bank_files_data = None
        if bank_files:
            say(f"Đang phân tích {len(bank_files)} file sao kê ngân hàng tải lên...")
            parsed_bank_list = []
            for b_name, b_bytes in bank_files:
                parsed = bank_balance_report.parse_single_bank_excel(b_bytes, b_name)
                parsed_bank_list.append(parsed)
            bank_files_data = parsed_bank_list
            df_odoo_bank = bank_balance_report.bank_statements_to_odoo_format(parsed_bank_list)
            odoo_path = job / "odoo_giaodich_bank_upload.xlsx"
            with pd.ExcelWriter(odoo_path, engine="openpyxl") as writer:
                df_odoo_bank.to_excel(writer, sheet_name="Giao dịch", index=False)
                summary_rows = []
                for p in parsed_bank_list:
                    txs = p.get("transactions", [])
                    summary_rows.append({
                        "Ngân hàng": p.get("bank_code", ""),
                        "Tài khoản (sổ)": p.get("acct_key", ""),
                        "Số giao dịch": len(txs),
                        "Tổng ghi có (vào)": sum(t.get("credit", 0) for t in txs),
                        "Tổng ghi nợ (ra)": sum(t.get("debit", 0) for t in txs),
                        "Chưa khớp phiếu (dòng)": 0,
                    })
                pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Tóm tắt", index=False)
        elif odoo_bytes is None:
            say(f"Đang lấy sao kê ngân hàng từ Odoo ({d_from:%d/%m/%Y} đến {d_to:%d/%m/%Y})...")
            odoo_path = job / f"odoo_giaodich_{d_from}_{d_to}.xlsx"
            args = ["--model", ODOO_MODEL, "--from", f"{d_from}", "--to", f"{d_to}", "--out", odoo_path]
            if cfg and cfg.insecure:
                args.append("--insecure")
            code, out = _run_py("odoo_lay_giaodich.py", args,
                                {"ODOO_URL": cfg.url, "ODOO_DB": cfg.db, "ODOO_USER": cfg.user, "ODOO_API_KEY": cfg.key},
                                secrets)
            if code != 0 or not odoo_path.exists():
                return JobResult(False, "Không lấy được dữ liệu sao kê từ Odoo: " + _last_line(out), out)
            m = re.search(r"Đã xuất ([\d,\.]+) dòng", out)
            say(f"Đã lấy {m.group(1)} dòng sao kê từ Odoo." if m else "Đã lấy xong sao kê Odoo.")
        else:
            odoo_path = job / _safe_name(odoo_name, "odoo_giaodich.xlsx")
            odoo_path.write_bytes(odoo_bytes)
            say("Đang kiểm tra file Odoo...")
            try:
                err = _check_odoo(odoo_path)
            except Exception:
                err = "Không mở được file Odoo. Hãy kiểm tra đó là file .xlsx nguyên bản."
            if err:
                return JobResult(False, err)

        say("Đang đối chiếu, bước này mất vài giây...")
        name = f"{d_from}" if d_from == d_to else f"{d_from}_{d_to}"
        out_dir = job / "ketqua"
        args_dc = [odoo_path, misa_path, "--out-dir", out_dir, "--name", name]
        if misa_quy_path and misa_quy_path.exists():
            args_dc.extend(["--misa-quy", str(misa_quy_path)])
        code, out = _run_py("doi_chieu_odoo_misa.py", args_dc, secrets=secrets)
        found = re.findall(r"Đã xuất:\s*(.+)", out)
        xlsx = Path(found[-1].strip()) if found else None
        if code != 0 or not xlsx or not xlsx.exists():
            return JobResult(False, "Đối chiếu không chạy xong: " + _last_line(out), out)

        say("Đang đọc kết quả đối chiếu...")
        metrics, subtitle, tables = load_result(xlsx)
        log_file = xlsx.with_suffix(".log")

        say("Đang lập Bảng kiểm soát số dư 10 tài khoản trọng yếu...")
        try:
            df_misa_nh = bank_balance_report.load_misa_file(misa_path, is_quy=False)
            odoo_txs = bank_balance_report.load_odoo_transactions(odoo_path)
            df_sum, df_var, df_dhp_det = bank_balance_report.build_daily_balance_summary(
                d_from=d_from,
                d_to=d_to,
                df_misa_nh=df_misa_nh,
                df_misa_quy=df_misa_quy,
                odoo_transactions=odoo_txs,
                bank_files_data=bank_files_data,
                df_nb=tables.get("nb"),
                df_chi=tables.get("chi"),
                df_thu=tables.get("thu"),
            )
            date_lbl = f"{d_from:%d/%m/%Y}" if d_from == d_to else f"{d_from:%d/%m/%Y} - {d_to:%d/%m/%Y}"
            bal_xlsx_bytes = bank_balance_report.export_daily_balance_excel(
                df_summary=df_sum,
                df_variances=df_var,
                df_dhp_detail=df_dhp_det,
                report_date_str=date_lbl,
                creator_name="Lê Quốc An"
            )
            bal_xlsx_name = f"Bao_cao_so_du_ngan_hang_{d_from}.xlsx" if d_from == d_to else f"Bao_cao_so_du_ngan_hang_{d_from}_{d_to}.xlsx"
        except Exception as ex_bal:
            df_sum = pd.DataFrame()
            bal_xlsx_bytes = b""
            bal_xlsx_name = ""
            df_var = pd.DataFrame()
            df_dhp_det = pd.DataFrame()
            say(f"Cảnh báo tạo Báo cáo số dư: {ex_bal}")

        return JobResult(
            True, detail=out, xlsx_name=xlsx.name, xlsx_bytes=xlsx.read_bytes(),
            log_text=log_file.read_text(encoding="utf-8", errors="replace") if log_file.exists() else out,
            subtitle=subtitle, metrics=metrics, tables=tables,
            daily_balance_df=df_sum,
            daily_balance_xlsx_bytes=bal_xlsx_bytes,
            daily_balance_xlsx_name=bal_xlsx_name,
            daily_variances_df=df_var,
            dhp_detail_df=df_dhp_det,
        )
    except subprocess.TimeoutExpired:
        return JobResult(False, f"Quá {TIMEOUT // 60} phút mà chưa xong, lượt chạy đã bị dừng.")
    except Exception as e:
        return JobResult(False, f"Có lỗi không lường trước: {type(e).__name__}", str(e))
    finally:
        shutil.rmtree(job, ignore_errors=True)


def run_fetch_odoo_transactions(*, cfg: OdooCfg, d_from, d_to, journal: str = "", raw: bool = False,
                                on_step=None) -> OdooBankResult:
    """Lấy toàn bộ giao dịch của toàn bộ ngân hàng (hoặc 1 ngân hàng) từ Odoo."""
    say = on_step or (lambda m: None)
    cleanup_old()
    job = WORK_ROOT / uuid.uuid4().hex
    job.mkdir(parents=True, exist_ok=True)
    secrets = (cfg.key,) if cfg else ()
    try:
        say(f"Đang kết nối Odoo và lấy giao dịch từ {d_from:%d/%m/%Y} đến {d_to:%d/%m/%Y}...")
        odoo_path = job / f"odoo_giaodich_{d_from}_{d_to}.xlsx"
        args = ["--model", ODOO_MODEL, "--from", str(d_from), "--to", str(d_to), "--out", str(odoo_path)]
        if journal:
            args.extend(["--journal", str(journal)])
        if raw:
            args.append("--raw")
        if cfg.insecure:
            args.append("--insecure")

        code, out = _run_py(
            "odoo_lay_giaodich.py",
            args,
            {"ODOO_URL": cfg.url, "ODOO_DB": cfg.db, "ODOO_USER": cfg.user, "ODOO_API_KEY": cfg.key},
            secrets
        )
        if code != 0 or not odoo_path.exists():
            return OdooBankResult(False, "Không lấy được dữ liệu từ Odoo: " + _last_line(out), out)

        say("Đang nạp bảng dữ liệu giao dịch...")
        df_summary = pd.DataFrame()
        df_trans = pd.DataFrame()
        df_pending = pd.DataFrame()
        try:
            df_summary = pd.read_excel(odoo_path, sheet_name="Tóm tắt")
            if not df_summary.empty and "Ngân hàng" in df_summary.columns:
                df_summary = df_summary.dropna(subset=["Ngân hàng"]).copy()
        except Exception:
            pass
        try:
            df_trans = pd.read_excel(odoo_path, sheet_name="Giao dịch")
        except Exception:
            pass
        try:
            df_pending = pd.read_excel(odoo_path, sheet_name="Chưa khớp phiếu")
        except Exception:
            pass

        total_count = len(df_trans)
        total_credit = 0.0
        total_debit = 0.0
        banks_count = 0
        if not df_summary.empty:
            tot_row = df_summary[df_summary["Ngân hàng"].astype(str).str.upper() == "TỔNG"]
            if not tot_row.empty:
                r = tot_row.iloc[0]
                total_credit = float(r.get("Tổng ghi có (vào)", 0) or 0)
                total_debit = float(r.get("Tổng ghi nợ (ra)", 0) or 0)
            banks_count = df_summary[df_summary["Ngân hàng"].astype(str).str.upper() != "TỔNG"]["Ngân hàng"].nunique()
        elif not df_trans.empty:
            if "Ghi có (tiền vào)" in df_trans.columns:
                total_credit = float(pd.to_numeric(df_trans["Ghi có (tiền vào)"], errors="coerce").sum())
            if "Ghi nợ (tiền ra)" in df_trans.columns:
                total_debit = float(pd.to_numeric(df_trans["Ghi nợ (tiền ra)"], errors="coerce").sum())
            if "Ngân hàng" in df_trans.columns:
                banks_count = df_trans["Ngân hàng"].nunique()

        say(f"Hoàn tất: Đã lấy thành công {total_count:,} giao dịch ({banks_count} ngân hàng)!")
        return OdooBankResult(
            ok=True,
            xlsx_name=odoo_path.name,
            xlsx_bytes=odoo_path.read_bytes(),
            log_text=out,
            total_count=total_count,
            total_credit=total_credit,
            total_debit=total_debit,
            banks_count=banks_count,
            df_summary=df_summary,
            df_transactions=df_trans,
            df_pending=df_pending
        )
    except subprocess.TimeoutExpired:
        return OdooBankResult(False, f"Quá {TIMEOUT // 60} phút mà chưa xong, lượt chạy đã bị dừng.")
    except Exception as e:
        return OdooBankResult(False, f"Có lỗi không lường trước: {type(e).__name__}", str(e))
    finally:
        shutil.rmtree(job, ignore_errors=True)
