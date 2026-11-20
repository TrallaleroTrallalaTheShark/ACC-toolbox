# -*- coding: utf-8 -*-
"""Tách file PDF giấy báo nợ MSB thành từng trang, đặt tên theo mã DMH. Xử lý trong bộ nhớ, không cần hộp thoại chọn file."""
import io
import os
import re
import subprocess
import zipfile
from pathlib import Path

try:
    import ctypes
except ImportError:
    ctypes = None

from pypdf import PdfReader, PdfWriter

_startfile = getattr(os, "startfile", None)  # chỉ có trên Windows
INTERNAL = ("CHUYEN KHOAN NOI BO", "CHUYỂN KHOẢN NỘI BỘ")


class PdfError(Exception):
    """Lỗi đọc file PDF, có thông báo tiếng Việt để hiện thẳng cho người dùng."""


def _unique_name(base: str, page_no: int, taken) -> str:
    name = f"{base}.pdf"
    if name.lower() in taken:
        name = f"{base}_trang{page_no}.pdf"
    k = 2
    while name.lower() in taken:
        name = f"{base}_trang{page_no}_{k}.pdf"
        k += 1
    return name


def split_pdf(data: bytes, source: str, used: set, on_page=None):
    """Trả về (đã xuất, bỏ qua). Mỗi phần tử đã xuất: {file, page, source, dmh, bytes}; bỏ qua: {page, source, reason}.

    `used` là tập tên file (chữ thường) đã dùng, truyền chung cho nhiều file PDF để tên không trùng nhau.
    Quy tắc giữ nguyên bản cũ: bỏ trang chuyển khoản nội bộ, tìm mã N rồi lấy các số từ 5 chữ số trở lên phía sau,
    bỏ phần đuôi sau dấu gạch, loại mã trùng.
    """
    try:
        reader = PdfReader(io.BytesIO(data))
        if reader.is_encrypted and not reader.decrypt(""):
            raise PdfError(f"{source}: file PDF có mật khẩu, không đọc được.")
        total = len(reader.pages)
    except PdfError:
        raise
    except Exception:
        raise PdfError(f"{source}: không mở được file, hãy kiểm tra đây là file PDF nguyên bản.")

    exported, skipped = [], []
    for idx, page in enumerate(reader.pages):
        if on_page:
            on_page(idx + 1, total)
        no = idx + 1
        try:
            text = page.extract_text() or ""
        except Exception:
            skipped.append({"page": no, "source": source, "reason": "không đọc được trang"})
            continue
        if not text.strip():
            skipped.append({"page": no, "source": source, "reason": "trang không có chữ (có thể là ảnh quét)"})
            continue
        if any(k in text.upper() for k in INTERNAL):
            skipped.append({"page": no, "source": source, "reason": "chuyển khoản nội bộ"})
            continue
        n_match = re.search(r"\bN\d+\b", text)
        if not n_match:
            skipped.append({"page": no, "source": source, "reason": "không thấy mã N"})
            continue
        raw = re.findall(r"\b\d{5,}(?:-\d+)?\b", text[n_match.end():])
        dmh = list(dict.fromkeys(m.split("-")[0] for m in raw))
        if not dmh:
            skipped.append({"page": no, "source": source, "reason": "không thấy mã DMH sau mã N"})
            continue
        name = _unique_name("_".join(dmh), no, used)
        used.add(name.lower())
        writer = PdfWriter()
        writer.add_page(page)
        buf = io.BytesIO()
        writer.write(buf)
        exported.append({"file": name, "base": "_".join(dmh), "page": no, "source": source, "dmh": dmh, "bytes": buf.getvalue()})
    return exported, skipped


def make_zip(entries) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for e in entries:
            z.writestr(e["file"], e["bytes"])
    return buf.getvalue()


def save_to_dir(entries, out_dir: Path):
    """Lưu thêm bản sao vào thư mục cố định. Tên file đã có sẵn trong thư mục thì thêm đuôi _trangN như bản cũ.

    Trả về (số file đã lưu, thông báo lỗi hoặc rỗng). Thư mục do cấu hình máy chủ quyết định, người dùng web không chọn được.
    """
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except OSError as e:
        return 0, f"Không tạo được thư mục {out_dir}: {e}"
    saved = 0
    # Quét trước 1 lần duy nhất danh sách file hiện có để tránh O(N^2) I/O đĩa
    taken = {p.name.lower() for p in out_dir.glob("*.pdf")}
    for e in entries:
        base = e["base"]
        name = _unique_name(base, e["page"], taken)
        taken.add(name.lower())
        try:
            (out_dir / name).write_bytes(e["bytes"])
            saved += 1
        except OSError as ex:
            return saved, f"Dừng ở file {name}: {ex}"
    return saved, ""


def can_open_folder() -> bool:
    return os.name == "nt" or _startfile is not None


def open_folder(path: Path):
    """Mở thư mục bằng Explorer và cưỡng chế cửa sổ Explorer bật nổi lên trên màn hình (pop up/focus)."""
    if os.name != "nt" and _startfile is None:
        return False, "Tự mở thư mục chỉ dùng được trên Windows."

    path_resolved = Path(path).resolve()
    try:
        path_resolved.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        return False, f"Không tạo được thư mục {path_resolved}: {e}"

    path_str = str(path_resolved)

    # 1. Bật cờ cho phép chiếm quyền hiển thị cửa sổ trên cùng (Windows API)
    if ctypes and hasattr(ctypes, "windll"):
        try:
            ctypes.windll.user32.AllowSetForegroundWindow(-1)
        except Exception:
            pass

    # 2. Khởi chạy Windows Explorer
    try:
        subprocess.Popen(["explorer.exe", path_str])
    except Exception as e:
        if _startfile:
            try:
                _startfile(path_str)
            except Exception as ex:
                return False, f"Không mở được thư mục: {ex}"
        else:
            return False, f"Lỗi khởi chạy Explorer: {e}"

    # 3. Kích hoạt và cưỡng chế cửa sổ thư mục bật nổi lên trên cùng (Pop-up to foreground)
    try:
        folder_leaf = path_resolved.name
        escaped_path = path_str.replace("'", "''")
        ps_script = f"""
        $target = '{escaped_path}'.TrimEnd('\\')
        $leaf = '{folder_leaf}'
        $w = New-Object -ComObject WScript.Shell
        $sh = New-Object -ComObject Shell.Application
        
        # Cho phép tối đa 3 giây (12 lượt x 250ms) để cửa sổ Explorer kịp khởi tạo
        for ($i = 0; $i -lt 12; $i++) {{
            Start-Sleep -Milliseconds 250
            $found = $false
            foreach ($win in $sh.Windows()) {{
                $p = ''
                try {{ $p = $win.Document.Folder.Self.Path }} catch {{}}
                if ($p -and ($p.TrimEnd('\\') -eq $target -or $win.LocationName -eq $leaf)) {{
                    # Gửi phím ALT (%) để giải tỏa ForegroundLockTimeout của Windows
                    $w.SendKeys('%')
                    $w.AppActivate($win.HWND)
                    $found = $true
                    break
                }}
            }}
            if ($found) {{ break }}
            if ($w.AppActivate($leaf)) {{ break }}
        }}
        """
        no_window_flag = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
        subprocess.Popen(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
            creationflags=no_window_flag,
        )
    except Exception:
        pass

    return True, ""
