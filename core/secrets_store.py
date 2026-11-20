# -*- coding: utf-8 -*-
"""Ghi nhớ kết nối Odoo trên máy này. API key được mã hóa bằng Windows DPAPI (chỉ giải mã được bởi đúng tài khoản Windows
đang đăng nhập, không cần quyền admin), thiết lập khác (địa chỉ, database, email) lưu dạng JSON thường."""
import base64
import ctypes
import json
import os
import re
from pathlib import Path

APP_DIR = Path(os.environ.get("APPDATA") or (Path.home() / ".config")) / "odoo_doichieu"  # cùng thư mục với doi_chieu.bat cũ
KEY_FILE = APP_DIR / "api_key.dat"
LEGACY_KEY_FILE = APP_DIR / "api_key.txt"      # file do doi_chieu.bat cũ tạo (PowerShell ConvertFrom-SecureString)
SETTINGS_FILE = APP_DIR / "settings.json"
_KEY_RE = re.compile(r"^[A-Za-z0-9_\-]{20,128}$")
_windll = getattr(ctypes, "windll", None)


def can_persist() -> bool:
    return _windll is not None


if _windll is not None:
    from ctypes import wintypes

    class _BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    _crypt32, _kernel32 = _windll.crypt32, _windll.kernel32
    _crypt32.CryptProtectData.argtypes = [ctypes.POINTER(_BLOB), wintypes.LPCWSTR, ctypes.POINTER(_BLOB), ctypes.c_void_p,
                                          ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(_BLOB)]
    _crypt32.CryptProtectData.restype = wintypes.BOOL
    _crypt32.CryptUnprotectData.argtypes = [ctypes.POINTER(_BLOB), ctypes.POINTER(wintypes.LPWSTR), ctypes.POINTER(_BLOB),
                                            ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(_BLOB)]
    _crypt32.CryptUnprotectData.restype = wintypes.BOOL
    _kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    _kernel32.LocalFree.restype = ctypes.c_void_p

    def _in_blob(data: bytes):
        buf = ctypes.create_string_buffer(data, len(data))
        return _BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char))), buf

    def _protect(data: bytes) -> bytes:
        inb, keep = _in_blob(data)
        out = _BLOB()
        if not _crypt32.CryptProtectData(ctypes.byref(inb), "odoo_doichieu", None, None, None, 0, ctypes.byref(out)):
            raise OSError("CryptProtectData thất bại")
        try:
            return ctypes.string_at(out.pbData, out.cbData)
        finally:
            _kernel32.LocalFree(ctypes.cast(out.pbData, ctypes.c_void_p))

    def _unprotect(blob: bytes) -> bytes:
        inb, keep = _in_blob(blob)
        out = _BLOB()
        if not _crypt32.CryptUnprotectData(ctypes.byref(inb), None, None, None, None, 0, ctypes.byref(out)):
            raise OSError("CryptUnprotectData thất bại (file không phải của tài khoản Windows này?)")
        try:
            return ctypes.string_at(out.pbData, out.cbData)
        finally:
            _kernel32.LocalFree(ctypes.cast(out.pbData, ctypes.c_void_p))
else:
    def _protect(data: bytes) -> bytes:
        raise OSError("Chỉ mã hóa được trên Windows.")

    def _unprotect(blob: bytes) -> bytes:
        raise OSError("Chỉ giải mã được trên Windows.")


def has_saved() -> bool:
    return KEY_FILE.exists() or SETTINGS_FILE.exists() or LEGACY_KEY_FILE.exists()


def _read_legacy_key() -> str:
    """Đọc key do doi_chieu.bat cũ lưu. Chỉ nhận kết quả trông giống một API key, còn lại bỏ qua."""
    try:
        plain = _unprotect(bytes.fromhex(LEGACY_KEY_FILE.read_text(encoding="ascii", errors="ignore").strip()))
    except Exception:
        return ""
    for enc in ("utf-16-le", "utf-8"):
        try:
            s = plain.decode(enc).strip("\x00 \r\n\t")
        except UnicodeDecodeError:
            continue
        if _KEY_RE.match(s):
            return s
    return ""


def load():
    """Trả về (thiết lập, api_key). Lỗi đọc thì trả rỗng, không làm hỏng trang."""
    settings = {}
    try:
        settings = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except Exception:
        pass
    key = ""
    if KEY_FILE.exists():
        try:
            key = _unprotect(base64.b64decode(KEY_FILE.read_text(encoding="ascii").strip())).decode("utf-8")
        except Exception:
            key = ""
    elif LEGACY_KEY_FILE.exists():
        key = _read_legacy_key()
    return settings, key


def save(settings: dict, key: str):
    """Ghi nhớ. Trả về (thành công, thông báo lỗi)."""
    if not can_persist():
        return False, "Chỉ ghi nhớ được trên Windows."
    try:
        APP_DIR.mkdir(parents=True, exist_ok=True)
        if key:
            KEY_FILE.write_text(base64.b64encode(_protect(key.encode("utf-8"))).decode("ascii"), encoding="ascii")
        SETTINGS_FILE.write_text(json.dumps(settings, ensure_ascii=False), encoding="utf-8")
        return True, ""
    except Exception as e:
        return False, f"Không ghi nhớ được: {e}"


def forget():
    """Xóa kết nối đã nhớ, gồm cả file api_key.txt của doi_chieu.bat cũ."""
    for f in (KEY_FILE, SETTINGS_FILE, LEGACY_KEY_FILE):
        try:
            f.unlink()
        except FileNotFoundError:
            pass
        except OSError:
            pass


MEINVOICE_SETTINGS_FILE = APP_DIR / "meinvoice.json"
MEINVOICE_KEY_FILE = APP_DIR / "meinvoice_token.dat"


def load_meinvoice_creds() -> dict:
    """Đọc thông tin đăng nhập và token meInvoice đã ghi nhớ trên máy."""
    creds = {"tax_code": "0102110410", "username": "kt1@bachlien.net", "token": "", "download_dir": r"\\10.10.100.17\ACC_INV\BLIEN\incoming"}
    if MEINVOICE_SETTINGS_FILE.exists():
        try:
            data = json.loads(MEINVOICE_SETTINGS_FILE.read_text(encoding="utf-8"))
            creds.update(data)
            # Tự động chuyển đường dẫn cũ sang ổ chia sẻ IT NAS
            cur_dir = creds.get("download_dir", "")
            if "Downloads" in cur_dir or "Hóa đơn đầu vào" in cur_dir or not os.path.exists(cur_dir):
                creds["download_dir"] = r"\\10.10.100.17\ACC_INV\BLIEN\incoming"
        except Exception:
            pass
    if MEINVOICE_KEY_FILE.exists():
        try:
            raw = MEINVOICE_KEY_FILE.read_text(encoding="ascii").strip()
            if raw:
                if can_persist():
                    creds["token"] = _unprotect(base64.b64decode(raw)).decode("utf-8")
                else:
                    creds["token"] = raw
        except Exception:
            pass
    return creds


def save_meinvoice_creds(tax_code: str, username: str, token: str, download_dir: str = "") -> tuple:
    """Ghi nhớ thông tin đăng nhập và mã token meInvoice bằng DPAPI."""
    try:
        APP_DIR.mkdir(parents=True, exist_ok=True)
        meta = {
            "tax_code": tax_code.strip(),
            "username": username.strip(),
            "download_dir": download_dir.strip(),
        }
        MEINVOICE_SETTINGS_FILE.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
        if token.strip():
            tok_bytes = token.strip().encode("utf-8")
            if can_persist():
                enc = base64.b64encode(_protect(tok_bytes)).decode("ascii")
            else:
                enc = token.strip()
            MEINVOICE_KEY_FILE.write_text(enc, encoding="ascii")
        return True, ""
    except Exception as e:
        return False, f"Không thể lưu thông tin meInvoice: {e}"


def forget_meinvoice_creds():
    """Xóa token và thiết lập meInvoice đã lưu."""
    for f in (MEINVOICE_SETTINGS_FILE, MEINVOICE_KEY_FILE):
        try:
            f.unlink()
        except FileNotFoundError:
            pass
        except OSError:
            pass


GEMINI_KEY_FILE = APP_DIR / "gemini_key.dat"


def load_gemini_key() -> str:
    """Đọc Gemini API Key đã lưu (mã hóa DPAPI trên Windows), hoặc từ biến môi trường."""
    if GEMINI_KEY_FILE.exists():
        try:
            raw = GEMINI_KEY_FILE.read_text(encoding="ascii").strip()
            if raw:
                if can_persist():
                    return _unprotect(base64.b64decode(raw)).decode("utf-8")
                return raw
        except Exception:
            pass
    return os.environ.get("GEMINI_API_KEY", "")


def save_gemini_key(key: str) -> tuple:
    """Ghi nhớ Gemini API Key bằng Windows DPAPI."""
    try:
        APP_DIR.mkdir(parents=True, exist_ok=True)
        key_str = (key or "").strip()
        if key_str:
            tok_bytes = key_str.encode("utf-8")
            if can_persist():
                enc = base64.b64encode(_protect(tok_bytes)).decode("ascii")
            else:
                enc = key_str
            GEMINI_KEY_FILE.write_text(enc, encoding="ascii")
        else:
            if GEMINI_KEY_FILE.exists():
                GEMINI_KEY_FILE.unlink()
        return True, ""
    except Exception as e:
        return False, f"Không thể lưu Gemini API key: {e}"


def forget_gemini_key():
    """Xóa Gemini API Key đã lưu."""
    try:
        if GEMINI_KEY_FILE.exists():
            GEMINI_KEY_FILE.unlink()
    except Exception:
        pass


