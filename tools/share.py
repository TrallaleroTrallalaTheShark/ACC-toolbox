# -*- coding: utf-8 -*-
import os
import re
import socket
import subprocess
import sys
from pathlib import Path

if sys.platform == "win32" and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


def is_port_open(port: int = 8501) -> bool:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.settimeout(0.6)
            return s.connect_ex(("127.0.0.1", port)) == 0
    except Exception:
        return False


def ensure_cloudflared(exe_path: Path) -> bool:
    if exe_path.exists():
        return True

    print(f"[*] Chưa có {exe_path.name}, đang tự động tải trực tiếp từ Cloudflare...")
    url = "https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe"
    try:
        import urllib.request
        exe_path.parent.mkdir(parents=True, exist_ok=True)
        urllib.request.urlretrieve(url, str(exe_path))
        print(f"[OK] Đã tải thành công {exe_path.name} ({exe_path.stat().st_size:,} bytes)!\n")
        return True
    except Exception as e:
        print(f"[!] Không thể tự động tải cloudflared: {e}")
        print("    Vui lòng kiểm tra lại kết nối Internet.")
        return False


def main():
    tools_dir = Path(__file__).resolve().parent
    exe = tools_dir / "cloudflared.exe"

    if not ensure_cloudflared(exe):
        sys.exit(1)

    # Kiểm tra cổng 8501 của Streamlit
    if not is_port_open(8501):
        print("----------------------------------------------------------------------")
        print("⚠️  LƯU Ý: Hiện tại chưa thấy Web Portal chạy ở cổng 8501.")
        print("   Hãy nhớ bấm chạy file 'chay_web.bat' để mở Web Portal trước,")
        print("   sau đó đồng nghiệp mới có thể truy cập được đường link bên dưới nhé!")
        print("----------------------------------------------------------------------\n")

    print("Đang khởi tạo kết nối Cloudflare Tunnel (HTTPS)... Vui lòng chờ vài giây...")

    try:
        proc = subprocess.Popen(
            [str(exe), "tunnel", "--url", "http://127.0.0.1:8501", "--no-autoupdate"],
            stderr=subprocess.PIPE,
            stdout=subprocess.DEVNULL,
            text=True,
            encoding="utf-8",
            errors="replace"
        )
    except Exception as e:
        print(f"[!] Lỗi khi thực thi {exe}: {e}")
        sys.exit(1)

    url_found = False
    try:
        for line in proc.stderr:
            line_clean = line.strip()
            match = re.search(r"https://[a-zA-Z0-9-]+\.trycloudflare\.com", line_clean)
            if match and not url_found:
                url = match.group(0)
                url_found = True
                print("\n" + "=" * 70)
                print("  ĐÃ TẠO ĐƯỜNG LINK BẢO MẬT (HTTPS) THÀNH CÔNG!")
                print("=" * 70)
                print(f"\n  * Link chia sẻ (copy gửi cho đồng nghiệp):\n    {url}\n")
                print("  * Tình trạng: Ổ khóa xanh bảo mật (HTTPS), không bị tường lửa chặn.")
                print("  * Giữ cửa sổ này mở để duy trì đường truyền cho đồng nghiệp.")
                print("=" * 70 + "\n")
                sys.stdout.flush()
            elif not url_found and ("ERR" in line_clean or "error" in line_clean.lower()):
                print(f"  [Log]: {line_clean}")
    except KeyboardInterrupt:
        print("\nĐang đóng kết nối chia sẻ...")
        proc.terminate()
        try:
            proc.wait(timeout=3)
        except Exception:
            proc.kill()
        print("Đã đóng kết nối chia sẻ an toàn.")


if __name__ == "__main__":
    main()
