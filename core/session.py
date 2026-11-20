import socket
import streamlit as st


def get_local_ips():
    ips = {"127.0.0.1", "::1", "localhost", None, ""}
    try:
        hostname = socket.gethostname()
        ips.add(hostname.lower())
        for info in socket.getaddrinfo(hostname, None):
            ips.add(info[4][0])
    except Exception:
        pass
    return ips


def client_is_local() -> bool:
    """True khi người đang thao tác ngồi ngay tại máy chạy công cụ. Dùng để chặn các việc chỉ nên làm trên chính máy này
    (tự mở thư mục, ghi nhớ key) khi chia sẻ cho đồng nghiệp."""
    ip = getattr(st.context, "ip_address", None)
    return ip in get_local_ips()
