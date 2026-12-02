import platform
import re
import socket
import subprocess
from typing import List, Tuple

IS_WINDOWS = platform.system() == "Windows"
MAX_PORT_TRY = 50

# ===================== 自动选择可用端口 =====================
def is_port_free(port: int) -> bool:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.bind(("0.0.0.0", port))
            return True
    except OSError:
        return False


def choose_free_port(start_port: int) -> int:
    for p in range(start_port, start_port + MAX_PORT_TRY):
        if is_port_free(p):
            return p
    raise RuntimeError(f"找不到可用端口（从 {start_port} 起尝试 {MAX_PORT_TRY} 个）")


# ===================== IP & 网卡枚举 =====================
def get_lan_ip_best_effort() -> str:
    """通过 UDP “假连接”拿到默认出口网卡 IP（不真正发包）。"""
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
    except Exception:
        ip = "127.0.0.1"
    finally:
        s.close()
    return ip


def is_valid_ipv4(ip: str) -> bool:
    if not ip:
        return False
    if not re.match(r"^\d{1,3}(\.\d{1,3}){3}$", ip):
        return False
    parts = ip.split(".")
    try:
        nums = [int(x) for x in parts]
    except Exception:
        return False
    return all(0 <= n <= 255 for n in nums)


def is_candidate_ipv4(ip: str) -> bool:
    if not is_valid_ipv4(ip):
        return False
    if ip.startswith("127.") or ip.startswith("0.") or ip.startswith("169.254."):
        return False
    return True


def parse_windows_ipconfig() -> List[Tuple[str, str]]:
    """
    Windows：解析 ipconfig，尽量拿到 "网卡名 + IPv4"
    返回 [(label, ip), ...]
    """
    if not IS_WINDOWS:
        return []

    out = ""
    for enc in ("gbk", "utf-8"):
        try:
            out = subprocess.check_output(
                ["ipconfig"], stderr=subprocess.STDOUT, text=True, encoding=enc, errors="ignore"
            )
            if out:
                break
        except Exception:
            continue
    if not out:
        return []

    results: List[Tuple[str, str]] = []
    current_iface = "未知网卡"

    iface_pat = re.compile(r"^\s*([^\r\n:]{3,}adapter\s+.+):\s*$", re.IGNORECASE)
    ipv4_pat = re.compile(r"IPv4.*?:\s*([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+)")

    for line in out.splitlines():
        m_iface = iface_pat.match(line.strip())
        if m_iface:
            current_iface = m_iface.group(1).strip()
            continue

        m_ip = ipv4_pat.search(line)
        if m_ip:
            ip = m_ip.group(1).strip()
            if is_candidate_ipv4(ip):
                results.append((f"{current_iface} - {ip}", ip))

    seen = set()
    dedup = []
    for label, ip in results:
        if ip not in seen:
            seen.add(ip)
            dedup.append((label, ip))
    return dedup


def parse_unix_ifconfig() -> List[Tuple[str, str]]:
    """
    macOS/Linux: 解析 ifconfig，尽量拿到 "网卡名 + IPv4"
    返回 [(label, ip), ...]
    """
    if IS_WINDOWS:
        return []

    ips = []
    try:
        # standard ifconfig
        out = subprocess.check_output(["ifconfig"], text=True)
        # We want to map interface names to IPs if possible
        # format:
        # en0: flags=...
        #    inet 192.168.31.218 ...
        
        current_iface = None
        for line in out.splitlines():
            if line.strip() == "": continue
            
            # Interface start
            if not line.startswith("\t") and not line.startswith(" "):
                # en0: ...
                if ":" in line:
                    current_iface = line.split(":")[0]
            
            # Inet line
            if "inet " in line:
                # inet 192.168.31.218 netmask ...
                parts = line.split()
                try:
                    idx = parts.index("inet")
                    ip = parts[idx+1]
                    if is_candidate_ipv4(ip):
                        label = f"{current_iface} - {ip}" if current_iface else ip
                        ips.append((label, ip))
                except:
                    pass
    except Exception:
        pass
    return ips


def get_ipv4_candidates() -> List[Tuple[str, str]]:
    """
    综合获取候选 IP：
    1) Windows: ipconfig（含网卡名）
    2) macOS/Linux: ifconfig
    3) hostname 的 IPv4
    4) 自动推荐（默认出口）
    """
    candidates: List[Tuple[str, str]] = []
    if IS_WINDOWS:
        candidates.extend(parse_windows_ipconfig())
    else:
        candidates.extend(parse_unix_ifconfig())


    try:
        hostname = socket.gethostname()
        infos = socket.getaddrinfo(hostname, None, family=socket.AF_INET, type=socket.SOCK_STREAM)
        for info in infos:
            ip = info[4][0]
            if is_candidate_ipv4(ip):
                candidates.append((f"{hostname} - {ip}", ip))
    except Exception:
        pass

    ip2 = get_lan_ip_best_effort()
    if is_candidate_ipv4(ip2):
        candidates.append((f"自动推荐（默认出口） - {ip2}", ip2))

    seen = set()
    dedup: List[Tuple[str, str]] = []
    for label, ip in candidates:
        if ip not in seen:
            seen.add(ip)
            dedup.append((label, ip))

    if not dedup:
        dedup = [("本机回环（仅本机可用） - 127.0.0.1", "127.0.0.1")]
    return dedup


