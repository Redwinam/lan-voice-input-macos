import subprocess
from typing import List, Tuple


def parse_unix_ifconfig() -> List[Tuple[str, str]]:
    """
    macOS/Linux: 解析 ifconfig，尽量拿到 "网卡名 + IPv4"
    返回 [(label, ip), ...]
    """
    from lanvi_network import IS_WINDOWS, is_candidate_ipv4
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
