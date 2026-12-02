"""服务端组件；共享状态由 lanvi_server_state 提供。"""

from __future__ import annotations
from typing import List, Optional
from lanvi_server_state import state


def macos_has_accessibility_permission() -> bool:
    if not state.IS_MACOS:
        return True
    try:
        import ctypes
        app_services = ctypes.cdll.LoadLibrary('/System/Library/Frameworks/ApplicationServices.framework/ApplicationServices')
        app_services.AXIsProcessTrusted.restype = ctypes.c_bool
        return bool(app_services.AXIsProcessTrusted())
    except Exception:
        return True

def open_macos_accessibility_settings():
    if not state.IS_MACOS:
        return
    try:
        state.subprocess.Popen(['open', 'x-apple.systempreferences:com.apple.preference.security?Privacy_Accessibility'])
    except Exception:
        pass

def ensure_macos_accessibility_permission() -> bool:
    if not state.IS_MACOS:
        return True
    if state.macos_has_accessibility_permission():
        return True
    state.notify('需要辅助功能权限', '请在“隐私与安全性 > 辅助功能”中启用“言传”')
    state.open_macos_accessibility_settings()
    return False

def is_frozen() -> bool:
    return getattr(state.sys, 'frozen', False) is True

def get_exe_dir() -> str:
    """打包后：exe 同级目录；源码：server.py 同级目录"""
    if state.is_frozen():
        return state.os.path.dirname(state.sys.executable)
    return state.os.path.dirname(state.os.path.abspath(__file__))

def get_resource_dir() -> str:
    """
    资源目录：
    - onefile 打包：sys._MEIPASS（解压到临时目录，index.html 在这里）
    - 其他情况：server.py 同级目录
    """
    if state.is_frozen() and hasattr(state.sys, '_MEIPASS'):
        return getattr(state.sys, '_MEIPASS')
    return state.os.path.dirname(state.os.path.abspath(__file__))

def resource_path(name: str) -> str:
    return state.os.path.join(state.get_resource_dir(), name)

def _try_write_json(path: str, data: dict) -> bool:
    return state.write_config(path, data)

def _try_read_json(path: str) -> state.Optional[dict]:
    try:
        if not state.os.path.exists(path):
            return None
        with open(path, 'r', encoding='utf-8') as f:
            return state.json.load(f)
    except Exception:
        return None

def _normalize_commands(raw) -> state.List[dict]:
    if not isinstance(raw, list):
        return []
    return [c for c in raw if isinstance(c, dict)]

def load_config():
    """
    启动时读取 config：
    - 优先用户配置；旧包内配置与旧用户文件仅作为迁移来源
    - 迁移保留源文件，保存时不写已签名应用包
    """
    data = state._try_read_json(state.CONFIG_PATH_PRIMARY)
    if isinstance(data, dict):
        state.CONFIG_DATA = data
        state.COMMANDS = state._normalize_commands(data.get('commands'))
        ip = (data.get('user_ip') or '').strip()
        state.USER_IP = ip if ip else None
        state.CONFIG_PATH_IN_USE = state.CONFIG_PATH_PRIMARY
        return
    for legacy_path in (state.CONFIG_PATH_LEGACY, state.CONFIG_PATH_FALLBACK):
        data = state._try_read_json(legacy_path)
        if isinstance(data, dict):
            state.CONFIG_DATA = data
            state.COMMANDS = state._normalize_commands(data.get('commands'))
            ip = (data.get('user_ip') or '').strip()
            state.USER_IP = ip if ip else None
            state.CONFIG_PATH_IN_USE = legacy_path
            state.save_config()
            return
    state.USER_IP = None
    state.CONFIG_DATA = {'user_ip': None, 'commands': []}
    state.COMMANDS = []
    state.save_config()

def save_config():
    """
    保存当前 USER_IP：
    - macOS 安装版优先写 Application Support，不修改签名包
    - 若无权限/失败：写到用户目录，并切换 CONFIG_PATH_IN_USE
    """
    data = dict(state.CONFIG_DATA) if isinstance(state.CONFIG_DATA, dict) else {}
    data['user_ip'] = state.USER_IP
    data['commands'] = state.COMMANDS
    if state._try_write_json(state.CONFIG_PATH_PRIMARY, data):
        state.CONFIG_PATH_IN_USE = state.CONFIG_PATH_PRIMARY
        return
    if state._try_write_json(state.CONFIG_PATH_FALLBACK, data):
        state.CONFIG_PATH_IN_USE = state.CONFIG_PATH_FALLBACK
        return

def notify(title: str, msg: str, duration=3):
    """托盘气泡 + 系统原生通知，永不抛异常影响主程序"""
    try:
        if state.tray_icon:
            state.tray_icon.notify(msg, title)
    except Exception:
        pass
    if state.IS_WINDOWS and state.WINOTIFY_AVAILABLE:

        def _toast():
            try:
                toast = state.Notification(app_id='言传', title=title, msg=msg, duration='short')
                toast.show()
            except Exception:
                pass
        state.threading.Thread(target=_toast, daemon=True).start()
    if state.IS_MACOS:
        state._enqueue_macos_notification(title, msg)

def _ensure_macos_notify_worker():
    if state._macos_notify_started:
        return
    with state._macos_notify_lock:
        if state._macos_notify_started:
            return
        state.threading.Thread(target=state._macos_notify_worker, daemon=True).start()
        state._macos_notify_started = True

def _enqueue_macos_notification(title: str, msg: str):
    state._ensure_macos_notify_worker()
    state._macos_notify_queue.put((str(title), str(msg)))

def _macos_notify_worker():
    while True:
        title, msg = state._macos_notify_queue.get()
        try:
            safe_title = str(title).replace('\\', '\\\\').replace('"', '\\"')
            safe_msg = str(msg).replace('\\', '\\\\').replace('"', '\\"')
            script = f'display notification "{safe_msg}" with title "{safe_title}"'
            state.subprocess.run(['osascript', '-e', script], timeout=2)
        except Exception:
            pass

def get_ports():
    return (state.HTTP_PORT, state.WS_PORT)

def get_qr_url():
    return state.QR_PAYLOAD_URL
