"""服务端组件；共享状态由 lanvi_server_state 提供。"""

from __future__ import annotations
from typing import List, Optional
from lanvi_server_state import state


def tray_show_qr(icon, _):
    if not state.is_service_running() or not state.QR_PAYLOAD_URL:
        state.notify('服务未启动', '请先在菜单栏选择“启动服务”')
        return
    state.open_qr_image(state.QR_PAYLOAD_URL)

def tray_toggle_service(icon, _):
    if state.is_service_running():
        state.stop_services()
    else:
        state.start_services(open_qr=False)
    try:
        icon.update_menu()
    except Exception:
        pass

def tray_start_stop_text(_=None):
    return '停止服务' if state.is_service_running() else '启动服务'

def tray_copy_url(icon, _):
    if not state.is_service_running() or not state.QR_PAYLOAD_URL:
        state.notify('服务未启动', '请先在菜单栏选择“启动服务”')
        return
    ok = state.copy_text_to_clipboard(state.QR_PAYLOAD_URL)
    if ok:
        state.notify('已复制 URL', state.QR_PAYLOAD_URL)
    else:
        state.notify('复制失败', '当前系统不支持自动复制')

def copy_text_to_clipboard(text: str) -> bool:
    try:
        if state.IS_MACOS:
            state.subprocess.run(['pbcopy'], input=str(text), text=True, check=False)
            return True
        if state.IS_WINDOWS:
            state.subprocess.run(['cmd', '/c', 'clip'], input=str(text), text=True, check=False)
            return True
        return False
    except Exception:
        return False

def set_dock_icon_hidden(hidden: bool) -> bool:
    if not state.IS_MACOS:
        return False
    try:
        from rubicon.objc.runtime import load_library
        load_library('AppKit')
        from rubicon.objc import ObjCClass
        NSApplication = ObjCClass('NSApplication')
        app = NSApplication.sharedApplication
        policy = 1 if hidden else 0
        return bool(app.setActivationPolicy_(policy))
    except Exception:
        return False

def tray_toggle_dock_icon(icon, _):
    target = not bool(state.DOCK_ICON_HIDDEN)
    ok = state.set_dock_icon_hidden(target)
    if ok:
        state.DOCK_ICON_HIDDEN = target
        try:
            icon.update_menu()
        except Exception:
            pass
    else:
        state.notify('切换失败', '当前环境不支持隐藏/显示 Dock 图标')

def tray_dock_checked(_=None):
    return bool(state.DOCK_ICON_HIDDEN)

def tray_dock_text(_=None):
    return '显示 Dock 图标' if bool(state.DOCK_ICON_HIDDEN) else '隐藏 Dock 图标'

def tray_quit(icon, _):
    try:
        state.stop_services()
    except Exception:
        pass
    state.notify('退出', '言传 已退出')
    icon.stop()
    state.os._exit(0)

def run_tray():
    candidate_paths = []
    if state.IS_MACOS:
        candidate_paths.append(state.resource_path('icon.icns'))
    candidate_paths.append(state.resource_path('logo.png'))
    candidate_paths.append(state.resource_path('icon.ico'))
    imagePath = next((p for p in candidate_paths if state.os.path.exists(p)), None)
    menu = (
        state.item(state.tray_start_stop_text, state.tray_toggle_service),
        state.item('复制 URL', state.tray_copy_url,
                   enabled=lambda _: state.is_service_running() and bool(state.QR_PAYLOAD_URL)),
        state.item('显示二维码', state.tray_show_qr),
        state.item(state.tray_dock_text, state.tray_toggle_dock_icon,
                   checked=lambda _: state.tray_dock_checked(), enabled=lambda _: state.IS_MACOS),
        state.item('退出', state.tray_quit),
    )
    image = state.Image.open(imagePath) if imagePath else state.Image.new('RGB', (64, 64), (0, 0, 0))
    state.tray_icon = state.pystray.Icon('言传', image, '言传', menu)
    state.tray_icon.on_double_click = state.tray_show_qr
    state.tray_icon.run()
