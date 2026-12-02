# server.py
# -*- coding: utf-8 -*-
import asyncio
import json
import os
import re
import socket
import subprocess
import sys
import threading
import tempfile
from typing import List, Tuple, Optional
import queue

import pystray
import qrcode
from PIL import Image
from pystray import MenuItem as item
from werkzeug.serving import make_server

import platform

from lanvi_input import InputService
from lanvi_config import config_paths, write_config
from lanvi_transport import ClientCounter, create_http_app, make_ws_handler, ws_thread_main
from lanvi_auth import SessionAuth

IS_WINDOWS = platform.system() == "Windows"
IS_MACOS = platform.system() == "Darwin"

# Windows Toast：winotify
if IS_WINDOWS:
    try:
        from winotify import Notification
        WINOTIFY_AVAILABLE = True
    except Exception:
        WINOTIFY_AVAILABLE = False
else:
    WINOTIFY_AVAILABLE = False

from lanvi_network import (
    is_port_free,
    choose_free_port,
    get_lan_ip_best_effort,
    is_valid_ipv4,
    is_candidate_ipv4,
    parse_windows_ipconfig,
    parse_unix_ifconfig,
    get_ipv4_candidates,
)


from lanvi_server_config import (
    macos_has_accessibility_permission,
    open_macos_accessibility_settings,
    ensure_macos_accessibility_permission,
    is_frozen,
    get_exe_dir,
    get_resource_dir,
    resource_path,
    _try_write_json,
    _try_read_json,
    _normalize_commands,
    load_config,
    save_config,
    notify,
    _ensure_macos_notify_worker,
    _enqueue_macos_notification,
    _macos_notify_worker,
    get_ports,
    get_qr_url,
)
from lanvi_server_lifecycle import (
    get_effective_ip,
    build_urls,
    open_qr_image,
    run_http,
    _run_http_server_forever,
    _ws_thread_main,
    is_service_running,
    start_services,
    stop_services,
)
from lanvi_server_tray import (
    tray_show_qr,
    tray_toggle_service,
    tray_start_stop_text,
    tray_copy_url,
    copy_text_to_clipboard,
    set_dock_icon_hidden,
    tray_toggle_dock_icon,
    tray_dock_checked,
    tray_dock_text,
    tray_quit,
    run_tray,
)

from lanvi_server_state import state
from types import ModuleType

# 所有组件通过同一容器访问依赖和可变状态。旧代码仍可从 server 读取或设置它们。
DEFAULT_HTTP_PORT = 8080
DEFAULT_WS_PORT = 8765
MAX_PORT_TRY = 50
WS_PING_INTERVAL = 20
WS_PING_TIMEOUT = 10
HTTP_PORT = WS_PORT = QR_URL = QR_PAYLOAD_URL = None
tray_icon = None
SERVICE_LOCK = threading.Lock()
SERVICE_RUNNING = False
HTTP_SERVER = HTTP_THREAD = WS_LOOP = WS_THREAD = WS_SERVER = None
DOCK_ICON_HIDDEN = False
USER_IP = None
CONFIG_DATA = {}
COMMANDS = []
_macos_notify_queue = queue.SimpleQueue()
_macos_notify_started = False
_macos_notify_lock = threading.Lock()

state.__dict__.update({k: v for k, v in globals().items() if not k.startswith('__')})
CONFIG_PATH_PRIMARY, CONFIG_PATH_LEGACY, CONFIG_PATH_FALLBACK = config_paths(
    get_exe_dir(), os.path.expanduser("~"), frozen=is_frozen(), macos=IS_MACOS
)
CONFIG_PATH_IN_USE = CONFIG_PATH_PRIMARY
input_service = InputService(notify, lambda: state.COMMANDS)
client_counter = ClientCounter()
session_auth = SessionAuth()
app = create_http_app(resource_path, get_ports, get_qr_url, input_service, session_auth)
ws_handler = make_ws_handler(input_service, notify, get_ports, client_counter, session_auth)
state.__dict__.update({k: v for k, v in globals().items() if not k.startswith('__')})


class _ServerModule(ModuleType):
    """让现有调用方对 server 全局变量的读写与组件状态保持一致。"""

    def __getattribute__(self, name):
        if not name.startswith('__') and name in state.__dict__:
            return state.__dict__[name]
        return super().__getattribute__(name)

    def __setattr__(self, name, value):
        if name in state.__dict__:
            state.__dict__[name] = value
        super().__setattr__(name, value)


sys.modules[__name__].__class__ = _ServerModule
state.bind_module(sys.modules[__name__])


def main():
    state.load_config()
    print("\n======================================")
    print("CONFIG(primary):", state.CONFIG_PATH_PRIMARY)
    print("CONFIG(fallback):", state.CONFIG_PATH_FALLBACK)
    print("CONFIG(in use):", state.CONFIG_PATH_IN_USE)
    print("======================================\n")
    state.start_services(open_qr=False)
    state.run_tray()


if __name__ == "__main__":
    main()
