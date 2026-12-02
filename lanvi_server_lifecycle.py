"""服务端组件；共享状态由 lanvi_server_state 提供。"""

from __future__ import annotations
from typing import List, Optional
from lanvi_server_state import state


def get_effective_ip() -> str:
    if state.USER_IP and state.USER_IP.strip():
        return state.USER_IP.strip()
    return state.get_lan_ip_best_effort()

def build_urls(ip: str):
    state.QR_URL = f'http://{ip}:{state.HTTP_PORT}'
    state.QR_PAYLOAD_URL = f'{state.QR_URL}/#token={state.session_auth.token}'

def open_qr_image(url):
    try:
        qr = state.qrcode.QRCode(box_size=10, border=4)
        qr.add_data(url)
        qr.make(fit=True)
        img = qr.make_image(fill_color='black', back_color='white')
        base_dir = state.get_exe_dir()
        path = state.os.path.join(base_dir, 'qr_code.png')
        try:
            img.save(path)
        except Exception:
            path = state.os.path.join(state.tempfile.gettempdir(), 'lan_voice_input_qr_code.png')
            img.save(path)
        if state.IS_MACOS:
            state.subprocess.run(['open', path])
        elif state.IS_WINDOWS:
            state.os.startfile(path)
    except Exception as e:
        print('无法打开二维码图片：', e)

def run_http():
    state.app.run(host='0.0.0.0', port=state.HTTP_PORT, debug=False, use_reloader=False)

def _run_http_server_forever():
    if state.HTTP_PORT is None:
        raise RuntimeError('HTTP_PORT 未初始化')
    state.HTTP_SERVER = state.make_server('0.0.0.0', state.HTTP_PORT, state.app)
    state.HTTP_SERVER.serve_forever()

def _ws_thread_main(ready_evt: state.threading.Event):
    if state.WS_PORT is None:
        raise RuntimeError('WS_PORT 未初始化')

    def _set_state(loop, server):
        state.WS_LOOP = loop
        state.WS_SERVER = server
    state.ws_thread_main(state.ws_handler, state.WS_PORT, state.WS_PING_INTERVAL, state.WS_PING_TIMEOUT, ready_evt, _set_state)

def is_service_running() -> bool:
    with state.SERVICE_LOCK:
        return bool(state.SERVICE_RUNNING)

def start_services(open_qr: bool=False):
    if not state.ensure_macos_accessibility_permission():
        return
    with state.SERVICE_LOCK:
        if state.SERVICE_RUNNING:
            return
        state.HTTP_PORT = state.choose_free_port(state.DEFAULT_HTTP_PORT)
        state.WS_PORT = state.choose_free_port(state.DEFAULT_WS_PORT)
        candidates = state.get_ipv4_candidates()
        best_ip = None
        if state.USER_IP and state.USER_IP.strip():
            best_ip = state.USER_IP.strip()
        else:
            for label, ip in candidates:
                if label.startswith('en0'):
                    best_ip = ip
                    break
            if not best_ip:
                for _, ip in candidates:
                    if ip.startswith('192.168.'):
                        best_ip = ip
                        break
            if not best_ip:
                for _, ip in candidates:
                    if ip.startswith('172.') or ip.startswith('10.'):
                        best_ip = ip
                        break
            if not best_ip:
                best_ip = state.get_lan_ip_best_effort()
        state.session_auth.reset()
        state.build_urls(best_ip)
        state.SERVICE_RUNNING = True
    print('\n======================================')
    print('✅ 已启动（服务已开启）')
    print('📱 手机打开（请确保在同一局域网）：')
    seen_urls = set()
    if state.QR_PAYLOAD_URL:
        print(f'   👉 {state.QR_PAYLOAD_URL} (默认)')
        seen_urls.add(state.QR_PAYLOAD_URL)
    all_candidates = state.get_ipv4_candidates()
    for label, ip in all_candidates:
        url = f'http://{ip}:{state.HTTP_PORT}/'
        if url not in seen_urls:
            print(f'      {url}  [{label}]')
            seen_urls.add(url)
    print(f'HTTP: {state.HTTP_PORT} WS: {state.WS_PORT}')
    print('======================================\n')
    state.HTTP_THREAD = state.threading.Thread(target=state._run_http_server_forever, daemon=True)
    state.HTTP_THREAD.start()
    ws_ready = state.threading.Event()
    state.WS_THREAD = state.threading.Thread(target=lambda: state._ws_thread_main(ws_ready), daemon=True)
    state.WS_THREAD.start()
    ws_ready.wait(timeout=3)
    state.notify('言传 服务已启动', f'URL:\n{state.QR_PAYLOAD_URL}\n\nHTTP:{state.HTTP_PORT}  WS:{state.WS_PORT}')
    if open_qr and state.QR_PAYLOAD_URL:
        state.threading.Timer(0.3, lambda: state.open_qr_image(state.QR_PAYLOAD_URL)).start()

def stop_services():
    with state.SERVICE_LOCK:
        if not state.SERVICE_RUNNING:
            return
        state.SERVICE_RUNNING = False
        state.session_auth.reset()
    try:
        if state.HTTP_SERVER:
            state.HTTP_SERVER.shutdown()
            state.HTTP_SERVER.server_close()
    except Exception:
        pass
    state.HTTP_SERVER = None
    state.HTTP_THREAD = None
    try:
        if state.WS_LOOP:

            async def _shutdown_ws():
                try:
                    if state.WS_SERVER:
                        state.WS_SERVER.close()
                        await state.WS_SERVER.wait_closed()
                except Exception:
                    pass
            fut = state.asyncio.run_coroutine_threadsafe(_shutdown_ws(), state.WS_LOOP)
            try:
                fut.result(timeout=3)
            except Exception:
                pass
            try:
                state.WS_LOOP.call_soon_threadsafe(state.WS_LOOP.stop)
            except Exception:
                pass
    except Exception:
        pass
    try:
        if state.WS_THREAD and state.WS_THREAD.is_alive():
            state.WS_THREAD.join(timeout=3)
    except Exception:
        pass
    state.WS_SERVER = None
    state.WS_LOOP = None
    state.WS_THREAD = None
    state.HTTP_PORT = None
    state.WS_PORT = None
    state.QR_URL = None
    state.QR_PAYLOAD_URL = None
    state.notify('言传 服务已停止', '已关闭 HTTP/WebSocket 监听，释放端口资源')
