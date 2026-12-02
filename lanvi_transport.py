import json
import threading

from flask import Flask, jsonify, request, send_file
from websockets.exceptions import ConnectionClosedOK, ConnectionClosedError, ConnectionClosed
from lanvi_auth import SessionAuth
from lanvi_frontend import register_frontend
from lanvi_ws_server import ws_thread_main

MAX_MESSAGE_BYTES = 1_000_000


def valid_text(value):
    if not isinstance(value, str):
        return False
    try:
        value.encode("utf-8")
    except UnicodeEncodeError:
        return False
    return True

class ClientCounter:
    def __init__(self):
        self.count = 0
        self.lock = threading.Lock()

    def inc(self):
        with self.lock:
            self.count += 1
            return self.count

    def dec(self):
        with self.lock:
            self.count -= 1
            return self.count

    def value(self):
        with self.lock:
            return self.count


def create_http_app(resource_path, get_ports, get_qr_url, input_service, auth=None):
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = MAX_MESSAGE_BYTES
    auth = auth or SessionAuth()

    register_frontend(app, resource_path)

    @app.route("/config")
    def config():
        http_port, ws_port = get_ports()
        url = get_qr_url()
        return jsonify({"ws_port": ws_port, "http_port": http_port,
                        "url": url.split("#", 1)[0] if url else url})

    @app.route("/health")
    def health():
        http_port, ws_port = get_ports()
        return jsonify({"ok": True, "ws_port": ws_port, "http_port": http_port})

    @app.route("/send", methods=["POST"])
    def send_http():
        if not auth.accepts(request.headers.get("Authorization", "").removeprefix("Bearer ")):
            return jsonify({"ok": False, "message": "unauthorized"}), 401
        data = request.get_json(silent=True)
        if not isinstance(data, dict):
            data = {}
        msg_type = data.get("type") or request.form.get("type") or "text"
        if not isinstance(msg_type, str):
            return jsonify({"ok": False, "message": "invalid type"}), 400
        msg_type = msg_type.strip()
        content = data.get("string")
        if content is None:
            content = request.form.get("string")
        if not valid_text(content):
            return jsonify({"ok": False, "message": "invalid text"}), 400
        text = content.strip()
        if not text:
            return jsonify({"ok": False, "message": "empty"}), 400
        if not auth.accept_sequence(data):
            return jsonify({"ok": False, "message": "invalid or replayed sequence"}), 409

        if msg_type == "cmd":
            result = input_service.execute_command(text)
            output = result.output if isinstance(result.output, dict) else {"ok": False, "message": result.display_text}
            return jsonify({
                "type": "cmd_result",
                "string": text,
                "ok": bool(output.get("ok")),
                "message": output.get("message"),
            })

        input_service.handle_text(text)
        return jsonify({"ok": True})

    return app


def make_ws_handler(input_service, notify, get_ports, client_counter, auth=None):
    auth = auth or SessionAuth()
    async def ws_handler(websocket):
        c = client_counter.inc()
        http_port, ws_port = get_ports()
        notify("手机已连接", f"连接数：{c}（HTTP:{http_port} WS:{ws_port}）")
        try:
            async for msg in websocket:
                if not isinstance(msg, str):
                    await websocket.close(code=1003, reason="text messages only")
                    break
                try:
                    size = len(msg.encode("utf-8"))
                except UnicodeEncodeError:
                    await websocket.close(code=1007, reason="invalid UTF-8")
                    break
                if size > MAX_MESSAGE_BYTES:
                    await websocket.close(code=1009, reason="message too large")
                    break
                msg = msg.strip()
                if not msg:
                    continue
                try:
                    payload = json.loads(msg)
                except (ValueError, TypeError):
                    payload = None
                if not isinstance(payload, dict) or not auth.accepts(payload.get("token")):
                    await websocket.close(code=1008, reason="unauthorized")
                    break
                msg_type = payload.get("type") or "text"
                if not isinstance(msg_type, str):
                    continue
                msg_type = msg_type.strip()
                content = payload.get("string")
                if not valid_text(content):
                    continue
                if not auth.accept_sequence(payload):
                    continue

                if msg_type == "cmd":
                    result = input_service.execute_command(str(content or "").strip())
                    resp = {
                        "type": "cmd_result",
                        "string": str(content or "").strip(),
                        "ok": bool(result.output.get("ok")) if isinstance(result.output, dict) else False,
                        "message": result.output.get("message") if isinstance(result.output, dict) else result.display_text,
                    }
                    await websocket.send(json.dumps(resp, ensure_ascii=False))
                else:
                    input_service.handle_text(str(content or ""))

        except (ConnectionClosedOK, ConnectionClosedError, ConnectionClosed, ConnectionResetError, OSError):
            pass
        finally:
            c = client_counter.dec()
            notify("手机已断开", f"连接数：{c}")

    return ws_handler
