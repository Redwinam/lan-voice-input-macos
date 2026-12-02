import contextlib
import io
import asyncio
import json
import socket
import tempfile
import unittest
import urllib.request
from pathlib import Path
from unittest.mock import Mock, patch

import server
import websockets
from lanvi_server_state import state


class ServerSplitTests(unittest.TestCase):
    def test_legacy_imports_and_shared_state(self):
        from server import build_urls, get_ports, get_qr_url, load_config, start_services

        self.assertTrue(all(callable(x) for x in (build_urls, load_config, start_services)))
        with patch.object(server, "HTTP_PORT", 2345), patch.object(server, "WS_PORT", 2346):
            self.assertEqual(get_ports(), (2345, 2346))
            self.assertEqual(state.HTTP_PORT, 2345)
            old_qr, old_url = server.QR_PAYLOAD_URL, server.QR_URL
            try:
                build_urls("127.0.0.1")
                self.assertTrue(get_qr_url().startswith("http://127.0.0.1:2345/#token="))
                self.assertEqual(vars(server)["QR_PAYLOAD_URL"], get_qr_url())
            finally:
                server.QR_PAYLOAD_URL, server.QR_URL = old_qr, old_url

    def test_configuration_updates_shared_state(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "config.json"
            path.write_text('{"user_ip":"10.0.0.2","commands":[],"extra":1}')
            with patch.multiple(server, CONFIG_PATH_PRIMARY=str(path), CONFIG_PATH_LEGACY=str(path),
                                CONFIG_PATH_FALLBACK=str(path), CONFIG_PATH_IN_USE=None,
                                USER_IP=None, COMMANDS=[], CONFIG_DATA={}):
                server.load_config()
                self.assertEqual(server.USER_IP, "10.0.0.2")
                server.USER_IP = "10.0.0.3"
                server.save_config()
                self.assertIn('"10.0.0.3"', path.read_text())
                self.assertEqual(state.CONFIG_DATA["extra"], 1)

    def test_lifecycle_and_entrypoint_use_compatible_symbols(self):
        fake_thread, fake_event = Mock(), Mock()
        fake_thread.is_alive.return_value = False
        with patch.multiple(server, SERVICE_RUNNING=False, HTTP_PORT=None, WS_PORT=None,
                            QR_URL=None, QR_PAYLOAD_URL=None, HTTP_SERVER=None,
                            HTTP_THREAD=None, WS_THREAD=None, WS_LOOP=None, WS_SERVER=None,
                            USER_IP=None), \
             patch.object(server, "ensure_macos_accessibility_permission", return_value=True), \
             patch.object(server, "choose_free_port", side_effect=[18080, 18765]), \
             patch.object(server, "get_ipv4_candidates", return_value=[("en0", "192.168.1.2")]), \
             patch.object(server, "notify"), \
             patch.object(server.threading, "Thread", return_value=fake_thread), \
             patch.object(server.threading, "Event", return_value=fake_event), \
             contextlib.redirect_stdout(io.StringIO()):
            old_token = server.session_auth.token
            server.start_services()
            self.assertTrue(server.is_service_running())
            self.assertEqual(server.get_ports(), (18080, 18765))
            self.assertNotEqual(server.session_auth.token, old_token)
            server.stop_services()
            self.assertFalse(server.is_service_running())
            self.assertEqual(server.get_ports(), (None, None))

        with patch.object(server, "load_config") as load, \
             patch.object(server, "start_services") as start, \
             patch.object(server, "run_tray") as tray, \
             contextlib.redirect_stdout(io.StringIO()):
            server.main()
            load.assert_called_once_with()
            start.assert_called_once_with(open_qr=False)
            tray.assert_called_once_with()

    def test_static_page_and_http_auth_share_server_state(self):
        client = server.app.test_client()
        response = client.get("/")
        self.assertEqual(response.status_code, 200)
        self.assertIn("no-store", response.headers["Cache-Control"])
        response.close()
        for name in ("style1.css", "style2.css", "style3.css",
                     "app1.js", "app2.js", "app3.js", "app4.js"):
            asset = client.get("/frontend/" + name)
            self.assertEqual(asset.status_code, 200)
            self.assertIn("no-store", asset.headers["Cache-Control"])
            asset.close()
        self.assertEqual(client.get("/frontend/unknown.js").status_code, 404)
        self.assertEqual(client.post("/send", json={"string": "test"}).status_code, 401)

    def test_real_service_lifecycle_and_websocket(self):
        def free_port(_):
            with socket.socket() as sock:
                sock.bind(("127.0.0.1", 0))
                return sock.getsockname()[1]

        with patch.object(server, "ensure_macos_accessibility_permission", return_value=True), \
             patch.object(server, "choose_free_port", side_effect=free_port), \
             patch.object(server, "get_ipv4_candidates", return_value=[("local", "127.0.0.1")]), \
             patch.object(server, "get_lan_ip_best_effort", return_value="127.0.0.1"), \
             patch.object(server, "notify"), \
             patch.object(server.input_service, "handle_text") as handle, \
             contextlib.redirect_stdout(io.StringIO()):
            try:
                server.start_services()
                with urllib.request.urlopen(f"http://127.0.0.1:{server.HTTP_PORT}/health", timeout=3) as response:
                    self.assertTrue(json.load(response)["ok"])

                async def send_text():
                    async with websockets.connect(f"ws://127.0.0.1:{server.WS_PORT}") as ws:
                        await ws.send(json.dumps({"token": server.session_auth.token, "string": "hello"}))
                        for _ in range(100):
                            if handle.called:
                                return
                            await asyncio.sleep(0.01)
                        self.fail("WebSocket message was not handled")

                asyncio.run(send_text())
                handle.assert_called_once_with("hello")
            finally:
                server.stop_services()
            self.assertEqual(server.get_ports(), (None, None))
