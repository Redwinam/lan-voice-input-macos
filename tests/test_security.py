import asyncio
import json
import unittest
from unittest.mock import Mock, patch

from lanvi_auth import SessionAuth
from lanvi_transport import ClientCounter, create_http_app, make_ws_handler


class SecurityTests(unittest.TestCase):
    def setUp(self):
        self.auth = SessionAuth()
        self.service = Mock()
        self.app = create_http_app(lambda _: "index.html", lambda: (1, 2),
                                   lambda: "http://localhost/#secret", self.service, self.auth)

    def test_http_requires_token_for_text_and_commands(self):
        client = self.app.test_client()
        for kind in ("text", "cmd"):
            self.assertEqual(client.post("/send", json={"type": kind, "string": "hello"}).status_code, 401)
        self.service.handle_text.assert_not_called()
        self.service.execute_command.assert_not_called()
        response = client.post("/send", json={"string": "hello"},
                               headers={"Authorization": "Bearer " + self.auth.token})
        self.assertEqual(response.status_code, 200)
        self.service.handle_text.assert_called_once_with("hello")
        self.assertNotIn("secret", client.get("/config").get_data(as_text=True))

    def test_http_body_limit(self):
        response = self.app.test_client().post(
            "/send", data=b"x" * 1_000_001, content_type="application/json",
            headers={"Authorization": "Bearer " + self.auth.token})
        self.assertEqual(response.status_code, 413)
        self.service.handle_text.assert_not_called()

    def test_token_rotation_and_unicode(self):
        token = self.auth.token
        self.assertTrue(self.auth.accepts(token))
        self.assertFalse(self.auth.accepts("中文"))
        self.auth.reset()
        self.assertFalse(self.auth.accepts(token))

    def test_websocket_rejects_unauthorized_and_binary(self):
        async def run(message):
            class Socket:
                closed = None
                def __aiter__(self):
                    async def messages():
                        yield message
                    return messages()
                async def close(self, **kwargs):
                    self.closed = kwargs
            sock = Socket()
            handler = make_ws_handler(self.service, Mock(), lambda: (1, 2), ClientCounter(), self.auth)
            await handler(sock)
            return sock.closed
        self.assertEqual(asyncio.run(run(json.dumps({"string": "x"})))["code"], 1008)
        self.assertEqual(asyncio.run(run(b"audio"))["code"], 1003)
        self.service.handle_text.assert_not_called()
        self.service.execute_command.assert_not_called()
        self.assertIsNone(asyncio.run(run(json.dumps({"string": "ok", "token": self.auth.token}))))
        self.service.handle_text.assert_called_once_with("ok")


if __name__ == "__main__":
    unittest.main()
