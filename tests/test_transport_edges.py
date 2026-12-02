import asyncio
import json
import unittest
from unittest.mock import Mock

from lanvi_auth import SessionAuth
from lanvi_transport import ClientCounter, create_http_app, make_ws_handler


class TransportEdgeTests(unittest.TestCase):
    def setUp(self):
        self.auth = SessionAuth()
        self.service = Mock()
        self.client = create_http_app(lambda _: "index.html", lambda: (1, 2),
                                      lambda: "", self.service, self.auth).test_client()
        self.headers = {"Authorization": "Bearer " + self.auth.token}

    def socket(self, messages):
        class Socket:
            closed = None
            def __aiter__(self):
                async def stream():
                    for message in messages:
                        yield message
                return stream()
            async def close(self, **kwargs):
                self.closed = kwargs
        sock = Socket()
        handler = make_ws_handler(self.service, Mock(), lambda: (1, 2), ClientCounter(), self.auth)
        asyncio.run(handler(sock))
        return sock

    def test_oversize_and_invalid_utf8_are_not_injected(self):
        for raw in (b'{"string":"\xff"}', b'{"string":"\\ud800"}', b'{"string":"truncated'):
            response = self.client.post('/send', data=raw, content_type='application/json', headers=self.headers)
            self.assertEqual(response.status_code, 400)
        self.assertEqual(self.socket(['x' * 1_000_001]).closed['code'], 1009)
        self.assertEqual(self.socket(['\ud800']).closed['code'], 1007)
        self.socket([json.dumps({'token': self.auth.token, 'string': '\ud800'})])
        self.service.handle_text.assert_not_called()

    def test_replay_and_out_of_order_across_transports(self):
        def payload(seq):
            return {'token': self.auth.token, 'client_id': 'device', 'seq': seq, 'string': str(seq)}
        response = self.client.post('/send', json=payload(3), headers=self.headers)
        self.assertEqual(response.status_code, 200)
        self.socket([json.dumps(payload(n)) for n in (3, 2, 5, 4, 6)])
        response = self.client.post('/send', json=payload(5), headers=self.headers)
        self.assertEqual(response.status_code, 409)
        self.assertEqual([call.args[0] for call in self.service.handle_text.call_args_list], ['3', '5', '6'])

    def test_sequence_validation_and_reset(self):
        for seq in (-1, True, 1.5, 2**53):
            self.assertFalse(self.auth.accept_sequence({'client_id': 'a', 'seq': seq}))
        self.assertTrue(self.auth.accept_sequence({'client_id': 'a', 'seq': 1}))
        self.auth.reset()
        self.assertTrue(self.auth.accept_sequence({'client_id': 'a', 'seq': 1}))
