import hmac
import secrets
import threading


class SessionAuth:
    def __init__(self):
        self.token = secrets.token_urlsafe(32)
        self._sequences = {}
        self._lock = threading.Lock()

    def reset(self):
        with self._lock:
            self.token = secrets.token_urlsafe(32)
            self._sequences.clear()

    def accept_sequence(self, payload):
        client, seq = payload.get("client_id"), payload.get("seq")
        if client is None and seq is None:
            return True  # Existing clients do not send sequence numbers.
        if (not isinstance(client, str) or not 1 <= len(client) <= 128
                or type(seq) is not int or not 0 <= seq <= 2**53 - 1):
            return False
        with self._lock:
            if client not in self._sequences and len(self._sequences) >= 4096:
                return False
            if seq <= self._sequences.get(client, -1):
                return False
            self._sequences[client] = seq
            return True

    def accepts(self, value):
        if not isinstance(value, str):
            return False
        try:
            return hmac.compare_digest(self.token.encode("ascii"), value.encode("ascii"))
        except UnicodeEncodeError:
            return False
