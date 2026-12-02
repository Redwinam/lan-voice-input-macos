import hmac
import secrets


class SessionAuth:
    def __init__(self):
        self.token = secrets.token_urlsafe(32)

    def reset(self):
        self.token = secrets.token_urlsafe(32)

    def accepts(self, value):
        if not isinstance(value, str):
            return False
        try:
            return hmac.compare_digest(self.token.encode("ascii"), value.encode("ascii"))
        except UnicodeEncodeError:
            return False
