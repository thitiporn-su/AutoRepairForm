"""Password setup and verification for the location reset action."""
import hashlib
import hmac
from pathlib import Path
import secrets

from location_pool import BASE

PASSWORD_FILE = BASE / "reset_password.key"


def _derive(password, salt):
    return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 600_000)


def configure(password, confirmation, path=PASSWORD_FILE):
    if not password.strip() or len(password) < 8:
        raise ValueError("Use at least 8 characters.")
    if password != confirmation:
        raise ValueError("Passwords do not match.")
    salt = secrets.token_bytes(16)
    record = salt + _derive(password, salt)
    with Path(path).open("xb") as file:
        file.write(record)


def verify(password, path=PASSWORD_FILE):
    record = Path(path).read_bytes()
    if len(record) != 48:
        raise ValueError("Invalid reset password file. Contact your supervisor.")
    return hmac.compare_digest(record[16:], _derive(password, record[:16]))
