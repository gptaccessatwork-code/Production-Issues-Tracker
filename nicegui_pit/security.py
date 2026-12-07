"""Server-owned, per-client authorization. No authentication state comes from the browser."""
import contextlib
import contextvars
import functools
import hashlib
import hmac
import json
import secrets
import time
from dataclasses import dataclass
from .paths import SETTINGS_PATH

ITERATIONS = 600_000
SESSION_SECONDS = 8 * 60 * 60
_current = contextvars.ContextVar('pit_admin', default=None)
_attempts = {}


def password_record(password):
    if len(password) < 10:
        raise ValueError('Use an admin password of at least 10 characters.')
    salt = secrets.token_hex(24)
    digest = hashlib.pbkdf2_hmac('sha256', password.encode(), bytes.fromhex(salt), ITERATIONS).hex()
    return {'salt': salt, 'digest': digest, 'iterations': ITERATIONS}


def load_settings():
    if not SETTINGS_PATH.exists():
        raise RuntimeError('Set the admin password first: run Set Admin Password.cmd.')
    data = json.loads(SETTINGS_PATH.read_text(encoding='utf-8'))
    if not isinstance(data.get('admin'), dict):
        raise RuntimeError('Admin password is missing. Run Set Admin Password.cmd.')
    return data


def save_password(password, *, default_host="0.0.0.0"):
    data = json.loads(SETTINGS_PATH.read_text(encoding='utf-8')) if SETTINGS_PATH.exists() else {}
    data['admin'] = password_record(password)
    data.setdefault('host', default_host)
    data.setdefault('port', 8080)
    data.setdefault('session_secret', secrets.token_urlsafe(48))
    temp = SETTINGS_PATH.with_suffix('.tmp')
    temp.write_text(json.dumps(data, indent=2), encoding='utf-8')
    temp.replace(SETTINGS_PATH)


@dataclass
class AdminSession:
    expires: float = 0

    @property
    def active(self):
        return time.monotonic() < self.expires

    def lock(self):
        self.expires = 0

    def login(self, password, address):
        now = time.monotonic()
        failures = [t for t in _attempts.get(address, []) if now - t < 300]
        _attempts[address] = failures
        if len(failures) >= 5:
            raise ValueError('Too many attempts. Try again in five minutes.')
        record = load_settings()['admin']
        digest = hashlib.pbkdf2_hmac('sha256', password.encode(), bytes.fromhex(record['salt']), record['iterations']).hex()
        if not hmac.compare_digest(digest, record['digest']):
            failures.append(now)
            raise ValueError('Incorrect admin password.')
        _attempts.pop(address, None)
        self.expires = now + SESSION_SECONDS


def require_admin():
    session = _current.get()
    if session is None or not session.active:
        raise PermissionError('Admin access is locked. Unlock before making changes.')


@contextlib.contextmanager
def authorized(session):
    token = _current.set(session)
    try:
        require_admin()
        yield
    finally:
        _current.reset(token)


def admin_write(function):
    @functools.wraps(function)
    def guarded(*args, **kwargs):
        require_admin()
        return function(*args, **kwargs)
    return guarded
