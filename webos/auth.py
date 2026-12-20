"""
MuyokOS Authentication & Session Security Module:
- PBKDF2-HMAC-SHA256 salted password storage (webos/data/auth.json)
- HMAC-SHA256 signed HttpOnly session cookie (24h TTL)
- Per-IP brute-force rate limiter (5 failed attempts -> 60s lockout)
- Shared validator for both HTTP middleware and WebSocket endpoints (e.g. web_terminal)
"""
from __future__ import annotations

import hashlib
import hmac
import json
import os
import secrets
import time
from pathlib import Path
from typing import Dict, Optional, Tuple

AUTH_FILE = Path(__file__).resolve().parent / "data" / "auth.json"
COOKIE_NAME = "muyok_session"
SESSION_TTL = 24 * 3600  # 24 hours
MAX_FAILS = 5
LOCKOUT_SEC = 60
INTERNAL_TOKEN = secrets.token_hex(24)

# In-memory brute-force tracker: ip -> (fail_count, lock_until_ts)
_FAIL_MAP: Dict[str, Tuple[int, float]] = {}


def _hash_password(password: str, salt_hex: str) -> str:
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(salt_hex), 120_000)
    return dk.hex()


def load_auth_store() -> Dict[str, str]:
    AUTH_FILE.parent.mkdir(parents=True, exist_ok=True)
    if AUTH_FILE.is_file():
        try:
            data = json.loads(AUTH_FILE.read_text(encoding="utf-8"))
            if all(k in data for k in ("username", "salt", "pw_hash", "secret")):
                return data
        except Exception:
            pass

    username = os.getenv("MUYOK_ADMIN_USER", "admin").strip() or "admin"
    default_pw = os.getenv("MUYOK_ADMIN_PASS", "muyok403")
    salt = secrets.token_hex(16)
    store = {
        "username": username,
        "salt": salt,
        "pw_hash": _hash_password(default_pw, salt),
        "secret": secrets.token_hex(32),
    }
    AUTH_FILE.write_text(json.dumps(store, indent=2), encoding="utf-8")
    try:
        os.chmod(AUTH_FILE, 0o600)
    except Exception:
        pass
    return store


def verify_credentials(username: str, password: str, client_ip: str = "127.0.0.1") -> Tuple[bool, str]:
    now = time.time()
    fails, lock_until = _FAIL_MAP.get(client_ip, (0, 0.0))
    if now < lock_until:
        wait = int(lock_until - now) + 1
        return False, f"密码错误次数过多，请 {wait} 秒后再试"

    store = load_auth_store()
    u_ok = hmac.compare_digest(username.strip(), store["username"])
    p_ok = hmac.compare_digest(_hash_password(password, store["salt"]), store["pw_hash"])
    if u_ok and p_ok:
        _FAIL_MAP.pop(client_ip, None)
        return True, "OK"

    fails += 1
    if fails >= MAX_FAILS:
        _FAIL_MAP[client_ip] = (0, now + LOCKOUT_SEC)
        return False, f"连续输错 {MAX_FAILS} 次，已锁定 {LOCKOUT_SEC} 秒"
    _FAIL_MAP[client_ip] = (fails, 0.0)
    return False, f"用户名或密码错误（剩余 {MAX_FAILS - fails} 次尝试）"


def change_password(old_password: str, new_password: str) -> Tuple[bool, str]:
    store = load_auth_store()
    if not hmac.compare_digest(_hash_password(old_password, store["salt"]), store["pw_hash"]):
        return False, "当前密码不正确"
    if len(new_password) < 4:
        return False, "新密码长度至少 4 位"
    new_salt = secrets.token_hex(16)
    store["salt"] = new_salt
    store["pw_hash"] = _hash_password(new_password, new_salt)
    # Rotate signing secret to invalidate old sessions
    store["secret"] = secrets.token_hex(32)
    AUTH_FILE.write_text(json.dumps(store, indent=2), encoding="utf-8")
    return True, "密码修改成功"


def create_session_token(username: str) -> str:
    store = load_auth_store()
    exp = int(time.time()) + SESSION_TTL
    payload = f"{username}|{exp}"
    sig = hmac.new(store["secret"].encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).hexdigest()
    return f"{payload}|{sig}"


def verify_session_token(token: Optional[str]) -> Optional[str]:
    if not token or token.count("|") != 2:
        return None
    username, exp_str, sig = token.split("|", 2)
    try:
        exp = int(exp_str)
    except ValueError:
        return None
    if time.time() > exp:
        return None
    store = load_auth_store()
    expected = hmac.new(store["secret"].encode("utf-8"), f"{username}|{exp_str}".encode("utf-8"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(sig, expected):
        return None
    return username
