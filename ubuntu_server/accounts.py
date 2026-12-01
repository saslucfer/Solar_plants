"""Two server-managed accounts; only password hashes are persisted."""
import hashlib
import json
import re

from werkzeug.security import generate_password_hash

from .storage import ApiError, atomic_write

ACCOUNT_FILE = ".accounts.json"
ROLES = {"admin", "user"}
USERNAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.-]{2,63}\Z")


def read_accounts(folder):
    path = folder / ACCOUNT_FILE
    if not path.exists():
        return {}
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
        accounts = payload["accounts"]
        if payload["schemaVersion"] != 1 or not isinstance(accounts, dict) or set(accounts) - ROLES:
            raise ValueError()
        seen = set()
        for role, account in accounts.items():
            username = account["username"]
            hashed = account["passwordHash"]
            if not isinstance(username, str) or not USERNAME.fullmatch(username) or username.casefold() in seen:
                raise ValueError()
            if not isinstance(hashed, str) or not hashed.startswith(("scrypt:", "pbkdf2:")):
                raise ValueError()
            seen.add(username.casefold())
        return accounts
    except (ValueError, KeyError, TypeError, OSError):
        raise ApiError("تنظیمات حساب‌ها قابل خواندن نیست؛ با مدیر سامانه تماس بگیرید.", 503) from None


def account_stamp(role, account):
    value = json.dumps([role, account["username"], account["passwordHash"]], ensure_ascii=False)
    return hashlib.sha256(value.encode()).hexdigest()


def set_account(folder, role, username, password):
    if role not in ROLES or not USERNAME.fullmatch(username):
        raise ValueError("Username must be 3–64 letters, digits, dots, underscores or hyphens, beginning with a letter or digit.")
    if not 12 <= len(password) <= 1000:
        raise ValueError("Password must have 12 to 1000 characters.")
    accounts = read_accounts(folder)
    if any(other != role and account["username"].casefold() == username.casefold() for other, account in accounts.items()):
        raise ValueError("The two accounts must have different usernames.")
    accounts[role] = dict(username=username, passwordHash=generate_password_hash(password))
    atomic_write(folder / ACCOUNT_FILE, json.dumps(dict(schemaVersion=1, accounts=accounts), ensure_ascii=False).encode())
