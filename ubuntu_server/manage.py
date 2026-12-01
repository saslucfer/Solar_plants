"""Server-side administration. Password input never goes in command arguments."""
import getpass
import argparse
import os
import sys
import tarfile
from pathlib import Path

from filelock import FileLock
from .storage import PLANTS
from .accounts import ACCOUNT_FILE, read_accounts, set_account


def main():
    folder = Path(os.environ.get("ATLAS_DATA_DIR", "data")).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    if sys.argv[1:] == ["backup"]:
        with FileLock(folder / ".atlas.lock", timeout=60):
            with tarfile.open(fileobj=sys.stdout.buffer, mode="w|gz") as archive:
                for name in [plant[2] for plant in PLANTS] + ["project-notes.json", "project-notes.json.bak", ".session-secret", ".admin-password.hash", ACCOUNT_FILE]:
                    path = folder / name
                    if path.is_file():
                        archive.add(path, arcname=name)
        return
    parser = argparse.ArgumentParser()
    parser.add_argument("command", choices=("set-password", "set-account"))
    parser.add_argument("role", nargs="?", choices=("admin", "user"), default="admin")
    parser.add_argument("--username")
    args = parser.parse_args()
    accounts = read_accounts(folder)
    username = args.username or accounts.get(args.role, {}).get("username") or args.role
    password = getpass.getpass(f"New password for {username} ({args.role}, at least 12 characters): ")
    if len(password) < 12 or len(password) > 1000:
        raise SystemExit("Password must have 12 to 1000 characters.")
    if password != getpass.getpass("Repeat password: "):
        raise SystemExit("Passwords did not match.")
    with FileLock(folder / ".atlas.lock", timeout=15):
        try:
            set_account(folder, args.role, username, password)
        except ValueError as error:
            raise SystemExit(str(error)) from None
    print(f"Account {username} ({args.role}) saved. Earlier sessions for this account have been revoked.")


if __name__ == "__main__":
    main()
