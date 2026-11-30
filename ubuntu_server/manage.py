"""Server-side administration. Password input never goes in command arguments."""
import getpass
import os
import sys
import tarfile
from pathlib import Path

from filelock import FileLock
from werkzeug.security import generate_password_hash

from .storage import PLANTS, atomic_write


def main():
    folder = Path(os.environ.get("ATLAS_DATA_DIR", "data")).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    if sys.argv[1:] == ["backup"]:
        with FileLock(folder / ".atlas.lock", timeout=60):
            with tarfile.open(fileobj=sys.stdout.buffer, mode="w|gz") as archive:
                for name in [plant[2] for plant in PLANTS] + ["project-notes.json", "project-notes.json.bak", ".session-secret", ".admin-password.hash"]:
                    path = folder / name
                    if path.is_file():
                        archive.add(path, arcname=name)
        return
    if sys.argv[1:] != ["set-password"]:
        raise SystemExit("Usage: python -m ubuntu_server.manage {set-password|backup}")
    password = getpass.getpass("New administrator password (at least 12 characters): ")
    if len(password) < 12 or len(password) > 1000:
        raise SystemExit("Password must have 12 to 1000 characters.")
    if password != getpass.getpass("Repeat password: "):
        raise SystemExit("Passwords did not match.")
    with FileLock(folder / ".atlas.lock", timeout=15):
        atomic_write(folder / ".admin-password.hash", generate_password_hash(password).encode())
    print("Administrator password saved. Existing administrator sessions have been revoked.")


if __name__ == "__main__":
    main()
