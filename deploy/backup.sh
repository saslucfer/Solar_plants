#!/usr/bin/env bash
set -euo pipefail
umask 077
script_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
destination="${1:-/var/backups/solar-plants}"
mkdir -p -- "$destination"
temporary="$(mktemp "$destination/solar-plants-$(date -u +%Y%m%dT%H%M%SZ)-XXXXXX.partial")"
target="${temporary%.partial}.tar.gz"
trap 'rm -f -- "$temporary"' EXIT
cd -- "$script_dir"
docker compose exec -T app python -m ubuntu_server.manage backup > "$temporary"
test -s "$temporary"
mv -- "$temporary" "$target"
printf 'Backup saved: %s\n' "$target"
