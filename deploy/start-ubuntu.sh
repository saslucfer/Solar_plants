#!/usr/bin/env bash
set -euo pipefail
script_dir="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
repo_dir="$(cd -- "$script_dir/.." && pwd)"
if ! docker compose version >/dev/null 2>&1; then
    printf 'Install Docker Engine and the Compose plugin first: https://docs.docker.com/engine/install/ubuntu/\n' >&2
    exit 1
fi
if [[ ! -f "$script_dir/.env" ]]; then
    cp -- "$script_dir/.env.example" "$script_dir/.env"
    chmod 600 -- "$script_dir/.env"
    printf 'Edit deploy/.env with your domain or server IP, then run this command again.\n'
    exit 1
fi
if grep -Eq 'dashboard\.example\.com|YOUR_SERVER_IP' "$script_dir/.env"; then
    printf 'Replace the example values in deploy/.env first.\n' >&2
    exit 1
fi
names=('Ali Abad' 'Damghan' 'Evaz' 'Hosnije' 'Lar' 'Marave Tape' 'Natanz' 'Safi Abad' 'Shahreza')
for name in "${names[@]}"; do
    if [[ ! -f "$repo_dir/data/$name MDL.xlsx" ]]; then
        printf 'Missing data file: %s\n' "$repo_dir/data/$name MDL.xlsx" >&2
        exit 1
    fi
done
if [[ "$(id -u)" != 0 ]]; then
    printf 'Run with sudo so data-folder ownership can be set for the app container.\n' >&2
    exit 1
fi
if [[ "$(realpath -e -- "$repo_dir/data")" != "$repo_dir/data" ]]; then
    printf 'The data folder must be a real directory inside this checkout.\n' >&2
    exit 1
fi
chown -R 10001:10001 -- "$repo_dir/data"
chmod 700 -- "$repo_dir/data"
cd -- "$script_dir"
docker compose config --quiet
docker compose up -d --build --wait
printf '\nDashboard started. Configure both login accounts with:\n  cd %s\n  sudo docker compose exec app python -m ubuntu_server.manage set-account admin --username admin\n  sudo docker compose exec app python -m ubuntu_server.manage set-account user --username user\n' "$script_dir"
