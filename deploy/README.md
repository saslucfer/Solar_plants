# Ubuntu / ParsPack deployment

This backend runs without Windows or Microsoft Excel. A Persian login page protects the dashboard and every data endpoint. It has two separate username/password accounts: a user can view documents, notes and PDF reports; an administrator can also edit document status/dates, save project notes and download raw Excel workbooks. Roles are enforced on the server.

## 1. Prepare the server

Use an Ubuntu server with Docker Engine and the Docker Compose plugin installed using the [official Ubuntu instructions](https://docs.docker.com/engine/install/ubuntu/). The application uses Chromium to generate Persian PDFs. Allow inbound TCP 80 and 443; keep SSH available. Check for an existing web server before assigning those ports.

Clone the repository to `/opt/solar-plants`. Keep application code and data separate:

```bash
sudo git clone https://github.com/saslucfer/Solar_plants.git /opt/solar-plants
sudo mkdir -p /opt/solar-plants/data
```

Upload all nine original `* MDL.xlsx` files into `/opt/solar-plants/data/` using SFTP or SCP. Also upload your existing `project-notes.json` and, if present, `project-notes.json.bak` from the Windows dashboard folder. These private data files are excluded from Git and from the Docker image.

After deployment, the files **on the server** are the working copies. Browser edits update those Excel files. Files remaining on your PC are separate copies; they do not synchronize across the Internet automatically. After administrator sign-in, the “حساب مدیر” dialog offers a download of the current Excel file for each plant.

## 2. Address and HTTPS

Point the domain's DNS A record to the server's public IPv4 address. If you add an AAAA record, it must point to working IPv6 on the same server.

```bash
cd /opt/solar-plants/deploy
sudo cp .env.example .env
sudo chmod 600 .env
sudo nano .env
```

Set `SITE_ADDRESS` to your domain (for example `solar.your-domain.ir`) and `PUBLIC_ORIGIN` to its exact HTTPS URL (`https://solar.your-domain.ir`). Caddy obtains and renews the certificate automatically when the domain reaches the server and ports 80/443 are open.

To use a public IP before domain DNS is ready, set `SITE_ADDRESS=YOUR_SERVER_IP`, `PUBLIC_ORIGIN=https://YOUR_SERVER_IP`, and `CADDY_CONFIG_FILE=./Caddyfile.ip`. This configuration explicitly requests a [short-lived Let's Encrypt IP certificate](https://letsencrypt.org/2026/01/15/6day-and-ip-general-availability) and lets Caddy renew it automatically. Ports 80/443 must reach this server. When switching to the domain, update the two address values, remove `CADDY_CONFIG_FILE`, and rerun the start script. Administrator sign-in requires HTTPS. Do not expose the Python/Gunicorn port directly.

To keep the IP working while also preparing a domain, use `CADDY_CONFIG_FILE=./Caddyfile.ip-and-domain`, `SITE_ADDRESS=YOUR_SERVER_IP`, `DASHBOARD_DOMAIN=your-domain.ir`, and leave `PUBLIC_ORIGIN=` empty. Caddy serves only these configured hosts; write requests must match the current request's origin and pass the session's CSRF check. Domain certificate requests retry automatically while DNS is pending. Once its A record reaches the server, Caddy can validate and activate the domain without another application change. The IP keeps its separate certificate.

## 3. Start and configure both accounts

```bash
sudo bash /opt/solar-plants/deploy/start-ubuntu.sh
cd /opt/solar-plants/deploy
sudo docker compose exec app python -m ubuntu_server.manage set-account admin --username admin
sudo docker compose exec app python -m ubuntu_server.manage set-account user --username user
```

Each command prompts for a password and confirmation; use different passwords of at least 12 characters. Passwords never go in URLs, Git files, command arguments or logs. Only password hashes and usernames are saved in `data/.accounts.json`. There are no built-in passwords and no public registration. Visit `/login`, choose the matching account type, and enter its username and password. Changing an account's username or password revokes its earlier sessions without signing out the other account. `set-password` remains an alias for changing the administrator account's password. Old password-only administrator sessions cannot authenticate to the new dashboard; configure the two accounts before restarting an upgraded deployment.

```bash
sudo docker compose ps
sudo docker compose logs --tail=100 app caddy
```

The containers restart after a server reboot. The application runs as a non-root user with a read-only container filesystem; only the persistent data folder and temporary working space are writable. Do not change the app to multiple Gunicorn workers without reviewing cache and rate-limit coordination. File writes already use a shared file lock, atomic replacement and backups.

## 4. Backups, updates and Excel uploads

```bash
sudo bash /opt/solar-plants/deploy/backup.sh /var/backups/solar-plants
```

Backups contain the nine current workbooks, saved project notes and account/session files. Keep a copy away from the VPS. They contain project data and administrator password hashes; the script creates them with private permissions. Schedule the command daily through root's crontab if desired. Existing per-edit workbook backups remain under `data/workbook-backups/`.

Before an update, make a backup. Update only the code and rebuild; keep `data/`, `deploy/.env` and Caddy's certificate volumes:

```bash
cd /opt/solar-plants/deploy
sudo bash backup.sh /var/backups/solar-plants
cd ..
sudo git pull --ff-only
sudo bash deploy/start-ubuntu.sh
```

To replace an Excel workbook with a version edited on your PC: back up, stop the app with `sudo docker compose stop app`, upload the exact original filename into `data/`, then run `sudo bash /opt/solar-plants/deploy/start-ubuntu.sh`. This avoids an upload replacing browser edits in progress. Download the latest server workbook first to avoid uploading an older copy.

For disaster recovery, stop the app, restore the contents of a trusted backup archive into the data folder, and run the start script again. Do not run `docker compose down -v` during ordinary updates, since that removes Caddy certificate volumes.

## Local backend verification

```bash
python -m pip install -r ubuntu_server/requirements.txt
python -m unittest discover -s ubuntu_server/tests -v
```

The tests create temporary Excel fixtures and never edit the original workbooks. A local development run can use `ATLAS_DATA_DIR` pointing at copies, `ATLAS_COOKIE_SECURE=false`, and `python -m ubuntu_server.app`; production uses Gunicorn behind Caddy with secure cookies.
