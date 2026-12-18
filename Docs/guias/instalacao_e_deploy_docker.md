🌐 **Language / Idioma:** **English** | [Português (PT-BR)](instalacao_e_deploy_docker.pt-BR.md)

# Docker Compose Installation and Deployment Guide

> **Environment:** Linux / WSL2 (Ubuntu 22.04+) / Windows 10/11  
> **Orchestrator:** [`docker-compose.yml`](../../docker-compose.yml) | [`00-iniciar.sh`](../../00-iniciar.sh) | [`util/deploy/migrar_para_producao.sh`](../../util/deploy/migrar_para_producao.sh)

<!-- doc-ref: 00-iniciar.sh::start_system -->
<!-- doc-ref: 00-iniciar.sh::deploy_producao -->
<!-- doc-ref: init.py::setup_environment -->
<!-- doc-ref: util/deploy/migrar_para_producao.sh -->
<!-- doc-ref: util/rede_firewall/configurar_portproxy_firewall.ps1 -->

---

## 🎯 1. Prerequisites

- **Docker Desktop** (on Windows) or **Docker Engine + Docker Compose v2** (on native Linux/WSL).
- Ports `8501` (Streamlit), `8510` (REST API, loopback by default), `5432` (PostgreSQL, loopback), and `8080` (Evolution API, loopback).

---

## 🚀 2. Quick Start

### On Linux or WSL (Ubuntu):
The project includes an automated launcher that, even on a freshly cloned machine:
1. Automatically creates `.env` from `.env.example` if it does not yet exist.
2. Creates the entire local directory structure (`data/`, `models/`, `debug_logs/`, `uploads/`, `src/js/`).
3. Starts the 4 containers (`db` PostgreSQL, `evolution-api`, `api` REST, and `web` Streamlit).
4. Automatically initializes all tables, initial settings, cron routines, and indexes in PostgreSQL (`init.py` -> `initialize_database()`) and displays a QR Code in the terminal for network access:

```bash
chmod +x 00-iniciar.sh
./00-iniciar.sh
```

### On Windows:
Simply double-click (also creates `.env` and folders automatically):
```cmd
00-iniciar.cmd
```

---

## 🐳 3. Day-to-Day Docker Commands

All commands must be run from the repository root:

### Start containers in the background:
```bash
docker compose up -d
```

### Follow real-time logs for the Streamlit app (`web`) or REST API (`api`):
```bash
docker compose logs -f web
docker compose logs -f api
```

### Follow database (`db`) logs:
```bash
docker compose logs -f db
```

### Stop containers:
```bash
docker compose down
```

### Restart the application after dependency changes:
```bash
docker compose restart web api
```

---

## 🌐 4. Accessing the Application

Open your browser at:
- **Main Dashboard:** [http://localhost:8501](http://localhost:8501)
- **Local Network Access:** `http://<YOUR-COMPUTER-IP>:8501`
- **REST API OpenAPI / Swagger:** [http://127.0.0.1:8510/docs](http://127.0.0.1:8510/docs)

---

## 🚀 5. Initial Migration and Continuous Deployment (WSL → WSL Production)

For environments where development runs on one WSL machine and temporary production runs on another dedicated WSL machine:

1. Configure `DEPLOY_HOST`, `DEPLOY_USER`, `DEPLOY_PORT` (e.g., `2222`), `DEPLOY_DEST_DIR`, and `DEPLOY_SSH_KEY` in the development `.env`.
2. **Full initial migration** (code, `.env`, `.secret.key`, `python_keyring`, `data/`, `models/`, `uploads/`, and volumes `postgres_data`, `evolution_instances`, `evolution_store`):
   ```bash
   ./util/deploy/migrar_para_producao.sh
   ```
3. **Continuous deployment of code updates** (preserves `.env`, `.secret.key`, database, and production data; runs `--build` only when `Dockerfile`, `pyproject.toml`, or `uv.lock` change, using `--no-build` + `restart` in all other cases and as a safe fallback against TLS/proxy blocks):
   ```bash
   ./00-iniciar.sh --deploy
   # or
   ./00-iniciar.sh -dp
   ```
4. **Port Forwarding & Firewall on Windows (WSL2):** Use the automated script [`util/rede_firewall/configurar_portproxy_firewall.ps1`](../../util/rede_firewall/configurar_portproxy_firewall.ps1) (see [`util/rede_firewall/README.md`](../../util/rede_firewall/README.md)) to configure `netsh interface portproxy` and Windows Defender Firewall rules for ports `2222`, `8501`, and `8510`.

---

## ⚡ 5.1 Dependency Management with `uv` (Fast Builds & Lockfile)

The [`Dockerfile`](../../Dockerfile) uses the static binaries of **`uv`** (written in Rust) to resolve and install locked dependencies from [`pyproject.toml`](../../pyproject.toml) + [`uv.lock`](../../uv.lock) into `/opt/venv` with BuildKit caching (`--mount=type=cache,target=/root/.cache/uv`), keeping `PATH="/opt/venv/bin:$PATH"` transparent for all `python`, `streamlit`, `uvicorn`, and `playwright` commands.

- **Corporate SSL Inspection Compatibility (MPMS):** The container writes `/etc/uv/uv.toml` and configures `UV_SYSTEM_CERTS=true` + `UV_INSECURE_HOST` for PyPI and GitHub Releases domains (including the spaCy model `pt_core_news_sm`).
- **Updating Dependencies:**
  ```bash
  uv add <package>
  # Update uv.lock after editing pyproject.toml:
  uv lock
  ```

---

## 🛠️ 6. Troubleshooting (WSL2 → WSL2 & Networking)

### 1. REST API (`8510`) returns `Connection reset by peer` for external clients
- **Cause:** By default, `BANCADA_API_BIND` in `.env` is `127.0.0.1` (loopback). When traffic arrives from another machine via Windows `netsh interface portproxy` to the internal WSL2 IP, `wslrelay` drops forwarding to `127.0.0.1`.
- **Solution:**
  1. In the production machine's `.env`, set `BANCADA_API_BIND="0.0.0.0"` (keeping `127.0.0.1` as the secure default in `docker-compose.yml`) and recreate the container: `docker compose up -d api`.
  2. In an elevated PowerShell (Admin) on the production Windows host, run [`util/rede_firewall/configurar_portproxy_firewall.ps1`](../../util/rede_firewall/configurar_portproxy_firewall.ps1) to update `portproxy` and the Firewall rule for port `8510` pointing to the current internal WSL2 IP (`hostname -I`).

### 2. SSH (`2222`) or ports `8501`/`8510` stop responding after reboot
- **Cause:** The `ssh` service in WSL2 does not start automatically after a reboot, or the internal WSL2 IP changed.
- **Solution:** In the production WSL2 instance, run `sudo service ssh start`, check the IP with `hostname -I | awk '{print $1}'`, and update `portproxy` in PowerShell (Admin) for ports `2222`, `8501`, and `8510`.

### 3. Error `x509: certificate signed by unknown authority` in `docker compose`
- **Cause:** The Docker daemon on a freshly installed WSL2 instance does not yet trust the corporate SSL inspection root certificate.
- **Solution:** Copy the CA `.crt` certificate to `/usr/local/share/ca-certificates/`, run `sudo update-ca-certificates`, and restart the service with `sudo service docker restart`.
