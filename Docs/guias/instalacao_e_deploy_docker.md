# Guia de Instalação e Deploy via Docker Compose

> **Ambiente:** Linux / WSL2 (Ubuntu 22.04+) / Windows 10/11  
> **Orquestrador:** [`docker-compose.yml`](../../docker-compose.yml) | [`00-iniciar.sh`](../../00-iniciar.sh) | [`util/deploy/migrar_para_producao.sh`](../../util/deploy/migrar_para_producao.sh)

<!-- doc-ref: 00-iniciar.sh::start_system -->
<!-- doc-ref: 00-iniciar.sh::deploy_producao -->
<!-- doc-ref: init.py::setup_environment -->
<!-- doc-ref: util/deploy/migrar_para_producao.sh -->
<!-- doc-ref: util/rede_firewall/configurar_portproxy_firewall.ps1 -->

---

## 🎯 1. Pré-Requisitos

- **Docker Desktop** (no Windows) ou **Docker Engine + Docker Compose v2** (no Linux nativo/WSL).
- Portas `8501` (Streamlit), `8510` (API REST, loopback por padrão), `5432` (PostgreSQL, loopback) e `8080` (Evolution API, loopback).

---

## 🚀 2. Inicialização Rápida

### No Linux ou WSL (Ubuntu):
O projeto conta com um inicializador automatizado que, mesmo em um computador recém-clonado:
1. Cria o `.env` automaticamente a partir do `.env.example`, caso ainda não exista.
2. Cria toda a estrutura de diretórios locais (`data/`, `models/`, `debug_logs/`, `uploads/`, `src/js/`).
3. Sobe os 4 contêineres (`db` PostgreSQL, `evolution-api`, `api` REST e `web` Streamlit).
4. Inicializa automaticamente todas as tabelas, configurações iniciais, rotinas de cron e índices no PostgreSQL (`init.py` -> `initialize_database()`) e exibe um QR Code no terminal para acesso via rede:

```bash
chmod +x 00-iniciar.sh
./00-iniciar.sh
```

### No Windows:
Basta clicar duas vezes em (também cria `.env` e pastas automaticamente):
```cmd
00-iniciar.cmd
```

---

## 🐳 3. Comandos Docker do Dia-a-Dia

Todos os comandos devem ser executados a partir da raiz do repositório:

### Subir os contêineres em segundo plano:
```bash
docker compose up -d
```

### Acompanhar logs da aplicação Streamlit (`web`) ou da API REST (`api`) em tempo real:
```bash
docker compose logs -f web
docker compose logs -f api
```

### Acompanhar logs do banco de dados (`db`):
```bash
docker compose logs -f db
```

### Parar os contêineres:
```bash
docker compose down
```

### Reiniciar a aplicação após alterações de dependências:
```bash
docker compose restart web api
```

---

## 🌐 4. Acessando a Aplicação

Abra o navegador em:
- **Painel Principal:** [http://localhost:8501](http://localhost:8501)
- **Acesso na Rede Local:** `http://<IP-DO-SEU-COMPUTADOR>:8501`
- **API REST OpenAPI / Swagger:** [http://127.0.0.1:8510/docs](http://127.0.0.1:8510/docs)

---

## 🚀 5. Migração Inicial e Deploy Contínuo (WSL → WSL Produção)

Para ambientes onde o desenvolvimento ocorre em uma máquina WSL e a produção temporária em outra máquina WSL dedicada:

1. Configure no `.env` de desenvolvimento as variáveis `DEPLOY_HOST`, `DEPLOY_USER`, `DEPLOY_PORT` (ex.: `2222`), `DEPLOY_DEST_DIR` e `DEPLOY_SSH_KEY`.
2. **Migração inicial completa** (código, `.env`, `.secret.key`, `python_keyring`, `data/`, `models/`, `uploads/` e volumes `postgres_data`, `evolution_instances`, `evolution_store`):
   ```bash
   ./util/deploy/migrar_para_producao.sh
   ```
3. **Deploy contínuo de atualizações de código** (preserva `.env`, `.secret.key`, banco e dados de produção; executa `--build` apenas quando `Dockerfile`, `pyproject.toml`, `uv.lock` ou `requirements.txt` mudam, usando `--no-build` + `restart` nos demais casos e como fallback seguro contra bloqueios TLS/proxy):
   ```bash
   ./00-iniciar.sh --deploy
   # ou
   ./00-iniciar.sh -dp
   ```
4. **Encaminhamento de Portas & Firewall no Windows (WSL2):** Utilize o script automatizado [`util/rede_firewall/configurar_portproxy_firewall.ps1`](../../util/rede_firewall/configurar_portproxy_firewall.ps1) (consulte [`util/rede_firewall/README.md`](../../util/rede_firewall/README.md)) para configurar as regras `netsh interface portproxy` e Windows Defender Firewall para as portas `2222`, `8501` e `8510`.

---

## ⚡ 5.1 Gestão de Dependências com `uv` (Build Rápido & Lockfile)

O [`Dockerfile`](../../Dockerfile) utiliza os binários estáticos do **`uv`** (escrito em Rust) para resolver e instalar as dependências travadas de [`pyproject.toml`](../../pyproject.toml) + [`uv.lock`](../../uv.lock) em `/opt/venv` com cache BuildKit (`--mount=type=cache,target=/root/.cache/uv`), mantendo `PATH="/opt/venv/bin:$PATH"` transparente para todos os comandos `python`, `streamlit`, `uvicorn` e `playwright`.

- **Compatibilidade com Inspeção SSL Corporativa (MPMS):** O container grava `/etc/uv/uv.toml` e configura `UV_SYSTEM_CERTS=true` + `UV_INSECURE_HOST` para os domínios PyPI e GitHub Releases (incluindo o modelo spaCy `pt_core_news_sm`).
- **Atualizando Dependências:**
  ```bash
  uv add <pacote>
  # Mantém o requirements.txt legado sincronizado (ex.: builds externos):
  uv export --frozen --no-dev --no-hashes --no-emit-project -o requirements.txt
  ```

---

## 🛠️ 6. Troubleshooting (WSL2 → WSL2 & Rede)

### 1. API REST (`8510`) retorna `Connection reset by peer` para clientes externos
- **Causa:** Por padrão, `BANCADA_API_BIND` no `.env` é `127.0.0.1` (loopback). Quando o tráfego chega de outra máquina via `netsh interface portproxy` do Windows para o IP interno do WSL2, o `wslrelay` derruba o encaminhamento para `127.0.0.1`.
- **Solução:**
  1. No `.env` da máquina de produção, defina `BANCADA_API_BIND="0.0.0.0"` (mantendo `127.0.0.1` como padrão seguro no `docker-compose.yml`) e recrie o container: `docker compose up -d api`.
  2. No PowerShell (Admin) do Windows de produção, execute [`util/rede_firewall/configurar_portproxy_firewall.ps1`](../../util/rede_firewall/configurar_portproxy_firewall.ps1) para atualizar o `portproxy` e a regra de Firewall para a porta `8510` apontando para o IP interno atual do WSL2 (`hostname -I`).

### 2. SSH (`2222`) ou portas `8501`/`8510` param de responder após reinício
- **Causa:** O serviço `ssh` no WSL2 não inicia automaticamente após reboot ou o IP interno do WSL2 mudou.
- **Solução:** No WSL2 de produção, rode `sudo service ssh start`, confira o IP com `hostname -I | awk '{print $1}'` e atualize o `portproxy` no PowerShell (Admin) para as portas `2222`, `8501` e `8510`.

### 3. Erro `x509: certificate signed by unknown authority` no `docker compose`
- **Causa:** O daemon Docker em um WSL2 recém-instalado ainda não confia no certificado raiz da inspeção SSL corporativa.
- **Solução:** Copie o certificado `.crt` da CA para `/usr/local/share/ca-certificates/`, execute `sudo update-ca-certificates` e reinicie o serviço com `sudo service docker restart`.

