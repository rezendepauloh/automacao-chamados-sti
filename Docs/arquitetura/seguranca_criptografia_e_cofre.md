🌐 **Language / Idioma:** **English** | [Português (PT-BR)](seguranca_criptografia_e_cofre.pt-BR.md)

# Security, Encryption, and Credentials Vault

> **Modules:** [`src/crypto_utils.py`](../../src/crypto_utils.py) | [`src/auth.py`](../../src/auth.py) | [`src/services/evolution_client.py`](../../src/services/evolution_client.py) | [`src/services/sccm_service.py`](../../src/services/sccm_service.py)  
> **Unit Tests:** [`tests/unit/test_crypto.py`](../../tests/unit/test_crypto.py) | [`tests/unit/test_security_hardening.py`](../../tests/unit/test_security_hardening.py) | [`tests/unit/test_auth.py`](../../tests/unit/test_auth.py)

<!-- doc-ref: src/crypto_utils.py::encrypt_value -->
<!-- doc-ref: src/crypto_utils.py::decrypt_value -->
<!-- doc-ref: src/crypto_utils.py::is_fernet_token -->
<!-- doc-ref: src/crypto_utils.py::mask_secret -->
<!-- doc-ref: src/auth.py::check_login_rate_limit -->
<!-- doc-ref: src/auth.py::create_auth_token -->
<!-- doc-ref: src/auth.py::decode_auth_token -->
<!-- doc-ref: src/auth.py::load_admin_users -->

---

## 🎯 1. Security and Hardening Principles (SecOps)

The Bancada STI System handles sensitive institutional credentials (network passwords, Active Directory LDAP access, OTRS, CitSmart, and database credentials).

To ensure strict compliance with information security policies:
1. **No plaintext passwords tracked by Git:** Secrets were purged from all PowerShell scripts (`bancada-launcher.ps1`, `sccm_sync.ps1`), compose files, and tests. `.gitignore` actively blocks `.env`, `.env.*`, `.secret.key`, `*.key`, `*.pem`, `cred_admin*.xml`, and `sccm_inventory.json`.
2. **Mandatory Fail-Closed Architecture:** Services, databases, and API clients NEVER start with default or omitted credentials. If `POSTGRES_PASSWORD`, `EVOLUTION_API_KEY`, `BANCADA_API_KEY`, or SCCM credentials are empty or missing, the operation is blocked immediately.
3. **Port and Service Isolation (127.0.0.1):** Infrastructure ports (PostgreSQL `5432`, Evolution API `8080`, and REST API `8510`) are strictly bound to `127.0.0.1` by default, preventing exposure on public or local network interfaces.
4. **Anti-Brute-Force Protection and Rate Limiting:** The login system (`src/auth.py`) and password vault (`src/tabs/senhas.py`) feature automatic temporary lockout after 5 consecutive failed attempts (5-minute cooldown).
5. **Strict Injection Mitigation:**
   - **Command Injection:** Hostnames and usernames undergo strict validation with a Whitelist Regex (`^[a-zA-Z0-9][a-zA-Z0-9.\-_]{0,252}$`). Credentials are never interpolated into command-line arguments; they are passed via secure environment variables (`env`).
   - **LDAP Injection:** Active Directory filters use `ldap3.utils.conv.escape_filter_chars` (RFC 4515).
   - **Path Traversal:** Path resolution blocks relative directories containing `..`.
6. **DoS and Zip-Bomb Protection:** Remote file and spreadsheet downloads (`src/scrapers/sharepoint_downloader.py`) enforce a strict 100 MB streaming limit, with PK (ZIP/OpenXML) signature validation and size headers.
7. **Filesystem Permissions (0600):** Secret files (`.env`, `.secret.key`, `cred_admin.xml`) have restricted `0600` (`-rw-------`) permissions automatically enforced at startup (`00-iniciar.sh`, `init.py`, and `src/config.py`).
8. **Streamlit WebUI Protections:** Forced activation of XSRF protection (`--server.enableXsrfProtection=true`), 50 MB upload limit, cookies with `SameSite=Lax` attribute, and telemetry disabled.

---

## 🔑 2. Master Key and Lifecycle (`.secret.key`)

The cryptographic key is generated and maintained in `.secret.key` at the project root:
- Format: Valid Base64 key for use with the `cryptography.fernet.Fernet` library.
- Permissions on Linux/WSL: Strictly protected with `chmod 600 .secret.key`.
- If the file does not exist at runtime, the system attempts to read the `BANCADA_FERNET_KEY` environment variable or automatically generates a new key.

---

## 🛡️ 3. Decryption with Graceful Fallback

The `decrypt_value()` function implements two-stage protection:

```mermaid
flowchart TD
    A["decrypt_value(value)"] --> B{"Is value empty?"}
    B -- Yes --> C["Returns ''"]
    B -- No --> D["Attempts decryption via Fernet"]
    D -- Success --> E["Returns plaintext password"]
    D -- Failure --> F{"Is it a Fernet token<br/>(gAAAAA... and len > 50)?"}
    F -- Yes --> G["Logs incompatible key WARNING<br/>Returns '' allowing fallback to keyring/env"]
    F -- No --> H["Assumes legacy plaintext<br/>Returns original value"]
```

### Why return an empty string on incompatible key failures?
In the Bancada ecosystem, credentials are resolved sequentially:
```python
PASSWORD = decrypt_value(db_val) or keyring.get_password("servico", USERNAME) or env_val
```
If `decrypt_value()` returned the encrypted token itself (a 100-character corrupted string) instead of failing gracefully, the `or` operator would assume the token is a valid password, breaking authentication in OTRS/CitSmart. By returning `""`, the system cleanly falls back to the Windows/Linux keyring or the local `.env` file.

---

## 👁️ 4. Visual Masking for Interfaces (`mask_secret`)

For safe display of secrets in Streamlit configuration tabs without exposing sensitive content:

```python
from src.crypto_utils import mask_secret

mascarado = mask_secret("MinhaSenhaForte2026", visible_chars=4)
# Output: "Minh••••••••2026"
```

Short strings (less than or equal to twice the number of visible characters) are completely masked with `•` to prevent length leakage.
