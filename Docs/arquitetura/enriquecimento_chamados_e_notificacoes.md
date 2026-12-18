🌐 **Language / Idioma:** **English** | [Português (PT-BR)](enriquecimento_chamados_e_notificacoes.pt-BR.md)

# Ticket Enrichment, Corporate Services, and Notifications Architecture

> **Ticket Enrichment:** [`src/services/ticket_enrichment.py`](../../src/services/ticket_enrichment.py)  
> **Integration Services:** [`src/services/ad_ldap_service.py`](../../src/services/ad_ldap_service.py) | [`src/services/sccm_service.py`](../../src/services/sccm_service.py) | [`src/services/ics_export.py`](../../src/services/ics_export.py) | [`src/services/evolution_client.py`](../../src/services/evolution_client.py) | [`src/services/member_matcher.py`](../../src/services/member_matcher.py)  
> **Unit Tests:** [`tests/unit/test_ticket_enrichment.py`](../../tests/unit/test_ticket_enrichment.py) | [`tests/services/test_services.py`](../../tests/services/test_services.py) | [`tests/integration/test_integration.py`](../../tests/integration/test_integration.py)

<!-- doc-ref: src/services/ticket_enrichment.py::sanitize_network_value -->
<!-- doc-ref: src/services/ticket_enrichment.py::is_valid_ipv4 -->
<!-- doc-ref: src/services/ticket_enrichment.py::is_valid_hostname -->
<!-- doc-ref: src/services/ticket_enrichment.py::format_br_datetime -->
<!-- doc-ref: src/services/ticket_enrichment.py::resolve_user_sam_account_name -->
<!-- doc-ref: src/services/ticket_enrichment.py::resolve_ticket_device_and_user -->
<!-- doc-ref: src/services/ad_ldap_service.py::sync_active_directory_cache -->
<!-- doc-ref: src/services/sccm_service.py::sync_all_sccm -->
<!-- doc-ref: src/services/ics_export.py::generate_ics_calendar -->
<!-- doc-ref: src/services/evolution_client.py::send_whatsapp_text -->
<!-- doc-ref: src/services/member_matcher.py::resolve_bancada_member -->

---

## 🎯 1. Cascading Ticket Enrichment (`ticket_enrichment.py`)

To reduce triage time in the Tickets tab ([`src/tabs/chamados.py`](../../src/tabs/chamados.py)), the [`src/services/ticket_enrichment.py`](../../src/services/ticket_enrichment.py) service automatically resolves the requester's corporate identity and workstation through a resilient cascade with in-memory TTL caches:

```mermaid
flowchart TD
    A["Ticket (Title, Description, Comments, Client)"] --> B["resolve_user_sam_account_name()"]
    B --> B1["1. id_cliente / 2. ad_cache_users / 3. sccm_cache_users / 4. LDAP"]
    A --> C["resolve_ticket_device_and_user()"]
    C --> C1["1. Persisted columns (ip_origem / hostname)"]
    C1 --> C2["2. Regex mining in text and comments"]
    C2 --> C3["3. SCCM cache (user, host, IP, asset tag)"]
    C3 --> C4["4. AD computer cache + Ticket history"]
    C4 --> C5["5. Fast DNS/rDNS + on-demand SCCM query"]
    C5 --> D["Guaranteed fallback ('N/A' / '') + BR Dates (format_br_datetime)"]
```

### Sanitization and Validation Rules
- **`sanitize_network_value`**: discards invalid sentinels (`nan`, `none`, `timeout`, `acesso negado`, `não encontrado`, etc.).
- **`is_valid_ipv4`**: blocks wildcard/loopback addresses (`0.0.0.0`, `127.0.0.1`, `255.255.255.255`).
- **`is_valid_hostname`**: applies strict regex and an IT stop-word list (`computador`, `maquina`, `travando`, etc.).
- **`format_br_datetime`**: standardizes ISO/SQL/WMI timestamps to `dd/mm/yyyy hh:mm:ss`.

---

## 🌐 2. Corporate Support Services (`src/services/`)

| Module | Responsibility |
| :--- | :--- |
| [`ad_ldap_service.py`](../../src/services/ad_ldap_service.py) | Cross-platform LDAPv3 authentication (`ldap3`), RFC 4515 sanitization, and synchronization of OUs, users, groups, and computers (`sync_active_directory_cache`). |
| [`sccm_service.py`](../../src/services/sccm_service.py) | CIM/WMI queries to the SCCM/MECM server, `sccm_inventory.json` import, and synchronization of devices, users, and collections (`sync_all_sccm`). |
| [`ics_export.py`](../../src/services/ics_export.py) | Unified RFC 5545 calendar generation (`generate_ics_calendar`) and periodic publishing of `data/calendario.ics` (`update_published_ics_file`). |
| [`evolution_client.py`](../../src/services/evolution_client.py) | *Fail-closed* HTTP client for Evolution API for instance management, QR Code handling, and sending WhatsApp messages (`send_whatsapp_text`). |
| [`member_matcher.py`](../../src/services/member_matcher.py) | Deterministic and alias-based matching (`BANCADA_MEMBROS_JSON`) to identify technicians in ordinances, vacations, travel, and schedules (`resolve_bancada_member`). |
| [`faq_markdown.py`](../../src/services/faq_markdown.py) | Reading, deduplication, media resolution, and standalone HTML export of Markdown manuals (see [Markdown Manuals Guide](../guias/manuais_markdown_e_faqs.md)). |
| [`cron_scheduler.py`](../../src/services/cron_scheduler.py) | Background daemon `BancadaCronDaemon` (see [Cron Daemon Guide](../guias/agendador_cron_daemon_e_tarefas.md)). |

---

## 🔄 3. Synchronization Workers (`src/syncs/`)

The scripts in `src/syncs/` operate in a decoupled manner (triggered by `BancadaCronDaemon` or manually via the UI):
- `sync_master.py`: ticket consolidation and execution summary (`last_run_summary.json`).
- `sync_ad_catalog.py`: updates the Active Directory catalog in the database.
- `sync_donations.py`: incremental synchronization of machines for donation/write-off/redistribution.
- `sync_ferias.py` / `sync_viagens.py` / `sync_fiscalizacao.py` / `sync_garantia.py`: download via `sharepoint_downloader.py` and ingestion of corporate spreadsheets.
- `sync_portarias.py`: scans the MPMS Acts and Regulations API and detects team ordinances.
- `sync_plantoes_alerts.py`: generates internal notifications for morning and weekly on-call shifts.
- `sync_sharepoint_catalog.py`: mirrors SharePoint libraries of manuals, images, and videos.
- `sync_whatsapp_scheduler.py`: automatic D-1 dispatch at 12:00 PM on business days via Evolution API.

---

## 🧪 4. Automated Validation

```bash
docker exec bancada_streamlit_app python -m unittest tests/unit/test_ticket_enrichment.py
docker exec bancada_streamlit_app python -m unittest tests/services/test_services.py
```
