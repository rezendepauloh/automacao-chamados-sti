🌐 **Idioma / Language:** [English](enriquecimento_chamados_e_notificacoes.md) | **Português (PT-BR)**

# Arquitetura de Enriquecimento de Chamados, Serviços Corporativos e Notificações

> **Enriquecimento de Chamados:** [`src/services/ticket_enrichment.py`](../../src/services/ticket_enrichment.py)  
> **Serviços de Integração:** [`src/services/ad_ldap_service.py`](../../src/services/ad_ldap_service.py) | [`src/services/sccm_service.py`](../../src/services/sccm_service.py) | [`src/services/ics_export.py`](../../src/services/ics_export.py) | [`src/services/evolution_client.py`](../../src/services/evolution_client.py) | [`src/services/member_matcher.py`](../../src/services/member_matcher.py)  
> **Testes Unitários:** [`tests/unit/test_ticket_enrichment.py`](../../tests/unit/test_ticket_enrichment.py) | [`tests/services/test_services.py`](../../tests/services/test_services.py) | [`tests/integration/test_integration.py`](../../tests/integration/test_integration.py)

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

## 🎯 1. Enriquecimento em Cascata de Chamados (`ticket_enrichment.py`)

Para reduzir o tempo de triagem na aba de Chamados ([`src/tabs/chamados.py`](../../src/tabs/chamados.py)), o serviço [`src/services/ticket_enrichment.py`](../../src/services/ticket_enrichment.py) resolve automaticamente a identidade corporativa e a estação de trabalho do solicitante através de uma cascata resiliente com caches TTL em memória:

```mermaid
flowchart TD
    A["Chamado (Título, Descrição, Comentários, Cliente)"] --> B["resolve_user_sam_account_name()"]
    B --> B1["1. id_cliente / 2. ad_cache_users / 3. sccm_cache_users / 4. LDAP"]
    A --> C["resolve_ticket_device_and_user()"]
    C --> C1["1. Colunas persistidas (ip_origem / hostname)"]
    C1 --> C2["2. Mineração Regex no texto e comentários"]
    C2 --> C3["3. Cache SCCM (usuário, host, IP, patrimônio)"]
    C3 --> C4["4. Cache AD de computadores + Histórico de chamados"]
    C4 --> C5["5. DNS/rDNS rápido + consulta SCCM sob demanda"]
    C5 --> D["Fallback garantido ('N/A' / '') + Datas BR (format_br_datetime)"]
```

### Regras de Sanitização e Validação
- **`sanitize_network_value`**: descarta sentinelas inválidos (`nan`, `none`, `timeout`, `acesso negado`, `não encontrado`, etc.).
- **`is_valid_ipv4`**: bloqueia endereços coringa/loopback (`0.0.0.0`, `127.0.0.1`, `255.255.255.255`).
- **`is_valid_hostname`**: aplica regex estrita e lista de stop-words de TI (`computador`, `maquina`, `travando`, etc.).
- **`format_br_datetime`**: padroniza timestamps ISO/SQL/WMI para `dd/mm/aaaa hh:mm:ss`.

---

## 🌐 2. Serviços Corporativos de Suporte (`src/services/`)

| Módulo | Responsabilidade |
| :--- | :--- |
| [`ad_ldap_service.py`](../../src/services/ad_ldap_service.py) | Autenticação LDAPv3 (`ldap3`) multiplataforma, sanitização RFC 4515 e sincronização de OUs, usuários, grupos e computadores (`sync_active_directory_cache`). |
| [`sccm_service.py`](../../src/services/sccm_service.py) | Consultas CIM/WMI ao servidor SCCM/MECM, importação de `sccm_inventory.json` e sincronização de dispositivos, usuários e coleções (`sync_all_sccm`). |
| [`ics_export.py`](../../src/services/ics_export.py) | Geração do calendário unificado RFC 5545 (`generate_ics_calendar`) e publicação periódica de `data/calendario.ics` (`update_published_ics_file`). |
| [`evolution_client.py`](../../src/services/evolution_client.py) | Cliente HTTP *fail-closed* da Evolution API para gestão de instância, QR Code e envio de mensagens WhatsApp (`send_whatsapp_text`). |
| [`member_matcher.py`](../../src/services/member_matcher.py) | Correspondência determinística e por aliases (`BANCADA_MEMBROS_JSON`) para identificar técnicos em portarias, férias, viagens e escalas (`resolve_bancada_member`). |
| [`faq_markdown.py`](../../src/services/faq_markdown.py) | Leitura, deduplicação, resolução de mídias e exportação HTML standalone dos manuais Markdown (ver [Guia de Manuais Markdown](../guias/manuais_markdown_e_faqs.pt-BR.md)). |
| [`cron_scheduler.py`](../../src/services/cron_scheduler.py) | Daemon em segundo plano `BancadaCronDaemon` (ver [Guia do Cron Daemon](../guias/agendador_cron_daemon_e_tarefas.pt-BR.md)). |

---

## 🔄 3. Workers de Sincronização (`src/syncs/`)

Os scripts em `src/syncs/` operam de forma desacoplada (acionados pelo `BancadaCronDaemon` ou manualmente pela UI):
- `sync_master.py`: consolidação de chamados e resumo da execução (`last_run_summary.json`).
- `sync_ad_catalog.py`: atualização do catálogo Active Directory em banco.
- `sync_donations.py`: sincronização incremental de máquinas para doação/baixa/redistribuição.
- `sync_ferias.py` / `sync_viagens.py` / `sync_fiscalizacao.py` / `sync_garantia.py`: download via `sharepoint_downloader.py` e ingestão das planilhas corporativas.
- `sync_portarias.py`: varredura da API de Atos e Normas do MPMS e detecção de portarias da equipe.
- `sync_plantoes_alerts.py`: geração de notificações internas de plantões matutinos e semanais.
- `sync_sharepoint_catalog.py`: espelhamento de bibliotecas de manuais, imagens e vídeos do SharePoint.
- `sync_whatsapp_scheduler.py`: disparo automático D-1 às 12h em dias úteis via Evolution API.

---

## 🧪 4. Validação Automatizada

```bash
docker exec bancada_streamlit_app python -m unittest tests/unit/test_ticket_enrichment.py
docker exec bancada_streamlit_app python -m unittest tests/services/test_services.py
```
