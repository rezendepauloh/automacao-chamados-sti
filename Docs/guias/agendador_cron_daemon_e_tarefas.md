🌐 **Language / Idioma:** **English** | [Português (PT-BR)](agendador_cron_daemon_e_tarefas.pt-BR.md)

# Background Task Scheduler Guide (BancadaCronDaemon)

> **Service Module:** [`src/services/cron_scheduler.py`](../../src/services/cron_scheduler.py)  
> **DAO:** [`src/database/cron_db.py`](../../src/database/cron_db.py)  
> **Control Interface:** [`src/tabs/configuracoes.py`](../../src/tabs/configuracoes.py)

<!-- doc-ref: src/services/cron_scheduler.py::BancadaCronDaemon -->
<!-- doc-ref: src/services/cron_scheduler.py::execute_task_by_id -->
<!-- doc-ref: src/services/cron_scheduler.py::get_cron_daemon -->
<!-- doc-ref: src/database/cron_db.py::DEFAULT_TASKS -->
<!-- doc-ref: src/database/cron_db.py::cleanup_interrupted_cron_tasks -->

---

## 🎯 1. What is BancadaCronDaemon?

`BancadaCronDaemon` is a background thread running continuously inside the application's Docker container (`bancada_streamlit_app`). It is responsible for triggering periodic maintenance, synchronization, and intelligence routines without blocking the user interface or requiring manual intervention.

---

## 📅 2. Default Scheduled Tasks (18 Routines in `DEFAULT_TASKS`)

| Task ID | Category | Type / Default Interval | Description |
| :--- | :--- | :--- | :--- |
| **`whatsapp_d1`** | WhatsApp & Notifications | Fixed time 12:00 (business days) | Sends D-1 alerts for on-call shifts/trips and daily ordinances via Evolution API (`src/syncs/sync_whatsapp_scheduler.py`) |
| **`sync_portarias`** | Official Gazette | Fixed time 12:00 (business days) | Queries the MPMS Acts and Regulations API (`src/syncs/sync_portarias.py`) |
| **`sync_plantoes_matutino`** | Spreadsheets | Every 6 hours | Synchronizes the Morning On-Call (DIT) schedule from SharePoint and generates alerts (`src/syncs/sync_plantoes_alerts.py`) |
| **`sync_plantoes_semanal`** | Spreadsheets | Every 6 hours | Scrapes the weekly SIMP schedule via Playwright and generates notifications |
| **`sync_fiscalizacao`** | Spreadsheets | Every 12 hours | Synchronizes contract inspection spreadsheets (`src/syncs/sync_fiscalizacao.py`) |
| **`sync_garantia`** | Spreadsheets | Every 12 hours | Synchronizes the warranty control spreadsheet (`src/syncs/sync_garantia.py`) |
| **`sync_viagens`** | Spreadsheets | Every 4 hours | Downloads and updates the technical trips spreadsheet (`src/syncs/sync_viagens.py`) |
| **`sync_ferias`** | Spreadsheets | Every 4 hours | Synchronizes vacation and leave schedules (`src/syncs/sync_ferias.py`) |
| **`sync_doacoes`** | Spreadsheets | Every 7 days | Incremental synchronization of donations, write-offs, and redistributions (`src/syncs/sync_donations.py`) |
| **`sync_unidades`** | Telephony & Units | Every 7 days | Crawls judicial districts and prosecutor offices on the public MPMS portal |
| **`sync_ramais`** | Telephony & Units | Every 7 days | Extracts extensions from official Intranet PDFs |
| **`sync_oxe`** | Telephony & Units | Every 7 days | Collects extensions, IPs, and MACs from the Alcatel-Lucent OXE PBX |
| **`sync_papercut`** | Hardware & Infrastructure | Every 7 days | Exports queues and MFDs from PaperCut MF |
| **`orquestrador_chamados`** | IT Tickets | Every 30 minutes (business days, inactive by default) | Runs `orquestrador.py` (OTRS + CitSmart + Preprocessing + AI) |
| **`sync_calendario_ics`** | Calendar & Outlook | Every 2 hours | Generates and publishes RFC 5545 `data/calendario.ics` for Outlook subscription |
| **`sync_ad_catalog`** | Directory & Identities | Every 6 hours | Synchronizes OUs, users, groups, and computers from Active Directory (`src/syncs/sync_ad_catalog.py`) |
| **`sync_sccm`** | Hardware & Infrastructure | Every 12 hours | Updates workstation, user, and collection inventory from SCCM/MECM |
| **`retrain_ia_gridsearch`** | Artificial Intelligence | Every 30 days (02:00) | Deep recalibration via `GridSearchCV` (`src/tag_classifier.py --tune`) |

---

## 🎛️ 3. Management via Web Interface and REST API

In the **⚙️ Configurações** (Settings) tab of the dashboard (or via `/api/v1/cron` endpoints of the REST API):
1. Open the **Cron & Tarefas Agendadas** (Cron & Scheduled Tasks) sub-panel.
2. You can:
   - Enable or disable any routine with a single click (*toggle*).
   - Adjust the execution interval (minutes, hours, or days).
   - View the exact timestamp of the last execution and the next scheduled run.
   - Manually trigger an ad-hoc task execution by clicking **Executar Agora** (Run Now).

---

## 🔒 4. Single-Process Architecture & Concurrency Isolation

To ensure background tasks run smoothly without collisions or mutual interference:

1. **Global Daemon Lock (`DAEMON_LOCK_FILE`):** `BancadaCronDaemon` records the PID of the primary process. Secondary instances automatically enter client mode (read-only and on-demand manual triggers), preventing duplicate scheduling loops.
2. **Concurrent Execution in Isolated Threads:** Each task triggered by the cron runs in its own asynchronous thread (`threading.Thread`). A long-running routine (such as AI recalibration or SIMP scraping) **does not block** the daemon from running other tasks at their scheduled times.
3. **Domain-Dedicated Locks (`.lock`):** Each task has its own temporary lock file (e.g., `portarias_sync.lock`, `donations_sync.lock`, `garantia_sync.lock`, `plantoes_matutino_sync.lock`, `plantoes_semanal_sync.lock`). Thus, distinct tasks never block each other.
4. **Same-Task Concurrency Isolation (`_executing_tasks`):** The daemon tracks the `_executing_tasks` set. If a task is already running, the scheduler will not trigger a second concurrent execution of the same task.
5. **Ticket Orchestrator Without Self-Locking:** The orchestrator runs as a decoupled subprocess. The cron dispatcher exclusively checks whether another active process exists (`check_process_running`) in the OS lock file (`automated_otrs_citsmart.lock`), preventing self-locking false positives between the daemon thread and the executor process.
6. **Interrupted Task Protection:** Cleanup of records marked as `'executando'` happens only during initial boot (`cleanup_interrupted_cron_tasks`), gracefully recovering any task interrupted by a container shutdown.
