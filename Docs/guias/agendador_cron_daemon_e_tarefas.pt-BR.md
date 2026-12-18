🌐 **Idioma / Language:** [English](agendador_cron_daemon_e_tarefas.md) | **Português (PT-BR)**

# Guia do Agendador de Tarefas em Segundo Plano (BancadaCronDaemon)

> **Módulo do Serviço:** [`src/services/cron_scheduler.py`](../../src/services/cron_scheduler.py)  
> **DAO:** [`src/database/cron_db.py`](../../src/database/cron_db.py)  
> **Interface de Controle:** [`src/tabs/configuracoes.py`](../../src/tabs/configuracoes.py)

<!-- doc-ref: src/services/cron_scheduler.py::BancadaCronDaemon -->
<!-- doc-ref: src/services/cron_scheduler.py::execute_task_by_id -->
<!-- doc-ref: src/services/cron_scheduler.py::get_cron_daemon -->
<!-- doc-ref: src/database/cron_db.py::DEFAULT_TASKS -->
<!-- doc-ref: src/database/cron_db.py::cleanup_interrupted_cron_tasks -->

---

## 🎯 1. O que é o BancadaCronDaemon?

O `BancadaCronDaemon` é uma thread em background executada continuamente dentro do contêiner Docker da aplicação (`bancada_streamlit_app`). Ele é responsável por disparar rotinas periódicas de manutenção, sincronização e inteligência sem travar a interface do usuário nem exigir intervenção manual.

---

## 📅 2. Tarefas Agendadas Padrão (18 Rotinas em `DEFAULT_TASKS`)

| ID da Tarefa | Categoria | Tipo / Intervalo Padrão | Descrição |
| :--- | :--- | :--- | :--- |
| **`whatsapp_d1`** | WhatsApp & Notificações | Horário fixo 12:00 (dias úteis) | Dispara alertas D-1 de plantões/viagens e portarias do dia via Evolution API (`src/syncs/sync_whatsapp_scheduler.py`) |
| **`sync_portarias`** | Diário Oficial | Horário fixo 12:00 (dias úteis) | Consulta API de Atos e Normas do MPMS (`src/syncs/sync_portarias.py`) |
| **`sync_plantoes_matutino`** | Planilhas | A cada 6 horas | Sincroniza escala do Plantão Matutino (DIT) do SharePoint e gera alertas (`src/syncs/sync_plantoes_alerts.py`) |
| **`sync_plantoes_semanal`** | Planilhas | A cada 6 horas | Raspa escala semanal do SIMP via Playwright e gera notificações |
| **`sync_fiscalizacao`** | Planilhas | A cada 12 horas | Sincroniza planilhas de fiscalização de contratos (`src/syncs/sync_fiscalizacao.py`) |
| **`sync_garantia`** | Planilhas | A cada 12 horas | Sincroniza planilha de controle de garantias (`src/syncs/sync_garantia.py`) |
| **`sync_viagens`** | Planilhas | A cada 4 horas | Baixa e atualiza a planilha de viagens técnicas (`src/syncs/sync_viagens.py`) |
| **`sync_ferias`** | Planilhas | A cada 4 horas | Sincroniza previsão de férias e licenças (`src/syncs/sync_ferias.py`) |
| **`sync_doacoes`** | Planilhas | A cada 7 dias | Sincronização incremental de doações, baixas e redistribuições (`src/syncs/sync_donations.py`) |
| **`sync_unidades`** | Telefonia & Unidades | A cada 7 dias | Varre comarcas e procuradorias no portal público do MPMS |
| **`sync_ramais`** | Telefonia & Unidades | A cada 7 dias | Extrai ramais dos PDFs oficiais da Intranet |
| **`sync_oxe`** | Telefonia & Unidades | A cada 7 dias | Coleta ramais, IPs e MACs da central Alcatel-Lucent OXE |
| **`sync_papercut`** | Hardware & Infraestrutura | A cada 7 dias | Exporta filas e MFDs do PaperCut MF |
| **`orquestrador_chamados`** | Chamados TI | A cada 30 minutos (dias úteis, inativo por padrão) | Executa `orquestrador.py` (OTRS + CitSmart + Pré-processamento + IA) |
| **`sync_calendario_ics`** | Calendário & Outlook | A cada 2 horas | Gera e publica `data/calendario.ics` RFC 5545 para assinatura no Outlook |
| **`sync_ad_catalog`** | Diretório & Identidades | A cada 6 horas | Sincroniza OUs, usuários, grupos e computadores do Active Directory (`src/syncs/sync_ad_catalog.py`) |
| **`sync_sccm`** | Hardware & Infraestrutura | A cada 12 horas | Atualiza inventário de estações, usuários e coleções do SCCM/MECM |
| **`retrain_ia_gridsearch`** | Inteligência Artificial | A cada 30 dias (02:00) | Recalibração profunda via `GridSearchCV` (`src/tag_classifier.py --tune`) |

---

## 🎛️ 3. Gerenciamento via Interface Gráfica e API REST

Na aba **⚙️ Configurações** do dashboard (ou via endpoints `/api/v1/cron` da API REST):
1. Acesse o sub-painel **Cron & Tarefas Agendadas**.
2. É possível:
   - Ativar ou desativar qualquer rotina com um clique (*toggle*).
   - Ajustar o intervalo de disparo (minutos, horas ou dias).
   - Visualizar o horário exato da última execução e da próxima execução programada.
   - Disparar uma tarefa manualmente de forma avulsa clicando em **Executar Agora**.

---

## 🔒 4. Arquitetura de Processo Único & Isolamento de Concorrência

Para garantir que tarefas em segundo plano executem de forma fluida, sem colisão e sem interferir umas nas outras:

1. **Lock Global de Daemon (`DAEMON_LOCK_FILE`):** O `BancadaCronDaemon` registra o PID do processo primário. Instâncias secundárias entram automaticamente em modo cliente (apenas leitura e disparos manuais sob demanda), prevenindo duplicação de loops de agendamento.
2. **Execução Concorrente em Threads Isoladas:** Cada tarefa disparada pelo cron é executada em sua própria thread assíncrona (`threading.Thread`). Uma rotina de longa duração (como a recalibração da IA ou raspagem do SIMP) **não bloqueia** o daemon de executar outras tarefas em seus horários programados.
3. **Locks Dedicados por Domínio (`.lock`):** Cada tarefa possui seu próprio arquivo de lock temporário (ex: `portarias_sync.lock`, `donations_sync.lock`, `garantia_sync.lock`, `plantoes_matutino_sync.lock`, `plantoes_semanal_sync.lock`). Dessa forma, tarefas distintas nunca bloqueiam umas às outras.
4. **Isolamento de Concorrência da Mesma Tarefa (`_executing_tasks`):** O daemon monitora o conjunto `_executing_tasks`. Se uma tarefa já estiver em andamento, o agendador não dispara uma segunda execução simultânea da mesma tarefa.
5. **Orquestrador de Chamados sem Auto-Bloqueio:** O orquestrador opera como subprocesso desacoplado. O despachante do cron verifica exclusivamente se há outro processo ativo (`check_process_running`) no arquivo de lock do SO (`automated_otrs_citsmart.lock`), impedindo falsos positivos de auto-bloqueio entre a thread do daemon e o processo executor.
6. **Proteção Contra Tarefas Interrompidas:** A limpeza de registros marcados como `'executando'` ocorre apenas no boot inicial (`cleanup_interrupted_cron_tasks`), recuperando graciosamente qualquer tarefa interrompida por desligamento do contêiner.

