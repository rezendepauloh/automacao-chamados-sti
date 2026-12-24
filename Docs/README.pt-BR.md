🌐 **Idioma / Language:** [English](README.md) | **Português (PT-BR)**

# 📚 Documentação Técnica — Sistema Bancada STI

> **Central unificada de documentação de engenharia, arquitetura, manuais operacionais e guias práticos do sistema.**  
> Plataforma integrada de Esteira de Chamados, Triagem com IA, Gestão de Bancada & Patrimônio, Plantões Corporativos e Automação Remota para a **Tecnologia da Informação do Ministério Público do Estado de Mato Grosso do Sul (MPMS)**.

---

## 🗂️ Estrutura e Mapa de Navegação da Documentação

```text
Docs/
├── README.md                                            # Este índice central unificado
│
├── 🏛️ arquitetura/                                      # Decisões fundamentais de engenharia e modelagem
│   ├── dossie_arquitetura_sistema.md                    # Dossiê de contexto global do ecossistema Bancada STI
│   ├── modelagem_banco_de_dados_hibrido.md              # Camada DAO híbrida (PostgreSQL e SQLite), schemas e pools
│   ├── pipeline_ia_classificacao_tags.md                # spaCy batch, modelo campeão LinearSVC e rotina GridSearchCV
│   ├── seguranca_criptografia_e_cofre.md                # Criptografia simétrica Fernet, cofre e fallback gracioso
│   ├── automacao_remota_powershell_e_wmi.md             # Protocolo bancada://, scripts UTF-8 BOM e SCCM/WMI
│   ├── api_rest_integracao.md                           # API REST ASGI isolada (AmbientesHub / RedHat / OpenAPI)
│   └── enriquecimento_chamados_e_notificacoes.md        # Enriquecimento em cascata (AD/SCCM/DNS), serviços e syncs
│
├── 📖 guias/                                            # Manuais práticos de operação, instalação e utilitários
│   ├── instalacao_e_deploy_docker.md                    # Deploy Docker Compose, WSL->WSL e troubleshooting de rede
│   ├── esteira_chamados_e_scrapers.md                   # Orquestrador, OTRS Fast com retry, CitSmart e scrapers
│   ├── gestao_bancada_redistribuicao_termos.md          # Máquinas, doações incrementais, entregas DMP e HTML OTRS
│   ├── agendador_cron_daemon_e_tarefas.md               # BancadaCronDaemon, 18 tarefas padrão e locks por domínio
│   ├── central_telefonica_oxe_e_ramais.md               # Central Alcatel OXE, números disponíveis e ranges oficiais
│   ├── manuais_markdown_e_faqs.md                       # Manuais Markdown SharePoint, mídias e exportação HTML
│   ├── manutencao_e_limpeza_banco.md                    # Limpeza de chamados automáticos, tabelas de apoio e NaN
│   ├── migracao_dados_e_correcao_datas.md               # Migrações SQLite -> Postgres, datas ISO e unidades manuais
│   └── conversao_arquivos_e_validacao.md                # Conversor PDF->PNG, validador JSON FullCalendar e benchmarks
│
├── 🧪 testes/                                           # Suíte de testes automatizados e integridade
│   └── suite_de_testes_automatizados.md                 # Manual do runner run_all.py, portabilidade e Docs as Code
│
└── 🚨 issues/                                           # Registro de roadmap, pendências e melhorias
    ├── backlog_e_historico_de_issues.md                 # Histórico de entregas recentes e roadmap futuro
    └── historico_sprints_legadas.md                     # Registro detalhado das entregas das sprints anteriores (#1 a #12)
```

---

## 🚀 Acessos Rápidos Mais Utilizados

### 1. Operação Técnica Diária
- **Como executar a esteira de chamados e scrapers:** [Guia da Esteira de Chamados & Scrapers](guias/esteira_chamados_e_scrapers.pt-BR.md)
- **Como gerar relatórios, entregas DMP e termos para o OTRS:** [Guia de Gestão de Bancada & Redistribuição](guias/gestao_bancada_redistribuicao_termos.pt-BR.md)
- **Como configurar rotinas periódicas de background (18 tarefas):** [Guia do Cron Daemon](guias/agendador_cron_daemon_e_tarefas.pt-BR.md)
- **Como consultar ramais disponíveis e ranges oficiais na OXE:** [Guia da Central Telefônica OXE e Ramais](guias/central_telefonica_oxe_e_ramais.pt-BR.md)
- **Como gerenciar manuais Markdown e exportar HTML standalone:** [Guia de Manuais Markdown e FAQs](guias/manuais_markdown_e_faqs.pt-BR.md)
- **Como converter anexos PDF em PNG e validar JSONs:** [Guia de Utilitários e Conversão](guias/conversao_arquivos_e_validacao.pt-BR.md)

### 2. Engenharia e Arquitetura de Software
- **Visão macro e decisões técnicas do sistema:** [Dossiê Global de Arquitetura](arquitetura/dossie_arquitetura_sistema.pt-BR.md)
- **Como funciona a camada de banco híbrido (PostgreSQL/SQLite):** [Modelagem de Banco de Dados](arquitetura/modelagem_banco_de_dados_hibrido.pt-BR.md)
- **Como a IA pré-processa e classifica os chamados:** [Pipeline de Inteligência Artificial & TAGs](arquitetura/pipeline_ia_classificacao_tags.pt-BR.md)
- **Enriquecimento em cascata de chamados, serviços e workers:** [Enriquecimento de Chamados & Serviços Corporativos](arquitetura/enriquecimento_chamados_e_notificacoes.pt-BR.md)
- **Políticas de criptografia e fallback seguro de senhas:** [Segurança & Cofre de Credenciais](arquitetura/seguranca_criptografia_e_cofre.pt-BR.md)
- **Integração do protocolo remoto e scripts PowerShell:** [Automação Remota PowerShell & WMI](arquitetura/automacao_remota_powershell_e_wmi.pt-BR.md)
- **API REST de integração (AmbientesHub / RedHat):** [API REST de Integração](arquitetura/api_rest_integracao.pt-BR.md)
- **Estudo de migração para FastAPI + PWA Offline (Vanilla JS):** [Análise de Viabilidade e Plano de Migração](arquitetura/plano_migracao_fastapi_pwa.pt-BR.md)

### 3. Instalação, Infraestrutura & Qualidade
- **Como rodar a suíte de testes e a barreira Docs as Code:** [Manual de Testes Automatizados](testes/suite_de_testes_automatizados.pt-BR.md)
- **Como subir o ambiente completo via Docker Compose e fazer deploy WSL→WSL:** [Guia de Instalação e Deploy Docker](guias/instalacao_e_deploy_docker.pt-BR.md)
- **Como migrar a base SQLite para o PostgreSQL:** [Guia de Migração de Dados](guias/migracao_dados_e_correcao_datas.pt-BR.md)
- **Como realizar expurgo e limpeza de dados legados:** [Guia de Manutenção e Limpeza do Banco](guias/manutencao_e_limpeza_banco.pt-BR.md)
- **Acompanhamento do roadmap e entregas:** [Backlog e Histórico de Issues](issues/backlog_e_historico_de_issues.pt-BR.md)
- **Arquivo histórico de sprints anteriores (#1 a #12):** [Histórico de Sprints Legadas](issues/historico_sprints_legadas.pt-BR.md)

