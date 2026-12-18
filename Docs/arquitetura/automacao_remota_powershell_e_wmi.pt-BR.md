🌐 **Idioma / Language:** [English](automacao_remota_powershell_e_wmi.md) | **Português (PT-BR)**

# Automação Remota, PowerShell e Integração SCCM/WMI

> **Diretório:** [`src/scripts_powershell/`](../../src/scripts_powershell/) | [`src/protocol_handler/`](../../src/protocol_handler/)  
> **Interface Streamlit:** [`src/tabs/scripts_automacao.py`](../../src/tabs/scripts_automacao.py) | [`src/tabs/sccm.py`](../../src/tabs/sccm.py)  
> **Testes de Integridade:** [`tests/scripts/test_scripts.py`](../../tests/scripts/test_scripts.py)

<!-- doc-ref: src/services/sccm_service.py::execute_sccm_cim_query -->
<!-- doc-ref: src/services/sccm_service.py::sync_all_sccm -->
<!-- doc-ref: src/protocol_handler/bancada-launcher.ps1 -->
<!-- doc-ref: src/scripts_powershell/sccm_sync.ps1 -->

---

## 🎯 1. Visão Geral

O Sistema Bancada STI possui um ecossistema integrado para diagnósticos avançados, auditoria e manutenção de computadores corporativos do MPMS diretamente a partir do navegador web, combinando o protocolo personalizado do Windows `bancada://` com scripts PowerShell remotos.

---

## 🪟 2. Protocolo Personalizado (`bancada://`)

Para que o analista clique em um botão na interface do Streamlit e a estação abra uma janela nativa do PowerShell executando a tarefa selecionada:

1. O instalador [`src/protocol_handler/instalar_disparador_windows.cmd`](../../src/protocol_handler/instalar_disparador_windows.cmd) e o registro [`src/protocol_handler/instalar_protocolo_bancada.reg`](../../src/protocol_handler/instalar_protocolo_bancada.reg) registram a chave de registro do protocolo `bancada://` apontando para [`src/protocol_handler/bancada-launcher.ps1`](../../src/protocol_handler/bancada-launcher.ps1).
2. O launcher faz o parsing do URI (ex: `bancada://cmrc/HOSTNAME`, `bancada://rdp/HOSTNAME`, `bancada://explorer/HOSTNAME`, `bancada://ping/HOSTNAME`) e dispara a ferramenta nativa com validação estrita de argumentos.

---

## 📜 3. Scripts PowerShell Disponíveis

| Script | Função Principal |
| :--- | :--- |
| **[`analisador/Analisador.ps1`](../../src/scripts_powershell/analisador/Analisador.ps1)** | Coleta diagnóstico completo da estação de trabalho remota (hardware, SMART de discos, uso de CPU/RAM, portas abertas, processos travados) |
| **[`analisador/GeradorHtml.ps1`](../../src/scripts_powershell/analisador/GeradorHtml.ps1)** | Converte os logs e relatórios de auditoria coletados em um painel HTML interativo |
| **[`analisador/Mapeamentos.ps1`](../../src/scripts_powershell/analisador/Mapeamentos.ps1)** | Mapeia unidades de rede, impressoras e perfis instalados durante a auditoria |
| **[`manutencao/Manutencao.ps1`](../../src/scripts_powershell/manutencao/Manutencao.ps1)** | Limpeza remota de diretórios temporários (`%temp%`, `C:\Windows\Temp`), Prefetch, Lixeira e otimização de disco |
| **[`perfis/RemoverUsuarios.ps1`](../../src/scripts_powershell/perfis/RemoverUsuarios.ps1)** | Expurgo de perfis de usuários locais antigos ou órfãos em `C:\Users` para liberação de espaço em disco |
| **[`remover_ad_sccm/remover_computador_ad_sccm.ps1`](../../src/scripts_powershell/remover_ad_sccm/remover_computador_ad_sccm.ps1)** | Descomissionamento controlado de estações no Active Directory e SCCM/MECM |
| **[`sccm_sync.ps1`](../../src/scripts_powershell/sccm_sync.ps1)** | Consulta o banco de inventário do SCCM/MECM via WMI/CIM e sincroniza workstations ativas |

---

## ⚠️ 4. Requisito Obrigatório: Encoding UTF-8 com BOM (`utf-8-sig`)

O Windows PowerShell legado (versão 5.1 integrada ao Windows 10 e 11) interpreta arquivos `.ps1` salvos em UTF-8 puro (sem BOM) como código ANSI/Windows-1252. Isso causa quebra sistemática de acentos, mensagens de console corrompidas e erros sintáticos em caracteres especiais como `ã`, `é`, `ç`.

> [!IMPORTANT]
> **Regra Obrigatória:** Todo arquivo `.ps1` criado ou editado no repositório **DEVE ser salvo com UTF-8 com BOM** (`utf-8-sig`).
> A suíte de testes automatizados (`tests/scripts/test_scripts.py::test_powershell_scripts_have_utf8_bom`) valida estritamente a presença dos 3 bytes `\xef\xbb\xbf` no início de cada arquivo `.ps1`.

---

## 📡 5. Integração com SCCM / WMI

Para localização física hiperprecisa de chamados abertos:
- O sistema consulta o servidor SCCM (System Center Configuration Manager) via WMI/CIM (`src/services/sccm_service.py`).
- Cruza o nome da máquina ou login do usuário com a tabela de inventário (`sccm_cache_devices`, `sccm_cache_users`).
- Obtém o endereço IPv4 ativo e calcula a máscara CIDR para identificar a promotoria/sala física exata.

