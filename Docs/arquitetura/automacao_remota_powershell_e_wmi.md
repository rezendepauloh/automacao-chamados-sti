🌐 **Language / Idioma:** **English** | [Português (PT-BR)](automacao_remota_powershell_e_wmi.pt-BR.md)

# Remote Automation, PowerShell, and SCCM/WMI Integration

> **Directory:** [`src/scripts_powershell/`](../../src/scripts_powershell/) | [`src/protocol_handler/`](../../src/protocol_handler/)  
> **Streamlit Interface:** [`src/tabs/scripts_automacao.py`](../../src/tabs/scripts_automacao.py) | [`src/tabs/sccm.py`](../../src/tabs/sccm.py)  
> **Integrity Tests:** [`tests/scripts/test_scripts.py`](../../tests/scripts/test_scripts.py)

<!-- doc-ref: src/services/sccm_service.py::execute_sccm_cim_query -->
<!-- doc-ref: src/services/sccm_service.py::sync_all_sccm -->
<!-- doc-ref: src/protocol_handler/bancada-launcher.ps1 -->
<!-- doc-ref: src/scripts_powershell/sccm_sync.ps1 -->

---

## 🎯 1. Overview

The Bancada STI System features an integrated ecosystem for advanced diagnostics, auditing, and maintenance of corporate MPMS computers directly from the web browser, combining the custom Windows `bancada://` protocol with remote PowerShell scripts.

---

## 🪟 2. Custom Protocol (`bancada://`)

So that the analyst can click a button in the Streamlit interface and have the workstation open a native PowerShell window executing the selected task:

1. The installer [`src/protocol_handler/instalar_disparador_windows.cmd`](../../src/protocol_handler/instalar_disparador_windows.cmd) and registry file [`src/protocol_handler/instalar_protocolo_bancada.reg`](../../src/protocol_handler/instalar_protocolo_bancada.reg) register the `bancada://` protocol registry key pointing to [`src/protocol_handler/bancada-launcher.ps1`](../../src/protocol_handler/bancada-launcher.ps1).
2. The launcher parses the URI (e.g., `bancada://cmrc/HOSTNAME`, `bancada://rdp/HOSTNAME`, `bancada://explorer/HOSTNAME`, `bancada://ping/HOSTNAME`) and launches the native tool with strict argument validation.

---

## 📜 3. Available PowerShell Scripts

| Script | Main Function |
| :--- | :--- |
| **[`analisador/Analisador.ps1`](../../src/scripts_powershell/analisador/Analisador.ps1)** | Collects full diagnostics of the remote workstation (hardware, disk SMART, CPU/RAM usage, open ports, hung processes) |
| **[`analisador/GeradorHtml.ps1`](../../src/scripts_powershell/analisador/GeradorHtml.ps1)** | Converts collected audit logs and reports into an interactive HTML dashboard |
| **[`analisador/Mapeamentos.ps1`](../../src/scripts_powershell/analisador/Mapeamentos.ps1)** | Maps network drives, printers, and installed profiles during the audit |
| **[`manutencao/Manutencao.ps1`](../../src/scripts_powershell/manutencao/Manutencao.ps1)** | Remote cleanup of temporary directories (`%temp%`, `C:\Windows\Temp`), Prefetch, Recycle Bin, and disk optimization |
| **[`perfis/RemoverUsuarios.ps1`](../../src/scripts_powershell/perfis/RemoverUsuarios.ps1)** | Purges old or orphaned local user profiles in `C:\Users` to free up disk space |
| **[`remover_ad_sccm/remover_computador_ad_sccm.ps1`](../../src/scripts_powershell/remover_ad_sccm/remover_computador_ad_sccm.ps1)** | Controlled decommissioning of workstations in Active Directory and SCCM/MECM |
| **[`sccm_sync.ps1`](../../src/scripts_powershell/sccm_sync.ps1)** | Queries the SCCM/MECM inventory database via WMI/CIM and synchronizes active workstations |

---

## ⚠️ 4. Mandatory Requirement: UTF-8 with BOM Encoding (`utf-8-sig`)

Legacy Windows PowerShell (version 5.1 built into Windows 10 and 11) interprets `.ps1` files saved in plain UTF-8 (without BOM) as ANSI/Windows-1252 code. This causes systematic accent breakage, corrupted console messages, and syntax errors on special characters such as `ã`, `é`, `ç`.

> [!IMPORTANT]
> **Mandatory Rule:** Every `.ps1` file created or edited in the repository **MUST be saved with UTF-8 with BOM** (`utf-8-sig`).
> The automated test suite (`tests/scripts/test_scripts.py::test_powershell_scripts_have_utf8_bom`) strictly validates the presence of the 3 bytes `\xef\xbb\xbf` at the beginning of each `.ps1` file.

---

## 📡 5. SCCM / WMI Integration

For hyper-accurate physical location of open tickets:
- The system queries the SCCM (System Center Configuration Manager) server via WMI/CIM (`src/services/sccm_service.py`).
- Cross-references the machine name or user login with the inventory table (`sccm_cache_devices`, `sccm_cache_users`).
- Retrieves the active IPv4 address and calculates the CIDR mask to identify the exact prosecutor's office/physical room.
