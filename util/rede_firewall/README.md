🌐 **Language / Idioma:** **English** | [Português (PT-BR)](README.pt-BR.md)

# External Access and Firewall Configuration (WSL2 / Windows)

This document explains how to enable and persist external access to the Bancada System (Streamlit) on the MPMS local network (e.g., `http://mpe-80703:8501/` or `http://<WINDOWS_IP>:8501/`).

---

## 📌 Why is this configuration necessary?

In a WSL2 environment:
1. Docker and the application run inside an internal virtual machine with its own IP range (e.g., `172.21.x.x`).
2. Windows has its own IP on the corporate network (e.g., `10.111.144.90`).
3. Every time Windows restarts, **the internal WSL2 IP may change**.
4. For other machines on the network to access the application:
   - A **Windows Firewall Inbound rule** must allow port `8501`.
   - A port forwarding rule (**PortProxy**) must forward traffic from Windows port `8501` to port `8501` of the current WSL2 IP.

---

## 🚀 How to Apply / Persist Automatically

We created the [`configurar_portproxy_firewall.ps1`](configurar_portproxy_firewall.ps1) script in the `util/rede_firewall/` folder.

### Option 1: Run Manually After Restart (Admin PowerShell)
Open **PowerShell as Administrator** on Windows and run:
```powershell
powershell -ExecutionPolicy Bypass -File "\\wsl$\Ubuntu\home\<your_user>\PythonProjects\automated-OTRS-and-CitSmart\util\rede_firewall\configurar_portproxy_firewall.ps1"
```
*(or browse to the folder in Windows Explorer, right-click, and select `Run with PowerShell` in Admin mode).*

---

### Option 2: Persist Automatically on Boot / Logon (Task Scheduler)

So this rule never breaks again even if the machine restarts or the WSL IP changes, create a Windows Scheduled Task:

1. Open **PowerShell as Administrator** on Windows.
2. Run the command below once to register the scheduled task:

```powershell
$ScriptPath = "\\wsl$\Ubuntu\home\<your_user>\PythonProjects\automated-OTRS-and-CitSmart\util\rede_firewall\configurar_portproxy_firewall.ps1"
$Action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-ExecutionPolicy Bypass -WindowStyle Hidden -File `"$ScriptPath`""
$Trigger = New-ScheduledTaskTrigger -AtLogOn
$Principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest

Register-ScheduledTask -TaskName "WSL2_PortProxy_Bancada_8501" -Action $Action -Trigger $Trigger -Principal $Principal -Force
```

This way, whenever Windows starts or you log on, the script will detect the current dynamic WSL2 IP and update the PortProxy automatically.

---

## 🛠️ Manual Commands (Quick Reference)

If you prefer running manually in PowerShell (Admin):

### 1. Discover the current WSL IP:
```powershell
$wslIp = (wsl -d Ubuntu hostname -I).Trim().Split(" ")[0]
Write-Host "WSL IP: $wslIp"
```

### 2. Configure PortProxy:
```powershell
netsh interface portproxy delete v4tov4 listenport=8501 listenaddress=0.0.0.0
netsh interface portproxy add v4tov4 listenport=8501 listenaddress=0.0.0.0 connectport=8501 connectaddress=$wslIp
```

### 3. Create / Ensure the Firewall Rule:
```powershell
New-NetFirewallRule -DisplayName "Streamlit Bancada 8501" -Direction Inbound -LocalPort 8501 -Protocol TCP -Action Allow -Profile Domain,Private,Public -ErrorAction SilentlyContinue
```

### 4. Verify it is active:
```powershell
netsh interface portproxy show v4tov4
Get-NetFirewallRule -DisplayName "*8501*"
```
