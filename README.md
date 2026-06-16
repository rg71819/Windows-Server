# AD Computer Inventory Script

A PowerShell script that pulls hardware and system information from all domain-joined computers in your Active Directory environment and exports everything into a single clean CSV file.

Built for IT admins who need a quick inventory without installing third-party tools or touching individual machines.

---

## What it collects

| Field | Source |
|-------|--------|
| Computer Name | Active Directory |
| Serial Number | BIOS |
| Make / Model | Win32_ComputerSystem |
| CPU | Win32_Processor |
| CPU Cores | Win32_Processor |
| RAM (GB) | Win32_ComputerSystem |
| HD Size (GB) | Win32_LogicalDisk |
| HD Free (GB) | Win32_LogicalDisk |
| Operating System | Active Directory |
| IP Address | Active Directory |
| MAC Address | Win32_NetworkAdapterConfiguration |
| Assigned User | Win32_ComputerSystem (logged in at scan time) |
| Description | Active Directory |
| Location | Active Directory |
| Enabled | Active Directory |
| Last Logon Date | Active Directory |
| System Type | Win32_ComputerSystem |
| Distinguished Name | Active Directory |

Output is a single dated CSV: `adnext_MM_DD_YYYY.csv`

---

## Requirements

- Windows PowerShell 5.1 (built into Windows 10/11 and Server 2016+)
- Must be run from a domain-joined machine
- Domain Admin account or an account with remote WMI access to target machines
- RSAT (Active Directory module, Group Policy Management Module) installed on the machine running the script

---

## Before you run

The script queries machines over WMI (port 135). By default Windows Firewall blocks this. You need to enable the WMI firewall rule on target machines — the easiest way is via GPO.

**GPO path:**
```
Computer Configuration
 Policies
   Windows Settings
     Security Settings
       Windows Defender Firewall with Advanced Security
         Inbound Rules → New Rule → Predefined
           → Windows Management Instrumentation (WMI)
           → Allow all three rules
           → Scope tab → Remote IP = your admin machine IP only
```

Scope it to your admin machine IP — don't leave WMI open to the whole network.

**Force the GPO to apply immediately:**
```powershell
Get-ADComputer -Filter * -SearchBase "OU=Classrooms,DC=school,DC=local" |
    ForEach-Object { Invoke-GPUpdate -Computer $_.Name -Force -AsJob }
```

---

## How to run

Since the script uses an execution policy bypass, run it like this:

```powershell
PowerShell -ExecutionPolicy Bypass -File "C:\path\to\script.ps1"
```

By default the output saves to `Documents\Inventory`. To change where it saves or which OU it scans, edit the last line of the script:

**Scan all computers in AD:**
```powershell
Gather-ComputerInfo -SaveDirectory "$env:USERPROFILE\Documents\Inventory"
```

**Scan a specific OU only:**
```powershell
Gather-ComputerInfo -SaveDirectory "$env:USERPROFILE\Documents\Inventory" -SearchBase "OU=Classrooms,DC=school,DC=local"
```

The `-SearchBase` parameter supports nested OUs — it scans the specified OU and everything inside it automatically.

---

## How it works

**Step 1 — AD query**
Pulls all computer accounts from AD (or just the specified OU) and saves them as the master list.

**Step 2 — Parallel scanning**
Queries up to 20 machines simultaneously using a RunspacePool. Each machine is checked on port 135 first — if it doesn't respond the machine is marked offline and skipped. This avoids the slowness of waiting for ping timeouts on machines that just block ICMP.

Each runspace collects all WMI data and returns it as an object rather than writing directly to shared files — this prevents race conditions when multiple machines finish at the same time.

**Step 3 — Merge and export**
Once all machines are done, results are written to CSV files in a single pass and then merged into one final output file. Intermediate files are deleted automatically — only the `adnext` file stays.

---
