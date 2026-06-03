# Get-VMRightsizing

A PowerShell script that connects to a **VMware vCenter Server** or one or more **standalone ESXi hosts**, collects historical performance statistics, identifies over- and under-provisioned virtual machines, and produces a self-contained **interactive HTML dashboard** and/or a multi-sheet **Excel workbook**.

---

## Features

- **Flexible targeting** — point at a full vCenter inventory or individual ESXi hosts
- **Historical analysis** — configurable look-back window (default 30 days) and stat interval
- **CPU right-sizing** — based on peak usage + 30 % headroom; flags contention via CPU Ready time
- **Memory right-sizing** — uses `mem.active` alongside `mem.usage`; automatically blocks downsizing when balloon driver or swap activity is detected (SQL/Oracle buffer pool awareness)
- **Storage analysis** — per-VM thin-provisioning waste, per-datastore capacity/free space
- **IP & hostname collection** — pulls all guest NIC IPs and the OS hostname from VMware Tools
- **Five-level sizing verdict** per VM with colour-coded badges
- **Eight diagnostic warning tags** per VM
- **Auto-generated filename** based on the target server name and timestamp
- **HTML output** — fully self-contained single file, no internet required at viewing time
- **Excel output** — multi-sheet workbook with conditional formatting and charts

---

## Requirements

| Requirement | Install command |
|---|---|
| PowerShell 7+ | [aka.ms/powershell](https://aka.ms/powershell) |
| VMware PowerCLI | `Install-Module VMware.PowerCLI` |
| ImportExcel *(Excel export only)* | `Install-Module ImportExcel` |
| libgdiplus *(Linux — enables AutoSize)* | `apt-get install -y libgdiplus libc6-dev` |

> **Note:** The script runs on Windows, macOS, and Linux. Excel export works on all platforms; column auto-sizing requires `libgdiplus` on Linux.

---

## Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| `-vCenter` | `string` | — | FQDN or IP of a vCenter Server. Mutually exclusive with `-ESXiHost`. |
| `-ESXiHost` | `string[]` | — | FQDN or IP of one or more standalone ESXi hosts. Mutually exclusive with `-vCenter`. |
| `-Credential` | `PSCredential` | *(prompted)* | Credentials for the connection. If omitted you are prompted at runtime. |
| `-DaysBack` | `int` | `30` | Number of days of historical stats to analyse (1–365). |
| `-IntervalMins` | `int` | `30` | Stat roll-up interval in minutes: `5`, `15`, `30`, or `60`. |
| `-OutputPath` | `string` | `.<target>_yyyyMMdd_HHmm` | Base path for output files without extension. If a directory path is given (trailing `/` or `\`) the auto-generated filename is appended inside it. |
| `-ExportFormat` | `string` | `Both` | `HTML`, `Excel`, or `Both`. |
| `-MaxChartVMs` | `int` | `30` | Maximum number of VMs shown per chart. Set to `0` for all VMs. |

---

## Usage

```powershell
# Connect to vCenter, export both HTML and Excel to current directory
.\Get-VMRightsizing.ps1 -vCenter vcenter.corp.local

# Specify credentials inline
.\Get-VMRightsizing.ps1 -vCenter vcenter.corp.local -Credential (Get-Credential)

# Standalone ESXi hosts, 14-day window, HTML only
.\Get-VMRightsizing.ps1 -ESXiHost 10.0.0.1, 10.0.0.2 -DaysBack 14 -ExportFormat HTML

# Output to a specific directory (filename auto-generated)
.\Get-VMRightsizing.ps1 -vCenter vcenter.corp.local -OutputPath /var/www/reports/

# Output to an explicit filename base
.\Get-VMRightsizing.ps1 -vCenter vcenter.corp.local -OutputPath C:\Reports\Q2-rightsizing

# Finer stat granularity, show all VMs in charts
.\Get-VMRightsizing.ps1 -vCenter vcenter.corp.local -IntervalMins 5 -MaxChartVMs 0
```

### Output filenames

If `-OutputPath` is not specified, or a directory is given, files are named automatically:

```
vcenter.corp.local_20250601_1430.html
vcenter.corp.local_20250601_1430.xlsx
```

---

## Sizing Logic

### CPU

Suggested vCPUs = `ceil( currentVCPUs × (peakCpuPct / 100) × 1.3 )` — peak usage plus 30 % headroom, minimum 1 vCPU.

### Memory

Suggested RAM = `max( floor_GB, round( currentRAM × (avgMemPct / 100) × 1.2 ) )` with a 20 % headroom buffer.

- Floor is **4 GB** for Windows guests and **2 GB** for Linux/other.
- If the balloon driver (`mem.vmmemctl`) or swap (`mem.swapped`) activity is detected, downsizing is **blocked** — the host is already reclaiming memory under pressure.
- High `mem.usage` combined with low `mem.active` is flagged as a possible database buffer pool; the note recommends using `mem.active` for sizing decisions.

### Sizing Verdicts

| Verdict | Condition |
|---|---|
| 🔴 `CRITICAL_OVERSIZE` | ≥ 4 wasted vCPUs **or** ≥ 32 GB wasted RAM |
| 🟠 `OVERSIZE` | ≥ 2 wasted vCPUs **or** ≥ 8 GB wasted RAM |
| 🟡 `SLIGHT_OVERSIZE` | ≥ 1 wasted vCPU **or** ≥ 2 GB wasted RAM |
| 🔵 `UNDERSIZE` | avg CPU > 80 % **or** avg MEM > 85 % |
| 🟢 `RIGHTSIZED` | none of the above |

### Warning Tags

| Tag | Trigger |
|---|---|
| `CPU_OVERSIZED` | avg CPU < 10 % and VM has > 1 vCPU |
| `RAM_OVERSIZED` | avg MEM < 30 % and avg active MEM < 20 % |
| `CPU_CONTENTION` | avg CPU Ready > 5 ms |
| `MEM_PRESSURE` | balloon driver or swap activity detected |
| `HAS_SNAPSHOTS` | one or more snapshots exist |
| `CPU_HOT` | avg CPU > 85 % |
| `MEM_HOT` | avg MEM > 85 % |
| `DISK_WASTE` | thin-provisioned waste > 50 GB |

---

## HTML Dashboard

The HTML file is **fully self-contained** — it embeds all data and the Chart.js library reference. It works offline once the page has loaded.

### Tabs

| Tab | Contents |
|---|---|
| **Overview** | Sizing verdict donut, warning tag frequency bar, top-N RAM waste bar |
| **CPU Analysis** | CPU Ready (contention), avg utilisation, wasted vCPU charts |
| **Memory Analysis** | RAM waste (pressure-aware colouring), mem.usage vs mem.active comparison, balloon/swap pressure chart |
| **Storage Analysis** | Datastore used vs free stacked bar, datastore fill-level donut (distinct per-DS colours, warning borders at ≥ 75 %/≥ 90 %), VM thin-waste bar, interactive datastore inventory table |
| **Full Table** | All VMs — sortable by any column, filterable by ESXi host and verdict, searchable by name; sticky VM name column; drag-to-scroll |

### Summary Cards

Five top-line cards show: **Total VMs**, **Critical Oversize count**, **Total Wasted RAM**, **Total Wasted vCPUs**, **Total Thin Disk Waste**.

---

## Excel Workbook

| Sheet | Contents |
|---|---|
| **VM Data** | All VMs with all metrics; Sizing_Verdict cells colour-coded; RAM_Waste_GB highlighted red/amber |
| **Summary** | VM counts and waste totals grouped by verdict + sizing distribution chart |
| **Datastores** | All datastores with capacity, usage, and fill %; high-fill cells highlighted; stacked bar chart |
| **Top RAM Waste** | Top 20 VMs by wasted RAM + bar chart |
| **Memory Pressure** | VMs with balloon/swap activity *(sheet omitted if none)* |
| **CPU Contention** | VMs with CPU Ready > 5 ms *(sheet omitted if none)* |

---

## Collected Metrics

| Metric | Source stat |
|---|---|
| CPU average / peak | `cpu.usage.average` |
| CPU Ready | `cpu.ready.summation` |
| Memory average / peak | `mem.usage.average` |
| Memory active | `mem.active.average` |
| Balloon driver | `mem.vmmemctl.average` |
| Swap | `mem.swapped.average` |
| Disk I/O | `disk.usage.average` |
| Network I/O | `net.usage.average` |
| VM uptime | `sys.uptime.latest` |
| IP addresses / hostname | VMware Tools guest NIC data |
| Datastore capacity | `Get-Datastore` |
| VM disk layout | vSphere hardware device config |

---

## Known Limitations

- **VMware Tools required** for IP/hostname collection. VMs without Tools will show empty IP fields.
- **Stats availability** depends on vCenter statistics level. Level 1 (default) covers most metrics; CPU Ready and memory detail metrics may require level 2 or higher.
- **Memory sizing accuracy** is reduced for VMs running databases (SQL Server, Oracle, PostgreSQL) that use large buffer pools — `mem.usage` will appear high even when the workload could tolerate less RAM. The script detects this pattern and adds a note.
- **Excel charts** require a compatible ImportExcel version. If `Add-ExcelChart` is unavailable the data sheets are still written correctly; only the charts are skipped.
- **Column AutoSize** in Excel on Linux requires `libgdiplus`. Without it, column widths use defaults but the file is otherwise fully functional.

---

## License

MIT — free to use, modify, and distribute. Attribution appreciated.
