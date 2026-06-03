<#
.SYNOPSIS
    VM Right-Sizing analysis tool for VMware vCenter or standalone ESXi hosts.

.DESCRIPTION
    Connects to a vCenter Server or one or more ESXi hosts, collects CPU/RAM/Disk/Storage
    performance statistics over a configurable look-back window, identifies over- and
    under-provisioned VMs, and exports results to an interactive HTML dashboard and/or
    a formatted Excel workbook with charts.

.PARAMETER vCenter
    FQDN or IP of a vCenter Server. Mutually exclusive with -ESXiHost.

.PARAMETER ESXiHost
    FQDN or IP of one or more standalone ESXi hosts. Mutually exclusive with -vCenter.

.PARAMETER Credential
    PSCredential used to connect. If omitted you will be prompted interactively.

.PARAMETER DaysBack
    Number of days of historical stats to analyse (default: 30).

.PARAMETER IntervalMins
    Stat roll-up interval in minutes: 5, 15, 30, or 60 (default: 30).

.PARAMETER OutputPath
    Base path/filename for output files, without extension.
    Default: .<target>_<yyyyMMdd_HHmm>  where <target> is the vCenter or ESXi hostname/IP.

.PARAMETER ExportFormat
    HTML, Excel, or Both (default: Both).

.PARAMETER MaxChartVMs
    Maximum VMs per chart (default: 30). Set 0 for all.

.EXAMPLE
    .\Get-VMRightsizing.ps1 -vCenter vcenter.corp.local -ExportFormat Both

.EXAMPLE
    .\Get-VMRightsizing.ps1 -ESXiHost 10.0.0.1,10.0.0.2 -DaysBack 14 -OutputPath C:\Reports\rs

.NOTES
    Prerequisites:
        Install-Module VMware.PowerCLI
        Install-Module ImportExcel   (Excel export only)
#>

[CmdletBinding(DefaultParameterSetName = 'vCenter')]
param(
    [Parameter(ParameterSetName = 'vCenter', Mandatory)]
    [string]$vCenter,

    [Parameter(ParameterSetName = 'ESXi', Mandatory)]
    [string[]]$ESXiHost,

    [Parameter()] [PSCredential]$Credential,
    [Parameter()] [ValidateRange(1,365)] [int]$DaysBack = 30,
    [Parameter()] [ValidateSet(5,15,30,60)] [int]$IntervalMins = 30,
    [Parameter()] [string]$OutputPath = '',
    [Parameter()] [ValidateSet('HTML','Excel','Both')] [string]$ExportFormat = 'Both',
    [Parameter()] [int]$MaxChartVMs = 30
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Continue'

# ── Resolve default OutputPath using target server name + datetime ─────────────
$targetName = if ($PSCmdlet.ParameterSetName -eq 'vCenter') {
    $vCenter -replace '[^a-zA-Z0-9._-]','_'
} else {
    ($ESXiHost[0]) -replace '[^a-zA-Z0-9._-]','_'
}
$defaultBaseName = "${targetName}_$(Get-Date -Format yyyyMMdd_HHmm)"

if (-not $OutputPath) {
    # No path given at all — use current directory
    $OutputPath = ".\$defaultBaseName"
} elseif ($OutputPath -match '[/\\]$') {
    # Path is a directory (trailing slash) — append the generated filename
    $OutputPath = (Join-Path $OutputPath $defaultBaseName)
}
# Otherwise the user gave an explicit file base path — use it as-is

# ── Helpers ───────────────────────────────────────────────────────────────────
function Write-Step { param($M) Write-Host "  -> $M" -ForegroundColor Cyan }
function Write-Ok   { param($M) Write-Host "  OK $M" -ForegroundColor Green }
function Write-Warn { param($M) Write-Host "  !! $M" -ForegroundColor Yellow }
function Write-Err  { param($M) Write-Host "  XX $M" -ForegroundColor Red }

function Ensure-Module {
    param([string]$Name,[switch]$Optional)
    if (-not (Get-Module -ListAvailable -Name $Name)) {
        if ($Optional) { Write-Warn "Module '$Name' not found -- skipping."; return $false }
        Write-Err "Missing module '$Name'. Run: Install-Module $Name"; exit 1
    }
    Import-Module $Name -Force -ErrorAction Stop; return $true
}
function Get-StatAvg {
    param($C)
    $v = @($C | Select-Object -ExpandProperty Value)
    if ($v.Count -eq 0) { return 0 }
    [math]::Round(($v | Measure-Object -Average).Average, 1)
}
function Get-StatMax {
    param($C)
    $v = @($C | Select-Object -ExpandProperty Value)
    if ($v.Count -eq 0) { return 0 }
    [math]::Round(($v | Measure-Object -Maximum).Maximum, 1)
}
function JS-Esc { param($s) (($s -eq $null) ? '' : [string]$s) -replace '\\','\\' -replace "'","\'" -replace "`r`n|`n|`r",' ' }

# ── Prerequisites ─────────────────────────────────────────────────────────────
Write-Host "`n============================================" -ForegroundColor Cyan
Write-Host "  VM Right-Sizing Analyzer" -ForegroundColor Cyan
Write-Host "============================================`n" -ForegroundColor Cyan

Ensure-Module 'VMware.PowerCLI' | Out-Null
$excelAvail = $false
if ($ExportFormat -in 'Excel','Both') {
    $excelAvail = Ensure-Module 'ImportExcel' -Optional
    if (-not $excelAvail -and $ExportFormat -eq 'Excel') { Write-Err "ImportExcel required. Aborting."; exit 1 }
}
Set-PowerCLIConfiguration -InvalidCertificateAction Ignore -Confirm:$false | Out-Null
Set-PowerCLIConfiguration -DefaultVIServerMode Multiple   -Confirm:$false | Out-Null
Set-PowerCLIConfiguration -ParticipateInCeip $false       -Confirm:$false | Out-Null

# ── Connect ───────────────────────────────────────────────────────────────────
$servers = if ($PSCmdlet.ParameterSetName -eq 'vCenter') { @($vCenter) } else { $ESXiHost }
$viConns = @()
foreach ($srv in $servers) {
    Write-Step "Connecting to $srv ..."
    try {
        $p = @{ Server=$srv; ErrorAction='Stop' }
        if ($Credential) { $p.Credential = $Credential }
        $c = Connect-VIServer @p
        $viConns += $c
        Write-Ok "Connected to $($c.Name) (v$($c.Version))"
    } catch { Write-Err "Failed: ${srv}: $_" }
}
if ($viConns.Count -eq 0) { Write-Err "No connections. Exiting."; exit 1 }

$isVcenter = $PSCmdlet.ParameterSetName -eq 'vCenter'

# ── Collect VM data ───────────────────────────────────────────────────────────
$report       = [System.Collections.Generic.List[PSCustomObject]]::new()
$dsReport     = [System.Collections.Generic.List[PSCustomObject]]::new()
$statEnd      = Get-Date
$statStart    = $statEnd.AddDays(-$DaysBack)
$statMetrics  = @(
    'cpu.usage.average','mem.usage.average','mem.active.average',
    'mem.vmmemctl.average','mem.swapped.average','cpu.ready.summation',
    'disk.usage.average','net.usage.average'
)

# ── Collect Datastore data first (once per connection) ────────────────────────
foreach ($conn in $viConns) {
    Write-Step "Collecting datastore info from $($conn.Name) ..."
    $datastores = Get-Datastore -Server $conn -ErrorAction SilentlyContinue
    foreach ($ds in $datastores) {
        $pct = if ($ds.CapacityGB -gt 0) { [math]::Round((($ds.CapacityGB - $ds.FreeSpaceGB) / $ds.CapacityGB) * 100, 1) } else { 0 }
        $dsReport.Add([PSCustomObject]@{
            DatastoreName   = $ds.Name
            Type            = $ds.Type
            Server          = $conn.Name
            Capacity_GB     = [math]::Round($ds.CapacityGB, 1)
            FreeSpace_GB    = [math]::Round($ds.FreeSpaceGB, 1)
            Used_GB         = [math]::Round($ds.CapacityGB - $ds.FreeSpaceGB, 1)
            UsedPct         = $pct
            State           = $ds.State
        })
    }
    Write-Ok "$($datastores.Count) datastore(s) found"
}

foreach ($conn in $viConns) {
    Write-Step "Enumerating powered-on VMs on $($conn.Name) ..."
    $vms = Get-VM -Server $conn | Where-Object { $_.PowerState -eq 'PoweredOn' }
    Write-Ok "$($vms.Count) powered-on VM(s) found"

    $idx = 0
    foreach ($vm in $vms) {
        $idx++
        Write-Progress -Activity "Analysing VMs on $($conn.Name)" `
                       -Status "$($vm.Name) ($idx / $($vms.Count))" `
                       -PercentComplete ([int]($idx / $vms.Count * 100))
        try {
            $stats = Get-Stat -Entity $vm -Stat $statMetrics `
                -Start $statStart -Finish $statEnd -IntervalMins $IntervalMins `
                -ErrorAction SilentlyContinue

            $cpuStats   = @($stats | Where-Object MetricId -eq 'cpu.usage.average')
            $memStats   = @($stats | Where-Object MetricId -eq 'mem.usage.average')
            $memActive  = @($stats | Where-Object MetricId -eq 'mem.active.average')
            $memBalloon = @($stats | Where-Object MetricId -eq 'mem.vmmemctl.average')
            $memSwapped = @($stats | Where-Object MetricId -eq 'mem.swapped.average')
            $readyStat  = @($stats | Where-Object MetricId -eq 'cpu.ready.summation')
            $diskStat   = @($stats | Where-Object MetricId -eq 'disk.usage.average')
            $netStat    = @($stats | Where-Object MetricId -eq 'net.usage.average')

            $cpuAvg   = Get-StatAvg $cpuStats
            $cpuMax   = Get-StatMax $cpuStats
            $memAvg   = Get-StatAvg $memStats
            $memMax   = Get-StatMax $memStats
            $cpuReady = Get-StatAvg $readyStat
            $diskAvg  = Get-StatAvg $diskStat
            $netAvg   = Get-StatAvg $netStat

            $ramKB           = $vm.MemoryGB * 1024 * 1024
            $memActiveAvgRaw = Get-StatAvg $memActive
            $memActiveMaxRaw = Get-StatMax $memActive
            $memActiveAvg    = if ($ramKB -gt 0 -and $memActive.Count -gt 0) { [math]::Round($memActiveAvgRaw / $ramKB * 100,1) } else { 0 }
            $memActiveMax    = if ($ramKB -gt 0 -and $memActive.Count -gt 0) { [math]::Round($memActiveMaxRaw / $ramKB * 100,1) } else { 0 }
            $memBalloonAvg   = [math]::Round((Get-StatAvg $memBalloon) / 1024, 1)
            $memSwappedAvg   = [math]::Round((Get-StatAvg $memSwapped) / 1024, 1)

            $snapshots  = (Get-Snapshot -VM $vm -ErrorAction SilentlyContinue | Measure-Object).Count
            $uptimeStat = Get-Stat -Entity $vm -Stat sys.uptime.latest -MaxSamples 1 -ErrorAction SilentlyContinue
            $uptimeDays = if ($uptimeStat) { [math]::Round(($uptimeStat | Select-Object -First 1).Value / 86400, 1) } else { 0 }

            # ── ESXi host running this VM (real host, not vCenter) ─────────────
            $vmHostObj   = Get-VMHost -VM $vm -ErrorAction SilentlyContinue | Select-Object -First 1
            $esxiHost    = if ($vmHostObj) { [string]$vmHostObj.Name } else { [string]$conn.Name }
            $clusterName = if ($vmHostObj) {
                try { $vmHostObj.Parent.Name } catch { 'N/A' }
            } else { 'N/A' }

            # ── IP addresses / hostname ────────────────────────────────────────
            # Collect all IPs from guest NICs; also grab the guest hostname
            $guestIPs = @()
            $guestHostname = ''
            try {
                $guestIPs      = @($vm.ExtensionData.Guest.Net | ForEach-Object { $_.IpAddress } | Where-Object { $_ -notmatch '^169\.' -and $_ -ne '' })
                $guestHostname = $vm.ExtensionData.Guest.HostName ?? ''
            } catch {}
            # Build combined field: hostname on first line, then one IP per line
            $ipLines = [System.Collections.Generic.List[string]]::new()
            if ($guestHostname -and $guestHostname -ne $vm.Name) { $ipLines.Add($guestHostname) }
            foreach ($ip in $guestIPs) { $ipLines.Add($ip) }
            $ipField = $ipLines -join "`n"   # newline-separated for HTML multiline; Excel wraps

            # ── Per-VM disk details for storage tab ───────────────────────────
            $vmDisks = [System.Collections.Generic.List[PSCustomObject]]::new()
            try {
                $vmView = $vm.ExtensionData
                foreach ($dev in $vmView.Config.Hardware.Device) {
                    if ($dev -isnot [VMware.Vim.VirtualDisk]) { continue }
                    $dsName = ''
                    $provGB = 0
                    $usedGB = 0
                    if ($dev.Backing -and $dev.Backing.FileName) {
                        # Extract datastore name from "[DatastoreName] path/file.vmdk"
                        if ($dev.Backing.FileName -match '^\[(.+?)\]') { $dsName = $Matches[1] }
                        $provGB = [math]::Round($dev.CapacityInKB / 1MB, 1)
                        # Committed (used) size if available
                        if ($dev.Backing.PSObject.Properties['DeltaDiskBackingInfo']) {
                            # linked clone - skip for now
                        }
                    }
                    $vmDisks.Add([PSCustomObject]@{
                        VMName      = $vm.Name
                        DiskLabel   = $dev.DeviceInfo.Label
                        Datastore   = $dsName
                        Prov_GB     = $provGB
                    })
                }
            } catch {}

            # ── Rightsizing logic ──────────────────────────────────────────────
            $neededCPU = if ($cpuMax -gt 0) { [math]::Max(1,[math]::Ceiling($vm.NumCpu*($cpuMax/100)*1.3)) } else { $vm.NumCpu }
            $isWin     = $vm.GuestId -match 'win'
            $ramFloor  = if ($isWin) { 4 } else { 2 }
            $neededRAM = if ($memBalloonAvg -gt 0 -or $memSwappedAvg -gt 0) { [math]::Ceiling($vm.MemoryGB) }
                         elseif ($memAvg -gt 0) { [math]::Max($ramFloor,[math]::Round($vm.MemoryGB*($memAvg/100)*1.2)) }
                         else { [math]::Ceiling($vm.MemoryGB) }

            $cpuWaste  = [math]::Max(0, $vm.NumCpu - $neededCPU)
            $ramWaste  = [math]::Max(0, [math]::Round($vm.MemoryGB - $neededRAM, 1))
            $diskWaste = [math]::Max(0, [math]::Round($vm.ProvisionedSpaceGB - $vm.UsedSpaceGB, 1))

            $sizingVerdict =
                if   ($cpuWaste -ge 4 -or $ramWaste -ge 32) { 'CRITICAL_OVERSIZE' }
                elseif ($cpuWaste -ge 2 -or $ramWaste -ge 8)  { 'OVERSIZE' }
                elseif ($cpuWaste -ge 1 -or $ramWaste -ge 2)  { 'SLIGHT_OVERSIZE' }
                elseif ($cpuAvg  -gt 80 -or $memAvg  -gt 85)  { 'UNDERSIZE' }
                else                                           { 'RIGHTSIZED' }

            $warning = [System.Collections.Generic.List[string]]::new()
            if ($cpuAvg   -lt 10  -and $vm.NumCpu -gt 1)        { $warning.Add('CPU_OVERSIZED') }
            if ($memAvg   -lt 30  -and $memActiveAvg -lt 20)     { $warning.Add('RAM_OVERSIZED') }
            if ($cpuReady -gt 5)                                  { $warning.Add('CPU_CONTENTION') }
            if ($memBalloonAvg -gt 0 -or $memSwappedAvg -gt 0)  { $warning.Add('MEM_PRESSURE') }
            if ($snapshots -gt 0)                                 { $warning.Add('HAS_SNAPSHOTS') }
            if ($cpuAvg   -gt 85)                                 { $warning.Add('CPU_HOT') }
            if ($memAvg   -gt 85)                                 { $warning.Add('MEM_HOT') }
            if ($diskWaste -gt 50)                                { $warning.Add('DISK_WASTE') }

            $notes = [System.Collections.Generic.List[string]]::new()
            if ($memBalloonAvg -gt 0 -or $memSwappedAvg -gt 0) { $notes.Add('Reduction blocked: memory pressure detected') }
            if ($memBalloonAvg -gt 0)                           { $notes.Add('Host reclaiming RAM via balloon driver') }
            if ($memAvg -gt 70 -and $memActiveAvg -lt 30)       { $notes.Add('Possible buffer pool (SQL/Oracle) - use mem.active for sizing') }
            if ($memSwappedAvg -gt 0)                           { $notes.Add('RAM spilling to disk - consider increasing RAM') }
            if ($cpuReady -gt 10)                               { $notes.Add('High CPU ready - host may be CPU saturated') }
            if ($snapshots -gt 3)                               { $notes.Add("$snapshots snapshots - performance and disk impact") }

            # Disk summary string for storage tab (pipe-separated datastore:GB pairs)
            $diskSummary = ($vmDisks | ForEach-Object { "$($_.Datastore):$($_.Prov_GB)GB" }) -join '|'

            $report.Add([PSCustomObject]@{
                VMName             = $vm.Name
                Description        = ($vm.Notes ?? '')
                ESXiHost           = $esxiHost
                Cluster            = $clusterName
                GuestOS            = $vm.GuestId
                ToolsStatus        = $vm.ExtensionData.Guest.ToolsStatus
                ToolsVersion       = $vm.ExtensionData.Guest.ToolsVersion
                IP_Hostname        = $ipField
                vCPU               = $vm.NumCpu
                RAM_GB             = [math]::Round($vm.MemoryGB, 1)
                Disk_Prov_GB       = [math]::Round($vm.ProvisionedSpaceGB, 1)
                Disk_Used_GB       = [math]::Round($vm.UsedSpaceGB, 1)
                Disk_Waste_GB      = $diskWaste
                Disk_Detail        = $diskSummary
                Snapshots          = $snapshots
                Uptime_Days        = $uptimeDays
                CPU_Avg_Pct        = $cpuAvg
                CPU_Max_Pct        = $cpuMax
                CPU_Ready_ms       = $cpuReady
                MEM_Avg_Pct        = $memAvg
                MEM_Max_Pct        = $memMax
                MEM_Active_Avg_Pct = $memActiveAvg
                MEM_Active_Max_Pct = $memActiveMax
                MEM_Balloon_Avg_MB = $memBalloonAvg
                MEM_Swapped_Avg_MB = $memSwappedAvg
                Disk_IO_Avg_KBps   = [math]::Round($diskAvg, 0)
                Net_IO_Avg_KBps    = [math]::Round($netAvg, 0)
                Suggested_vCPU     = $neededCPU
                Suggested_RAM      = $neededRAM
                CPU_Waste_vCPU     = $cpuWaste
                RAM_Waste_GB       = $ramWaste
                Sizing_Verdict     = $sizingVerdict
                Warning            = ($warning -join ', ')
                Notes              = ($notes -join '; ')
            })

        } catch { Write-Warn "Stats error for $($vm.Name): $_" }
    }
    Write-Progress -Activity "Analysing VMs" -Completed
}

foreach ($conn in $viConns) { Disconnect-VIServer -Server $conn -Confirm:$false -ErrorAction SilentlyContinue }

if ($report.Count -eq 0) { Write-Err "No data collected. Exiting."; exit 1 }
Write-Ok "$($report.Count) VMs analysed | $($dsReport.Count) datastores collected"

# ── Console summary ───────────────────────────────────────────────────────────
$totCPU      = ($report | Measure-Object CPU_Waste_vCPU -Sum).Sum
$totRAM      = ($report | Measure-Object RAM_Waste_GB   -Sum).Sum
$totDisk     = ($report | Measure-Object Disk_Waste_GB  -Sum).Sum
$critVMs     = @($report | Where-Object Sizing_Verdict -eq 'CRITICAL_OVERSIZE').Count
$pressureVMs = @($report | Where-Object { $_.Warning -match 'MEM_PRESSURE' }).Count

Write-Host "`n============================================" -ForegroundColor Cyan
Write-Host "  RESULTS SUMMARY" -ForegroundColor Cyan
Write-Host "============================================" -ForegroundColor Cyan
Write-Host "  Total VMs analysed  : $($report.Count)"
Write-Host "  Critical oversize   : $critVMs"    -ForegroundColor Red
Write-Host "  Memory pressure VMs : $pressureVMs" -ForegroundColor Yellow
Write-Host "  Wasted vCPUs        : $totCPU"     -ForegroundColor Yellow
Write-Host "  Wasted RAM          : $totRAM GB"  -ForegroundColor Yellow
Write-Host "  Wasted Disk (thin)  : $totDisk GB" -ForegroundColor Yellow
Write-Host ""

$report | Sort-Object RAM_Waste_GB -Descending |
    Format-Table VMName, ESXiHost, vCPU, RAM_GB, CPU_Avg_Pct, MEM_Avg_Pct, RAM_Waste_GB, Sizing_Verdict

# ═══════════════════════════════════════════════════════════════════════════════
#  HTML EXPORT
# ═══════════════════════════════════════════════════════════════════════════════
function Export-HTML {
    param([string]$Path,
          [System.Collections.Generic.List[PSCustomObject]]$Data,
          [System.Collections.Generic.List[PSCustomObject]]$DSData)

    $htmlPath = "$Path.html"

    # Build VM JS rows
    $jsRows = $Data | ForEach-Object {
        $ipEsc  = (JS-Esc $_.IP_Hostname) -replace "`n",'\\n'
        "{VMName:'$(JS-Esc $_.VMName)'," +
        "ESXiHost:'$(JS-Esc $_.ESXiHost)'," +
        "Cluster:'$(JS-Esc $_.Cluster)'," +
        "GuestOS:'$(JS-Esc $_.GuestOS)'," +
        "ToolsStatus:'$(JS-Esc $_.ToolsStatus)'," +
        "ToolsVersion:'$(JS-Esc $_.ToolsVersion)'," +
        "IP_Hostname:'$ipEsc'," +
        "Description:'$(JS-Esc $_.Description)'," +
        "vCPU:$($_.vCPU),RAM_GB:$($_.RAM_GB)," +
        "Disk_Prov_GB:$($_.Disk_Prov_GB),Disk_Used_GB:$($_.Disk_Used_GB),Disk_Waste_GB:$($_.Disk_Waste_GB)," +
        "Disk_Detail:'$(JS-Esc $_.Disk_Detail)'," +
        "Snapshots:$($_.Snapshots),Uptime_Days:$($_.Uptime_Days)," +
        "CPU_Avg_Pct:$($_.CPU_Avg_Pct),CPU_Max_Pct:$($_.CPU_Max_Pct),CPU_Ready_ms:$($_.CPU_Ready_ms)," +
        "MEM_Avg_Pct:$($_.MEM_Avg_Pct),MEM_Max_Pct:$($_.MEM_Max_Pct)," +
        "MEM_Active_Avg_Pct:$($_.MEM_Active_Avg_Pct),MEM_Active_Max_Pct:$($_.MEM_Active_Max_Pct)," +
        "MEM_Balloon_Avg_MB:$($_.MEM_Balloon_Avg_MB),MEM_Swapped_Avg_MB:$($_.MEM_Swapped_Avg_MB)," +
        "Disk_IO_Avg_KBps:$($_.Disk_IO_Avg_KBps),Net_IO_Avg_KBps:$($_.Net_IO_Avg_KBps)," +
        "Suggested_vCPU:$($_.Suggested_vCPU),Suggested_RAM:$($_.Suggested_RAM)," +
        "CPU_Waste_vCPU:$($_.CPU_Waste_vCPU),RAM_Waste_GB:$($_.RAM_Waste_GB)," +
        "Sizing_Verdict:'$($_.Sizing_Verdict)',Warning:'$(JS-Esc $_.Warning)',Notes:'$(JS-Esc $_.Notes)'}"
    }

    # Build datastore JS rows
    $dsRows = $DSData | ForEach-Object {
        "{Name:'$(JS-Esc $_.DatastoreName)'," +
        "Type:'$(JS-Esc $_.Type)'," +
        "Server:'$(JS-Esc $_.Server)'," +
        "Capacity_GB:$($_.Capacity_GB),FreeSpace_GB:$($_.FreeSpace_GB)," +
        "Used_GB:$($_.Used_GB),UsedPct:$($_.UsedPct)," +
        "State:'$(JS-Esc $_.State)'}"
    }

    $jsData   = "const DATA = [$($jsRows -join ',')];`nconst DS_DATA = [$($dsRows -join ',')];"
    $genDate  = Get-Date -Format 'yyyy-MM-dd HH:mm'
    $maxChart = if ($MaxChartVMs -le 0) { $Data.Count } else { $MaxChartVMs }
    $vmCount  = $Data.Count

    $html = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>VM Right-Sizing Dashboard</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.7/dist/chart.umd.min.js"></script>
<style>
  :root{
    --bg:#111118;--surface:#1b1b24;--surface2:#23232e;--border:#2e2e3a;
    --text:#dcdce4;--muted:#7a7a8c;--accent:#6c8cff;
    --red:#e05555;--amber:#d4a035;--green:#3dba78;--blue:#4a90d9;--purple:#a855f7;
    --red-bg:rgba(224,85,85,.08);--amber-bg:rgba(212,160,53,.08);
  }
  @media(prefers-color-scheme:light){:root{
    --bg:#f4f4f8;--surface:#fff;--surface2:#f0f0f5;--border:#e0e0e8;
    --text:#1a1a2e;--muted:#6e6e82;--accent:#4a6cf7;
    --red:#d04040;--amber:#b8880a;--green:#1a9a5a;--blue:#3070c0;--purple:#7c3aed;
    --red-bg:rgba(208,64,64,.07);--amber-bg:rgba(184,136,10,.07);
  }}
  *{margin:0;padding:0;box-sizing:border-box}
  body{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',system-ui,sans-serif;background:var(--bg);color:var(--text);line-height:1.5}
  #app{padding:24px 28px 48px}
  .header{display:flex;align-items:baseline;justify-content:space-between;margin-bottom:24px;flex-wrap:wrap;gap:8px}
  .header h1{font-size:1.25rem;font-weight:700}
  .header .meta{font-size:.78rem;color:var(--muted)}
  .cards{display:grid;grid-template-columns:repeat(5,1fr);gap:14px;margin-bottom:28px}
  .card{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:18px 20px}
  .card .label{font-size:.72rem;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);margin-bottom:4px}
  .card .val{font-size:1.7rem;font-weight:700}
  .val.red{color:var(--red)}.val.amber{color:var(--amber)}.val.blue{color:var(--accent)}.val.green{color:var(--green)}
  .tabs{display:flex;border-bottom:1px solid var(--border);margin-bottom:24px;flex-wrap:wrap}
  .tab{padding:10px 18px;font-size:.85rem;font-weight:500;color:var(--muted);cursor:pointer;border-bottom:2px solid transparent;transition:color .15s,border-color .15s;user-select:none}
  .tab:hover{color:var(--text)}.tab.active{color:var(--accent);border-bottom-color:var(--accent)}
  .panel{display:none}.panel.active{display:block}
  .chart-wrap{background:var(--surface);border:1px solid var(--border);border-radius:10px;padding:24px;margin-bottom:20px;position:relative}
  .chart-title{font-size:.85rem;font-weight:600;margin-bottom:16px;color:var(--muted);text-transform:uppercase;letter-spacing:.05em}
  .charts-grid{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-bottom:20px}
  .chart-box{position:relative}
  .table-controls{display:flex;gap:12px;margin-bottom:14px;flex-wrap:wrap;align-items:flex-end}
  .table-controls select,.table-controls input{background:var(--surface);border:1px solid var(--border);color:var(--text);padding:7px 12px;border-radius:6px;font-size:.82rem;outline:none}
  .table-controls select:focus,.table-controls input:focus{border-color:var(--accent)}
  .table-controls label{font-size:.75rem;color:var(--muted);display:block;margin-bottom:3px}
  .table-wrap{background:var(--surface);border:1px solid var(--border);border-radius:10px;overflow:auto;cursor:grab;max-height:70vh}
  .table-wrap.grabbing{cursor:grabbing;user-select:none}
  table{width:100%;border-collapse:collapse;font-size:.8rem}
  th{text-align:left;padding:11px 12px;border-bottom:1px solid var(--border);font-size:.7rem;font-weight:600;text-transform:uppercase;letter-spacing:.04em;color:var(--muted);cursor:pointer;user-select:none;white-space:nowrap;position:sticky;top:0;background:var(--surface);z-index:3}
  th:hover{color:var(--text)}.arr{opacity:.3;margin-left:3px}th.sorted .arr{opacity:1;color:var(--accent)}
  td{padding:9px 12px;border-bottom:1px solid var(--border);white-space:nowrap;vertical-align:top}
  td.sc0{position:sticky;left:0;z-index:2;background:var(--surface)}
  td.sc1{position:sticky;left:var(--col0w,150px);z-index:2;background:var(--surface);border-right:2px solid var(--border);max-width:200px;overflow:hidden;text-overflow:ellipsis}
  th.sc0{left:0;z-index:4}th.sc1{left:var(--col0w,150px);z-index:4;border-right:2px solid var(--border)}
  tr.row-crit td.sc0,tr.row-crit td.sc1{background:color-mix(in srgb,var(--surface) 90%,var(--red))}
  tr.row-warn td.sc0,tr.row-warn td.sc1{background:color-mix(in srgb,var(--surface) 92%,var(--amber))}
  tr.row-crit{background:var(--red-bg)}tr.row-warn{background:var(--amber-bg)}
  .badge{display:inline-block;padding:2px 7px;border-radius:4px;font-size:.68rem;font-weight:600;margin:1px}
  .b-crit{background:rgba(224,85,85,.15);color:var(--red)}
  .b-over{background:rgba(212,160,53,.15);color:var(--amber)}
  .b-ok{background:rgba(61,186,120,.15);color:var(--green)}
  .b-pres{background:rgba(251,146,60,.15);color:#fb923c}
  .b-cont{background:rgba(168,85,247,.15);color:var(--purple)}
  .b-cpu{background:rgba(96,165,250,.15);color:#60a5fa}
  .b-snap{background:rgba(100,100,200,.15);color:#8888ff}
  .b-hot{background:rgba(255,80,80,.2);color:#ff6060}
  td.tip{position:relative;cursor:help}
  td.tip:hover::after{content:attr(data-tip);position:absolute;bottom:105%;left:50%;transform:translateX(-50%);background:var(--surface2);border:1px solid var(--border);color:var(--text);padding:6px 10px;border-radius:6px;font-size:.72rem;white-space:normal;width:240px;z-index:10;pointer-events:none}
  .notes-cell{white-space:normal;max-width:260px;font-size:.74rem;color:var(--amber)}
  /* multiline IP field */
  .ip-cell{white-space:pre-line;font-size:.74rem;line-height:1.5;font-family:monospace;color:var(--text)}
  .verdict-CRITICAL_OVERSIZE{color:var(--red);font-weight:700}
  .verdict-OVERSIZE{color:var(--amber);font-weight:600}
  .verdict-SLIGHT_OVERSIZE{color:#f59e0b}
  .verdict-UNDERSIZE{color:#f87171;font-weight:600}
  .verdict-RIGHTSIZED{color:var(--green)}
  /* datastore usage bar */
  .ds-bar-wrap{width:120px;height:10px;background:var(--surface2);border-radius:5px;display:inline-block;vertical-align:middle;margin-right:6px}
  .ds-bar{height:10px;border-radius:5px;transition:width .3s}
  @media(max-width:900px){.cards{grid-template-columns:repeat(2,1fr)}.charts-grid{grid-template-columns:1fr}}
  @media(max-width:500px){.cards{grid-template-columns:1fr}#app{padding:16px}}
</style>
</head>
<body>
<div id="app">
  <div class="header">
    <h1>VM Right-Sizing Dashboard</h1>
    <span class="meta">Generated %%GENDATE%% &nbsp;&middot;&nbsp; %%DAYSBACK%%-day look-back &nbsp;&middot;&nbsp; %%VMCOUNT%% VMs</span>
  </div>
  <div class="cards" id="cards"></div>
  <div class="tabs">
    <div class="tab active" data-tab="overview">Overview</div>
    <div class="tab" data-tab="cpu">CPU Analysis</div>
    <div class="tab" data-tab="mem">Memory Analysis</div>
    <div class="tab" data-tab="storage">Storage Analysis</div>
    <div class="tab" data-tab="table">Full Table</div>
  </div>
  <div class="panel active" id="panel-overview"></div>
  <div class="panel" id="panel-cpu"></div>
  <div class="panel" id="panel-mem"></div>
  <div class="panel" id="panel-storage"></div>
  <div class="panel" id="panel-table">
    <div class="table-controls" id="tcontrols"></div>
    <div class="table-wrap" id="twrap">
      <table><thead><tr id="thead"></tr></thead><tbody id="tbody"></tbody></table>
    </div>
  </div>
</div>
<script>
%%JSDATA%%
const MAX_CHART=%%MAXCHART%%;
let sortKey='RAM_Waste_GB',sortAsc=false,fHost='',fVerdict='';
const charts={};

function isDark(){return window.matchMedia('(prefers-color-scheme:dark)').matches}
function cGrid(){return isDark()?'rgba(255,255,255,.06)':'rgba(0,0,0,.06)'}
function cText(){return isDark()?'#7a7a8c':'#6e6e82'}

function renderCards(){
  var n=DATA.length,ramW=DATA.reduce(function(s,r){return s+r.RAM_Waste_GB},0),
      cpuW=DATA.reduce(function(s,r){return s+r.CPU_Waste_vCPU},0),
      diskW=DATA.reduce(function(s,r){return s+r.Disk_Waste_GB},0),
      crit=DATA.filter(function(r){return r.Sizing_Verdict==='CRITICAL_OVERSIZE'}).length;
  document.getElementById('cards').innerHTML=
    '<div class="card"><div class="label">Total VMs</div><div class="val blue">'+n+'</div></div>'+
    '<div class="card"><div class="label">Critical Oversize</div><div class="val red">'+crit+'</div></div>'+
    '<div class="card"><div class="label">Wasted RAM</div><div class="val red">'+ramW.toFixed(1)+' GB</div></div>'+
    '<div class="card"><div class="label">Wasted vCPUs</div><div class="val amber">'+cpuW+'</div></div>'+
    '<div class="card"><div class="label">Thin Disk Waste</div><div class="val amber">'+diskW.toFixed(1)+' GB</div></div>';
}

// ── Generic chart helpers ──────────────────────────────────────────────────
function hBar(id,labels,datasets,xLabel,opts){
  opts=opts||{};
  var c=document.getElementById(id); if(!c)return;
  if(charts[id])charts[id].destroy();
  c.parentElement.style.height=Math.max(280,labels.length*24+80)+'px';
  charts[id]=new Chart(c,{type:'bar',data:{labels:labels,datasets:datasets},options:{
    indexAxis:'y',responsive:true,maintainAspectRatio:false,
    plugins:{legend:{display:opts.legend||false},tooltip:opts.tooltip||{}},
    scales:{
      x:{grid:{color:cGrid()},ticks:{color:cText()},title:{display:!!xLabel,text:xLabel,color:cText()}},
      y:{grid:{display:false},ticks:{color:cText(),font:{size:10}}}
    }
  }});
}

function donut(id,labels,values,colors){
  var c=document.getElementById(id); if(!c)return;
  if(charts[id])charts[id].destroy();
  charts[id]=new Chart(c,{type:'doughnut',
    data:{labels:labels,datasets:[{data:values,backgroundColor:colors,borderWidth:2,borderColor:'transparent'}]},
    options:{responsive:true,maintainAspectRatio:false,
      layout:{padding:10},
      plugins:{legend:{position:'right',labels:{color:cText(),font:{size:11},padding:10,boxWidth:14}}}}
  });
}

function vBar(id,labels,datasets,yLabel,opts){
  opts=opts||{};
  var c=document.getElementById(id); if(!c)return;
  if(charts[id])charts[id].destroy();
  charts[id]=new Chart(c,{type:'bar',data:{labels:labels,datasets:datasets},options:{
    responsive:true,maintainAspectRatio:false,
    plugins:{legend:{display:opts.legend||false},tooltip:opts.tooltip||{}},
    scales:{
      y:{grid:{color:cGrid()},ticks:{color:cText()},title:{display:!!yLabel,text:yLabel,color:cText()},stacked:opts.stacked||false},
      x:{grid:{display:false},ticks:{color:cText(),font:{size:10},maxRotation:45},stacked:opts.stacked||false}
    }
  }});
}

function vcol(v,hi,mid,a,b,c){return v>=hi?a:v>=mid?b:c}

// ── Overview ───────────────────────────────────────────────────────────────
function renderOverview(){
  var el=document.getElementById('panel-overview');
  el.innerHTML=
    '<div class="charts-grid">'+
      '<div class="chart-wrap"><div class="chart-title">Sizing Verdict Distribution</div>'+
        '<div class="chart-box" style="height:260px"><canvas id="c-verdict"></canvas></div></div>'+
      '<div class="chart-wrap"><div class="chart-title">Warning Tag Frequency</div>'+
        '<div class="chart-box" style="height:260px"><canvas id="c-warns"></canvas></div></div>'+
    '</div>'+
    '<div class="chart-wrap"><div class="chart-title">Top '+MAX_CHART+' VMs &mdash; RAM Waste (GB)</div>'+
      '<div class="chart-box"><canvas id="c-ramtop"></canvas></div></div>';

  var vrd=['CRITICAL_OVERSIZE','OVERSIZE','SLIGHT_OVERSIZE','RIGHTSIZED','UNDERSIZE'],
      vc=['#e05555','#d4a035','#f59e0b','#3dba78','#f87171'],
      vn=vrd.map(function(v){return DATA.filter(function(r){return r.Sizing_Verdict===v}).length});
  donut('c-verdict',vrd,vn,vc);

  var tc={};
  DATA.forEach(function(r){(r.Warning||'').split(',').map(function(w){return w.trim()}).filter(Boolean).forEach(function(w){tc[w]=(tc[w]||0)+1})});
  var tags=Object.entries(tc).sort(function(a,b){return b[1]-a[1]});
  hBar('c-warns',tags.map(function(t){return t[0]}),[{data:tags.map(function(t){return t[1]}),backgroundColor:'#6c8cff',borderRadius:3,barThickness:18}],'Count');

  var top=[].concat(DATA).sort(function(a,b){return b.RAM_Waste_GB-a.RAM_Waste_GB}).slice(0,MAX_CHART);
  hBar('c-ramtop',top.map(function(r){return r.VMName}),[{
    data:top.map(function(r){return r.RAM_Waste_GB}),
    backgroundColor:top.map(function(r){return vcol(r.RAM_Waste_GB,20,5,'#e05555','#d4a035','#4a90d9')}),
    borderRadius:3,barThickness:16
  }],'Wasted RAM (GB)',{tooltip:{callbacks:{label:function(c){return c.raw.toFixed(1)+' GB'}}}});
}

// ── CPU ────────────────────────────────────────────────────────────────────
function renderCPU(){
  document.getElementById('panel-cpu').innerHTML=
    '<div class="chart-wrap"><div class="chart-title">Top '+MAX_CHART+' VMs &mdash; CPU Ready (ms)</div>'+
      '<div class="chart-box"><canvas id="c-ready"></canvas></div></div>'+
    '<div class="charts-grid" style="margin-top:20px">'+
      '<div class="chart-wrap"><div class="chart-title">CPU Average Utilisation (%)</div>'+
        '<div class="chart-box"><canvas id="c-cpuavg"></canvas></div></div>'+
      '<div class="chart-wrap"><div class="chart-title">Wasted vCPUs by VM</div>'+
        '<div class="chart-box"><canvas id="c-cpuwaste"></canvas></div></div>'+
    '</div>';
  var s=function(k){return [].concat(DATA).sort(function(a,b){return b[k]-a[k]}).slice(0,MAX_CHART)};
  var r=s('CPU_Ready_ms');
  hBar('c-ready',r.map(function(x){return x.VMName}),[{data:r.map(function(x){return x.CPU_Ready_ms}),backgroundColor:r.map(function(x){return vcol(x.CPU_Ready_ms,200,100,'#e05555','#d4a035','#3dba78')}),borderRadius:3,barThickness:16}],'CPU Ready (ms)');
  var a=s('CPU_Avg_Pct');
  hBar('c-cpuavg',a.map(function(x){return x.VMName}),[{data:a.map(function(x){return x.CPU_Avg_Pct}),backgroundColor:a.map(function(x){return vcol(x.CPU_Avg_Pct,80,50,'#e05555','#d4a035','#3dba78')}),borderRadius:3,barThickness:14}],'CPU Avg %');
  var w=[].concat(DATA).filter(function(x){return x.CPU_Waste_vCPU>0}).sort(function(a,b){return b.CPU_Waste_vCPU-a.CPU_Waste_vCPU}).slice(0,MAX_CHART);
  hBar('c-cpuwaste',w.map(function(x){return x.VMName}),[{data:w.map(function(x){return x.CPU_Waste_vCPU}),backgroundColor:'#d4a035',borderRadius:3,barThickness:14}],'Wasted vCPUs');
}

// ── Memory ─────────────────────────────────────────────────────────────────
function renderMem(){
  document.getElementById('panel-mem').innerHTML=
    '<div class="chart-wrap"><div class="chart-title">Top '+MAX_CHART+' VMs &mdash; Wasted RAM (GB) (purple=blocked by pressure)</div>'+
      '<div class="chart-box"><canvas id="c-ramwaste"></canvas></div></div>'+
    '<div class="charts-grid" style="margin-top:20px">'+
      '<div class="chart-wrap"><div class="chart-title">Memory Average vs Active (%)</div>'+
        '<div class="chart-box"><canvas id="c-memcmp"></canvas></div></div>'+
      '<div class="chart-wrap"><div class="chart-title">Balloon + Swap (MB) &mdash; memory pressure</div>'+
        '<div class="chart-box"><canvas id="c-mempres"></canvas></div></div>'+
    '</div>';
  var byR=[].concat(DATA).sort(function(a,b){return b.RAM_Waste_GB-a.RAM_Waste_GB}).slice(0,MAX_CHART);
  hBar('c-ramwaste',byR.map(function(r){return r.VMName}),[{data:byR.map(function(r){return r.RAM_Waste_GB}),backgroundColor:byR.map(function(r){return(r.MEM_Balloon_Avg_MB>0||r.MEM_Swapped_Avg_MB>0)?'#a855f7':vcol(r.RAM_Waste_GB,20,5,'#e05555','#d4a035','#4a90d9')}),borderRadius:3,barThickness:16}],'Wasted RAM (GB)',{tooltip:{callbacks:{label:function(c){return c.raw.toFixed(1)+' GB'}}}});
  var byM=[].concat(DATA).sort(function(a,b){return b.MEM_Avg_Pct-a.MEM_Avg_Pct}).slice(0,MAX_CHART);
  hBar('c-memcmp',byM.map(function(r){return r.VMName}),[
    {label:'mem.usage %',data:byM.map(function(r){return r.MEM_Avg_Pct}),backgroundColor:'rgba(74,144,217,.7)',borderRadius:2,barThickness:10},
    {label:'mem.active %',data:byM.map(function(r){return r.MEM_Active_Avg_Pct}),backgroundColor:'rgba(61,186,120,.8)',borderRadius:2,barThickness:10}
  ],'%',{legend:true});
  var bp=[].concat(DATA).filter(function(r){return r.MEM_Balloon_Avg_MB>0||r.MEM_Swapped_Avg_MB>0}).sort(function(a,b){return(b.MEM_Balloon_Avg_MB+b.MEM_Swapped_Avg_MB)-(a.MEM_Balloon_Avg_MB+a.MEM_Swapped_Avg_MB)}).slice(0,MAX_CHART);
  if(bp.length){
    hBar('c-mempres',bp.map(function(r){return r.VMName}),[
      {label:'Balloon MB',data:bp.map(function(r){return r.MEM_Balloon_Avg_MB}),backgroundColor:'rgba(251,146,60,.8)',borderRadius:2,barThickness:10},
      {label:'Swapped MB',data:bp.map(function(r){return r.MEM_Swapped_Avg_MB}),backgroundColor:'rgba(168,85,247,.8)',borderRadius:2,barThickness:10}
    ],'MB',{legend:true});
  } else {
    var pc=document.getElementById('c-mempres');
    if(pc)pc.parentElement.innerHTML='<div style="color:var(--green);padding:40px;text-align:center">&#10003; No memory pressure detected</div>';
  }
}

// ── Storage ────────────────────────────────────────────────────────────────
function renderStorage(){
  var el=document.getElementById('panel-storage');
  el.innerHTML=
    // row 1: datastore capacity stacked bar + usage donut
    '<div class="charts-grid">'+
      '<div class="chart-wrap"><div class="chart-title">Datastore Capacity: Used vs Free (GB)</div>'+
        '<div class="chart-box" style="height:320px"><canvas id="c-dscap"></canvas></div></div>'+
      '<div class="chart-wrap"><div class="chart-title">Datastore Fill Level (%)</div>'+
        '<div class="chart-box" style="height:320px"><canvas id="c-dspct"></canvas></div></div>'+
    '</div>'+
    // row 2: VM thin provisioning waste
    '<div class="chart-wrap"><div class="chart-title">Top '+MAX_CHART+' VMs &mdash; Thin Provision Waste: Provisioned vs Used (GB)</div>'+
      '<div class="chart-box"><canvas id="c-diskwaste"></canvas></div></div>'+
    // row 3: datastore table
    '<div class="chart-wrap">'+
      '<div class="chart-title">Datastore Inventory</div>'+
      '<div class="table-wrap" id="ds-wrap">'+
        '<table><thead><tr id="ds-thead"></tr></thead><tbody id="ds-tbody"></tbody></table>'+
      '</div>'+
    '</div>';

  // Datastore stacked bar (Used/Free)
  var dsSorted=[].concat(DS_DATA).sort(function(a,b){return b.Capacity_GB-a.Capacity_GB});
  var dsLabels=dsSorted.map(function(d){return d.Name});
  vBar('c-dscap',dsLabels,[
    {label:'Used GB', data:dsSorted.map(function(d){return d.Used_GB}),  backgroundColor:dsSorted.map(function(d){return vcol(d.UsedPct,90,75,'#e05555','#d4a035','#4a90d9')}), borderRadius:0, barThickness:18},
    {label:'Free GB', data:dsSorted.map(function(d){return d.FreeSpace_GB}), backgroundColor:'rgba(61,186,120,.35)', borderRadius:0, barThickness:18}
  ],'GB',{legend:true,stacked:true,tooltip:{callbacks:{label:function(c){return c.dataset.label+': '+c.raw.toFixed(1)+' GB'}}}});

  // Fill % donut -- distinct colour per datastore, with a warning ring overlay via border
  var PALETTE=['#6c8cff','#3dba78','#f59e0b','#a855f7','#4a90d9','#fb923c','#e05555',
               '#14b8a6','#f472b6','#84cc16','#38bdf8','#c084fc','#fbbf24','#34d399',
               '#f87171','#60a5fa'];
  var topDs=[].concat(DS_DATA).sort(function(a,b){return b.UsedPct-a.UsedPct}).slice(0,16);
  // Slices use palette colours; a red border ring flags datastores >= 90% full
  var sliceColors=topDs.map(function(d,i){return PALETTE[i%PALETTE.length]});
  var borderColors=topDs.map(function(d){return d.UsedPct>=90?'#e05555':d.UsedPct>=75?'#d4a035':'transparent'});
  var borderWidths=topDs.map(function(d){return d.UsedPct>=75?3:1});
  var c=document.getElementById('c-dspct');
  if(c){
    if(charts['c-dspct'])charts['c-dspct'].destroy();
    charts['c-dspct']=new Chart(c,{type:'doughnut',
      data:{
        labels:topDs.map(function(d){return d.Name+' ('+d.UsedPct+'%)'}),
        datasets:[{data:topDs.map(function(d){return d.UsedPct}),
          backgroundColor:sliceColors,
          borderColor:borderColors,
          borderWidth:borderWidths,
          hoverOffset:6
        }]
      },
      options:{responsive:true,maintainAspectRatio:false,
        layout:{padding:10},
        plugins:{
          legend:{position:'right',labels:{color:cText(),font:{size:11},padding:10,boxWidth:14}},
          tooltip:{callbacks:{label:function(ctx){
            var d=topDs[ctx.dataIndex];
            return ' '+d.Name+': '+d.UsedPct+'%  ('+d.Used_GB.toFixed(1)+' / '+d.Capacity_GB.toFixed(1)+' GB)';
          }}}
        }
      }
    });
  }

  // VM thin waste stacked bar
  var byWaste=[].concat(DATA).filter(function(r){return r.Disk_Waste_GB>0}).sort(function(a,b){return b.Disk_Waste_GB-a.Disk_Waste_GB}).slice(0,MAX_CHART);
  hBar('c-diskwaste',byWaste.map(function(r){return r.VMName}),[
    {label:'Used GB',  data:byWaste.map(function(r){return r.Disk_Used_GB}), backgroundColor:'rgba(74,144,217,.8)',  borderRadius:0, barThickness:14},
    {label:'Waste GB', data:byWaste.map(function(r){return r.Disk_Waste_GB}),backgroundColor:'rgba(224,85,85,.8)',   borderRadius:0, barThickness:14}
  ],'GB',{legend:true,tooltip:{callbacks:{label:function(c){return c.dataset.label+': '+c.raw.toFixed(1)+' GB'}}}});

  // Datastore table
  var dsCols=[
    {k:'Name',       l:'Datastore'},
    {k:'Type',       l:'Type'},
    {k:'Server',     l:'vCenter/Host'},
    {k:'Capacity_GB',l:'Total GB',  n:true},
    {k:'Used_GB',    l:'Used GB',   n:true},
    {k:'FreeSpace_GB',l:'Free GB',  n:true},
    {k:'UsedPct',    l:'Used %',    n:true,bar:true},
    {k:'State',      l:'State'},
  ];
  var dth=document.getElementById('ds-thead');
  dth.innerHTML='';
  dsCols.forEach(function(c){var th=document.createElement('th');th.textContent=c.l;dth.appendChild(th)});
  var dtb=document.getElementById('ds-tbody');
  dtb.innerHTML='';
  [].concat(DS_DATA).sort(function(a,b){return b.UsedPct-a.UsedPct}).forEach(function(d){
    var tr=document.createElement('tr');
    dsCols.forEach(function(c){
      var td=document.createElement('td'),val=d[c.k]!=null?d[c.k]:'';
      if(c.bar){
        var pct=+val||0,bc=vcol(pct,90,75,'#e05555','#d4a035','#3dba78');
        td.innerHTML='<div style="display:flex;align-items:center;gap:6px">'+
          '<div class="ds-bar-wrap"><div class="ds-bar" style="width:'+Math.min(pct,100)+'%;background:'+bc+'"></div></div>'+
          '<span>'+pct+'%</span></div>';
      } else { td.textContent=val; }
      tr.appendChild(td);
    });
    dtb.appendChild(tr);
  });
  // drag-scroll ds table
  var dw=document.getElementById('ds-wrap');
  var dd=false,dsx=0,dsl=0;
  dw.onmousedown=function(e){dd=true;dw.classList.add('grabbing');dsx=e.pageX-dw.offsetLeft;dsl=dw.scrollLeft};
  dw.onmouseleave=dw.onmouseup=function(){dd=false;dw.classList.remove('grabbing')};
  dw.onmousemove=function(e){if(!dd)return;e.preventDefault();dw.scrollLeft=dsl-(e.pageX-dw.offsetLeft-dsx)};
}

// ── Full table ─────────────────────────────────────────────────────────────
var COLS=[
  {k:'VMName',            l:'VM',          sc:0},
  {k:'Sizing_Verdict',    l:'Verdict'},
  {k:'ESXiHost',          l:'ESXi Host'},
  {k:'Cluster',           l:'Cluster'},
  {k:'IP_Hostname',       l:'IP / Hostname', ip:true},
  {k:'GuestOS',           l:'OS'},
  {k:'ToolsStatus',       l:'Tools'},
  {k:'ToolsVersion',      l:'Tools Ver'},
  {k:'vCPU',              l:'vCPU',        n:true},
  {k:'Suggested_vCPU',    l:'Sugg vCPU',   n:true},
  {k:'CPU_Waste_vCPU',    l:'Waste vCPU',  n:true,badge:true,bhi:3,bmi:1},
  {k:'RAM_GB',            l:'RAM GB',      n:true},
  {k:'Suggested_RAM',     l:'Sugg RAM',    n:true},
  {k:'RAM_Waste_GB',      l:'Waste RAM',   n:true,badge:true,bhi:20,bmi:5,tip:'May be inaccurate for SQL/Oracle -- check MEM Active%'},
  {k:'CPU_Avg_Pct',       l:'CPU Avg%',    n:true},
  {k:'CPU_Max_Pct',       l:'CPU Max%',    n:true},
  {k:'CPU_Ready_ms',      l:'Ready ms',    n:true},
  {k:'MEM_Avg_Pct',       l:'MEM Avg%',    n:true},
  {k:'MEM_Active_Avg_Pct',l:'Active%',     n:true},
  {k:'MEM_Max_Pct',       l:'MEM Max%',    n:true},
  {k:'MEM_Balloon_Avg_MB',l:'Balloon MB',  n:true},
  {k:'MEM_Swapped_Avg_MB',l:'Swapped MB',  n:true},
  {k:'Disk_Prov_GB',      l:'Disk Prov',   n:true},
  {k:'Disk_Used_GB',      l:'Disk Used',   n:true},
  {k:'Disk_Waste_GB',     l:'Disk Waste',  n:true},
  {k:'Disk_IO_Avg_KBps',  l:'Disk IO',     n:true},
  {k:'Net_IO_Avg_KBps',   l:'Net IO',      n:true},
  {k:'Snapshots',         l:'Snaps',       n:true},
  {k:'Uptime_Days',       l:'Uptime d',    n:true},
  {k:'Warning',           l:'Warnings'},
  {k:'Notes',             l:'Notes'},
];
var BADGE_MAP={CPU_OVERSIZED:'b-cpu',RAM_OVERSIZED:'b-over',CPU_CONTENTION:'b-cont',MEM_PRESSURE:'b-pres',HAS_SNAPSHOTS:'b-snap',CPU_HOT:'b-hot',MEM_HOT:'b-hot',DISK_WASTE:'b-over'};

function renderControls(){
  var hosts=[...new Set(DATA.map(function(r){return r.ESXiHost}))].sort();
  var vdcts=[...new Set(DATA.map(function(r){return r.Sizing_Verdict}))].sort();
  document.getElementById('tcontrols').innerHTML=
    '<div><label>ESXi Host</label><select id="fh"><option value="">All</option>'+hosts.map(function(h){return '<option>'+h+'</option>'}).join('')+'</select></div>'+
    '<div><label>Verdict</label><select id="fv"><option value="">All</option>'+vdcts.map(function(v){return '<option>'+v+'</option>'}).join('')+'</select></div>'+
    '<div><label>Search VM</label><input type="text" id="fs" placeholder="name filter..."></div>';
  document.getElementById('fh').oninput=function(e){fHost=e.target.value;renderTable()};
  document.getElementById('fv').oninput=function(e){fVerdict=e.target.value;renderTable()};
  document.getElementById('fs').oninput=renderTable;
}

function renderTable(){
  var q=(document.getElementById('fs')?document.getElementById('fs').value:'').toLowerCase();
  var rows=DATA.filter(function(r){
    if(fHost&&r.ESXiHost!==fHost)return false;
    if(fVerdict&&r.Sizing_Verdict!==fVerdict)return false;
    if(q&&r.VMName.toLowerCase().indexOf(q)<0)return false;
    return true;
  });
  var colDef=COLS.find(function(c){return c.k===sortKey});
  rows.sort(function(a,b){
    var va=a[sortKey]!=null?a[sortKey]:'',vb=b[sortKey]!=null?b[sortKey]:'';
    if(colDef&&colDef.n){va=+va||0;vb=+vb||0}
    return(va<vb?-1:va>vb?1:0)*(sortAsc?1:-1);
  });
  var thead=document.getElementById('thead');
  thead.innerHTML='';
  COLS.forEach(function(c){
    var th=document.createElement('th'),arr=sortKey===c.k?(sortAsc?'\u25B2':'\u25BC'):'';
    if(c.sc!=null)th.className='sc'+c.sc;
    if(sortKey===c.k)th.classList.add('sorted');
    th.innerHTML=c.l+'<span class="arr">'+arr+'</span>';
    th.onclick=(function(ck){return function(){if(sortKey===ck){sortAsc=!sortAsc}else{sortKey=ck;sortAsc=ck==='VMName';}renderTable();}})(c.k);
    thead.appendChild(th);
  });
  var tbody=document.getElementById('tbody');
  tbody.innerHTML='';
  rows.forEach(function(r){
    var tr=document.createElement('tr'),v=r.Sizing_Verdict;
    if(v==='CRITICAL_OVERSIZE')tr.className='row-crit';
    else if(v==='OVERSIZE'||v==='SLIGHT_OVERSIZE')tr.className='row-warn';
    COLS.forEach(function(c){
      var td=document.createElement('td'),val=r[c.k]!=null?r[c.k]:'';
      if(c.ip){
        // multiline IP/hostname cell
        td.className='ip-cell';
        td.textContent=val;
      } else if(c.badge){
        var nv=+val||0,cls=nv>=c.bhi?'b-crit':nv>=c.bmi?'b-over':'b-ok';
        td.innerHTML='<span class="badge '+cls+'">'+(val||'0')+'</span>';
        if(c.tip){td.classList.add('tip');td.dataset.tip=c.tip;}
      } else if(c.k==='Sizing_Verdict'){
        td.innerHTML='<span class="verdict-'+val+'">'+val+'</span>';
      } else if(c.k==='Warning'){
        td.innerHTML=(val||'').split(',').map(function(w){return w.trim()}).filter(Boolean).map(function(w){return'<span class="badge '+(BADGE_MAP[w]||'b-crit')+'">'+w+'</span>'}).join(' ');
      } else if(c.k==='Notes'){
        td.className='notes-cell';td.textContent=val;td.title=val;
      } else {
        td.textContent=val;
      }
      if(c.sc!=null)td.classList.add('sc'+c.sc);
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  requestAnimationFrame(function(){
    var th0=thead.querySelector('.sc0');
    if(th0)document.getElementById('twrap').style.setProperty('--col0w',th0.offsetWidth+'px');
  });
}

var tabRenderers={overview:renderOverview,cpu:renderCPU,mem:renderMem,storage:renderStorage,table:function(){renderControls();renderTable();}};
var rendered={};
document.querySelectorAll('.tab').forEach(function(t){
  t.onclick=function(){
    document.querySelectorAll('.tab').forEach(function(x){x.classList.remove('active')});
    document.querySelectorAll('.panel').forEach(function(x){x.classList.remove('active')});
    t.classList.add('active');
    document.getElementById('panel-'+t.dataset.tab).classList.add('active');
    if(!rendered[t.dataset.tab]){rendered[t.dataset.tab]=true;tabRenderers[t.dataset.tab]();}
  };
});

var drag=false,sx=0,sl=0,tw=document.getElementById('twrap');
tw.onmousedown=function(e){if(e.target.closest('th'))return;drag=true;tw.classList.add('grabbing');sx=e.pageX-tw.offsetLeft;sl=tw.scrollLeft};
tw.onmouseleave=tw.onmouseup=function(){drag=false;tw.classList.remove('grabbing')};
tw.onmousemove=function(e){if(!drag)return;e.preventDefault();tw.scrollLeft=sl-(e.pageX-tw.offsetLeft-sx)};

renderCards(); renderOverview(); rendered.overview=true;
</script>
</body>
</html>
'@

    $html = $html `
        -replace '%%GENDATE%%',  $genDate `
        -replace '%%DAYSBACK%%', $DaysBack `
        -replace '%%VMCOUNT%%',  $vmCount `
        -replace '%%MAXCHART%%', $maxChart `
        -replace '%%JSDATA%%',   $jsData

    $html | Set-Content -Path $htmlPath -Encoding UTF8
    Write-Ok "HTML saved: $htmlPath"
}

# ═══════════════════════════════════════════════════════════════════════════════
#  EXCEL EXPORT
# ═══════════════════════════════════════════════════════════════════════════════
function Export-ExcelReport {
    param([string]$Path,
          [System.Collections.Generic.List[PSCustomObject]]$Data,
          [System.Collections.Generic.List[PSCustomObject]]$DSData)

    if (-not $excelAvail) { Write-Warn "Skipping Excel (ImportExcel not installed)."; return }
    $xlPath = "$Path.xlsx"

    # Sheet 1 — VM Data
    $tableData = $Data | Select-Object VMName, ESXiHost, Cluster, GuestOS,
        ToolsStatus, ToolsVersion, IP_Hostname,
        vCPU, Suggested_vCPU, CPU_Waste_vCPU,
        RAM_GB, Suggested_RAM, RAM_Waste_GB,
        CPU_Avg_Pct, CPU_Max_Pct, CPU_Ready_ms,
        MEM_Avg_Pct, MEM_Max_Pct, MEM_Active_Avg_Pct, MEM_Balloon_Avg_MB, MEM_Swapped_Avg_MB,
        Disk_Prov_GB, Disk_Used_GB, Disk_Waste_GB, Disk_IO_Avg_KBps, Net_IO_Avg_KBps,
        Snapshots, Uptime_Days, Sizing_Verdict, Warning, Notes

    $excelPkg = $tableData | Export-Excel -Path $xlPath -WorksheetName 'VM Data' -AutoFilter `
        -TableName 'VMData' -TableStyle Medium2 -PassThru -ClearSheet

    $ws      = $excelPkg.Workbook.Worksheets['VM Data']
    $lastRow = $ws.Dimension.End.Row

    # Enable text-wrap on IP_Hostname column (col 7)
    for ($row = 2; $row -le $lastRow; $row++) {
        $ws.Cells[$row, 7].Style.WrapText = $true
    }

    # Colour Sizing_Verdict (col 29) and RAM waste (col 13)
    for ($row = 2; $row -le $lastRow; $row++) {
        $vCell   = $ws.Cells[$row, 29]
        $bgColor = switch ($vCell.Value) {
            'CRITICAL_OVERSIZE' { [System.Drawing.Color]::FromArgb(255,224,85,85)   }
            'OVERSIZE'          { [System.Drawing.Color]::FromArgb(255,212,160,53)  }
            'SLIGHT_OVERSIZE'   { [System.Drawing.Color]::FromArgb(255,245,158,11)  }
            'UNDERSIZE'         { [System.Drawing.Color]::FromArgb(255,248,113,113) }
            'RIGHTSIZED'        { [System.Drawing.Color]::FromArgb(255,61,186,120)  }
            default             { $null }
        }
        if ($null -ne $bgColor) {
            $vCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
            $vCell.Style.Fill.BackgroundColor.SetColor($bgColor)
            $vCell.Style.Font.Color.SetColor([System.Drawing.Color]::White)
            $vCell.Style.Font.Bold = $true
        }
        $rwCell = $ws.Cells[$row, 13]
        $rw = 0
        if ([double]::TryParse(($rwCell.Value -as [string]), [ref]$rw)) {
            $rwc = if ($rw -ge 20) { [System.Drawing.Color]::FromArgb(255,224,85,85) }
                   elseif ($rw -ge 5)  { [System.Drawing.Color]::FromArgb(255,212,160,53) }
                   else { $null }
            if ($rwc) {
                $rwCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                $rwCell.Style.Fill.BackgroundColor.SetColor($rwc)
                $rwCell.Style.Font.Color.SetColor([System.Drawing.Color]::White)
            }
        }
    }

    # Sheet 2 — Summary
    $vg = $Data | Group-Object Sizing_Verdict |
        Select-Object Name, Count,
        @{N='Total_RAM_Waste_GB';E={[math]::Round(($_.Group|Measure-Object RAM_Waste_GB -Sum).Sum,1)}},
        @{N='Total_CPU_Waste';   E={($_.Group|Measure-Object CPU_Waste_vCPU -Sum).Sum}}
    $excelPkg = $vg | Export-Excel -ExcelPackage $excelPkg -WorksheetName 'Summary' ` -TableName 'Summary' -TableStyle Medium6 -PassThru

    # Sheet 3 — Datastores
    $excelPkg = $DSData | Select-Object DatastoreName,Type,Server,Capacity_GB,Used_GB,FreeSpace_GB,UsedPct,State |
        Export-Excel -ExcelPackage $excelPkg -WorksheetName 'Datastores' ` -TableName 'Datastores' -TableStyle Medium9 -PassThru

    # Colour datastore UsedPct (col 7 on Datastores sheet)
    $dsWs = $excelPkg.Workbook.Worksheets['Datastores']
    $dsLast = $dsWs.Dimension.End.Row
    for ($row = 2; $row -le $dsLast; $row++) {
        $pCell = $dsWs.Cells[$row, 7]
        $pv = 0
        if ([double]::TryParse(($pCell.Value -as [string]), [ref]$pv)) {
            $pc = if ($pv -ge 90) { [System.Drawing.Color]::FromArgb(255,224,85,85) }
                  elseif ($pv -ge 75) { [System.Drawing.Color]::FromArgb(255,212,160,53) }
                  else { $null }
            if ($pc) {
                $pCell.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                $pCell.Style.Fill.BackgroundColor.SetColor($pc)
                $pCell.Style.Font.Color.SetColor([System.Drawing.Color]::White)
            }
        }
    }

    # Sheet 4 — Top RAM Waste
    $topRAM = $Data | Sort-Object RAM_Waste_GB -Descending | Select-Object -First 20 `
        VMName, ESXiHost, RAM_GB, Suggested_RAM, RAM_Waste_GB, MEM_Avg_Pct, MEM_Active_Avg_Pct, MEM_Balloon_Avg_MB, Notes
    $excelPkg = $topRAM | Export-Excel -ExcelPackage $excelPkg -WorksheetName 'Top RAM Waste' ` -TableName 'TopRAMWaste' -TableStyle Medium9 -PassThru

    # Sheet 5 — Memory Pressure
    $memP = @($Data | Where-Object { $_.Warning -match 'MEM_PRESSURE' } |
        Sort-Object { $_.MEM_Balloon_Avg_MB + $_.MEM_Swapped_Avg_MB } -Descending |
        Select-Object VMName, ESXiHost, RAM_GB, MEM_Avg_Pct, MEM_Active_Avg_Pct, MEM_Balloon_Avg_MB, MEM_Swapped_Avg_MB, Notes)
    if ($memP.Count -gt 0) {
        $excelPkg = $memP | Export-Excel -ExcelPackage $excelPkg -WorksheetName 'Memory Pressure' ` -TableName 'MemPressure' -TableStyle Medium3 -PassThru
    }

    # Sheet 6 — CPU Contention
    $cpuC = @($Data | Where-Object { $_.CPU_Ready_ms -gt 5 } | Sort-Object CPU_Ready_ms -Descending |
        Select-Object VMName, ESXiHost, vCPU, CPU_Avg_Pct, CPU_Max_Pct, CPU_Ready_ms, Warning)
    if ($cpuC.Count -gt 0) {
        $excelPkg = $cpuC | Export-Excel -ExcelPackage $excelPkg -WorksheetName 'CPU Contention' ` -TableName 'CPUContention' -TableStyle Medium3 -PassThru
    }

    # Charts — uses Add-ExcelChart with the older direct-parameter syntax for cross-platform compatibility
    try {
        $sumSh = $excelPkg.Workbook.Worksheets['Summary']
        $sr    = ($vg.Count + 1)
        Add-ExcelChart -Worksheet $sumSh -ChartType DoughnutExploded `
            -XRange "Summary!A2:A$sr" -YRange "Summary!B2:B$sr" `
            -Title 'VM Sizing Distribution' -Width 400 -Height 280 -Row 1 -Column 6

        $topSh = $excelPkg.Workbook.Worksheets['Top RAM Waste']
        $tr    = ($topRAM.Count + 1)
        Add-ExcelChart -Worksheet $topSh -ChartType BarClustered `
            -XRange "Top RAM Waste!A2:A$tr" -YRange "Top RAM Waste!E2:E$tr" `
            -Title 'Top 20 VMs - Wasted RAM (GB)' -Width 500 -Height 320 -Row 1 -Column 11

        $dsSh  = $excelPkg.Workbook.Worksheets['Datastores']
        $dr    = ($DSData.Count + 1)
        Add-ExcelChart -Worksheet $dsSh -ChartType BarStacked `
            -XRange "Datastores!A2:A$dr" -YRange "Datastores!D2:E$dr" `
            -Title 'Datastore Used vs Free (GB)' -Width 500 -Height 300 -Row 1 -Column 10
    } catch { Write-Warn "Excel charts skipped (may need newer ImportExcel or libgdiplus): $_" }

    Close-ExcelPackage $excelPkg -SaveAs $xlPath
    Write-Ok "Excel saved: $xlPath"
}

# ── Dispatch ──────────────────────────────────────────────────────────────────
if ($ExportFormat -in 'HTML','Both') {
    Export-HTML -Path $OutputPath -Data $report -DSData $dsReport
}
if ($ExportFormat -in 'Excel','Both' -and $excelAvail) {
    Export-ExcelReport -Path $OutputPath -Data $report -DSData $dsReport
}

Write-Host ""
Write-Ok "Done. Output base: $OutputPath"
Write-Host ""
