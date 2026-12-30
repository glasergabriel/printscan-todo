# todo.ps1 - all open checks of the to-do list in one run, and one report to send back.
#
# Run it on the print server, in PowerShell ISE as administrator (F5).
# It only reads. Four steps that change something are asked first; Enter means no.
# The screen shows the real printer names. The report shows only stand-ins (DEV001, PC001, ...).

$PortalRoot = 'C:\inetpub\wwwroot\PrintScanCentral'

# ---- The printers of the to-do list ---------------------------------------------------
$Offline  = 'DEV020','DEV023','DEV042','DEV091','DEV095','DEV098','DEV125','DEV203','DEV258',
            'DEV001','DEV059','DEV089','DEV090','DEV119','DEV223','DEV250','DEV251'
$Kyocera  = 'DEV106','DEV100','DEV102','DEV105','DEV123','DEV222','DEV244','DEV264','DEV265','DEV272','DEV275'
$HpNoScan = 'DEV074','DEV076'
$Computer = 'DEV080','DEV239'
$Drivers  = [ordered]@{
    'MX630'    = 'DEV109','DEV139','DEV158','DEV132','DEV095','DEV137','DEV237'
    'P-4026iw' = 'DEV177','DEV178','DEV179','DEV182'
}
$Toner    = 'DEV123','DEV175','DEV278','DEV231'
$NewOnes  = 'DEV300'
$TestScan = 'DEV108'

# ---- Start ----------------------------------------------------------------------------
$ErrorActionPreference = 'Continue'
$appData = Join-Path $PortalRoot 'App_Data'
$logs    = Join-Path $appData 'Logs'
$scripts = Join-Path $PortalRoot 'Scripts'

function Test-Administrator {
    $me = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
    return $me.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
if (-not (Test-Path (Join-Path $logs 'anon-map.csv'))) {
    Write-Host "The lookup file with the printer names is not here. Run this on the print server." -ForegroundColor Red
    return
}
if (-not (Test-Administrator)) {
    Write-Host "Please start PowerShell ISE as administrator, and run this again." -ForegroundColor Red
    return
}
Set-Location $PortalRoot
. (Join-Path $scripts 'DeviceProbe.ps1')
. (Join-Path $scripts 'DevicesJsonLock.ps1')
. (Join-Path $scripts 'DebugAnonymizer.ps1')
Install-HttpsBypass

$real = @{}
Import-Csv (Join-Path $logs 'anon-map.csv') -Encoding UTF8 | ForEach-Object { $real[$_.Token] = $_.Value }
$devices = @{}
foreach ($d in @(Read-DevicesJson (Join-Path $appData 'devices.json'))) { $devices[[string]$d.name] = $d }

$report = New-Object System.Collections.Generic.List[string]
$byHand = New-Object System.Collections.Generic.List[string]
$learn  = New-Object System.Collections.Generic.List[object]    # names met on the way, to hide them too
$again  = New-Object System.Collections.Generic.List[string]    # scan service answers: check and test these

function Title([string]$text) {
    $report.Add(''); $report.Add("===== $text =====")
    Write-Host ''; Write-Host $text -ForegroundColor Cyan
}
# One result line. The screen gets the real name with it.
function Say([string]$id, [string]$text, [string]$color = 'Gray') {
    $report.Add(("{0,-8}{1}" -f $id, $text))
    Write-Host ("  {0,-8}{1,-14}{2}" -f $id, $real[$id], $text) -ForegroundColor $color
}
function Add-ByHand([string]$id, [string]$text) { $byHand.Add("$id|$text") }
function Add-Output([object[]]$lines) { foreach ($l in $lines) { $report.Add('    ' + ([string]$l).TrimEnd()) } }
function Ask([string]$question) { return ([string](Read-Host "$question (y/n)") -match '^\s*y') }

# Runs one of the portal's scripts and returns what it printed.
function Invoke-PortalScript([string]$name, [hashtable]$with = @{}) {
    Write-Host "  running $name ..." -ForegroundColor DarkGray
    try { $out = & (Join-Path $scripts $name) @with *>&1 | Out-String -Width 220 }
    catch { $out = "FAILED: $($_.Exception.Message)" }
    return @($out -split "`r?`n" | Where-Object { $_.Trim() -ne '' })
}
function Get-Address([string]$name) {
    try { return [string]@([System.Net.Dns]::GetHostAddresses($name) | Where-Object { $_.AddressFamily -eq 'InterNetwork' })[0] }
    catch { return '' }
}
$dhcpServer = [string]@($devices.Values | Where-Object { $_.dhcpLease.server } | ForEach-Object { $_.dhcpLease.server })[0]
function Get-Lease([string]$ip) {
    if ($ip -eq '' -or $dhcpServer -eq '') { return $null }
    try { return @(Get-DhcpServerv4Lease -ComputerName $dhcpServer -IPAddress $ip -ErrorAction Stop)[0] } catch { return $null }
}
function Get-Hex([string]$mac) { return ($mac -replace '[^0-9A-Fa-f]', '').ToUpper() }

# What the scan service of a printer answers: 200 is good, 0 is no answer at all.
function Get-ScanService([string]$url) {
    try { return [int](Invoke-WebRequest -Uri "$url/eSCL/ScannerCapabilities" -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop).StatusCode }
    catch { if ($_.Exception.Response) { return [int]$_.Exception.Response.StatusCode } else { return 0 } }
}
# Address and DHCP state in a few words.
function Get-AddressState([string]$name) {
    $ip = Get-Address $name
    if ($ip -eq '') { return 'no DNS address' }
    $lease = Get-Lease $ip
    $text  = if ($lease) { "DHCP $($lease.AddressState)" } else { 'no DHCP record' }
    $known = Get-Hex ([string]$devices[$name].dhcpLease.mac)
    if ($lease -and $known -ne '' -and (Get-Hex $lease.ClientId) -ne $known) { $text += ', ANOTHER network card than before' }
    $before = [string]$devices[$name].dhcpLease.ip
    if ($before -ne '' -and $before -ne $ip) { $text += ', address changed since the last count' }
    return $text
}

Write-Host ''
Write-Host 'Four questions first. Press Enter for no.' -ForegroundColor Yellow
$mayRestart = Ask '1. Restart the portal, only if it still waits 15 seconds? Running scans are waited for'
$mayCheck   = Ask '2. Where the scan service answers again: save that in the portal, and start one test scan that is cancelled at once?'
$maySetA4   = Ask '3. Set the paper to A4 on the listed queues that have another size?'
$mayPlan    = Ask '4. Make a new DHCP count and the reservation plan? This takes a few minutes and changes nothing on the DHCP server'
$started = Get-Date

$report.Add('To-do report')
$report.Add('Generated : ' + $started.ToString('yyyy-MM-dd HH:mm'))
$report.Add("Answers   : restart=$mayRestart check=$mayCheck A4=$maySetA4 plan=$mayPlan")

# ---- 1. The 15 seconds ----------------------------------------------------------------
Title '1. Wait of 15 seconds on secure scanners'

# In a process of its own: Windows remembers the result within one.
function Measure-Direct([string]$name) {
    $job = Start-Job -ArgumentList $name {
        param($h)
        $ErrorActionPreference = 'Stop'     # no answer must not look like a quick one
        $tcp = New-Object Net.Sockets.TcpClient($h, 443)
        $ssl = New-Object Net.Security.SslStream($tcp.GetStream(), $false, { $true })
        $w = [Diagnostics.Stopwatch]::StartNew()
        $ssl.AuthenticateAsClient($h, $null, 15360, $false)
        $w.Elapsed.TotalSeconds
        $tcp.Close()
    }
    $null = Wait-Job $job -Timeout 40
    $s = @(Receive-Job $job -ErrorAction SilentlyContinue)[0]
    Remove-Job $job -Force
    return $s
}
# The portal itself asks the scanner for its state (it gives up after 5 seconds).
function Measure-Portal([string]$path) {
    $w = [Diagnostics.Stopwatch]::StartNew()
    try {
        $r = Invoke-WebRequest -Uri "https://$env:COMPUTERNAME/$path" -UseDefaultCredentials -UseBasicParsing -TimeoutSec 90 `
             -Headers @{ 'X-Requested-With' = 'XMLHttpRequest' } -ErrorAction Stop
        return @{ Seconds = $w.Elapsed.TotalSeconds; Error = '' }
    } catch { return @{ Seconds = $w.Elapsed.TotalSeconds; Error = $_.Exception.Message } }
}
function Measure-PortalScanners([string]$when) {
    $first = Measure-Portal 'get-user.aspx'      # wakes the portal, so that its own start is not measured
    if ($first.Error) { Say '' "The portal cannot be asked from here: $($first.Error)" 'Yellow'; return $null }
    $slowest = 0
    foreach ($n in $secure) {
        $m = Measure-Portal ('get-feeder.aspx?name=' + [uri]::EscapeDataString($n))
        $report.Add(("Portal, {0}: {1} answered after {2:0.0} s {3}" -f $when, $n, $m.Seconds, $m.Error))
        Write-Host ("  Portal, {0}: {1} answered after {2:0.0} s {3}" -f $when, $n, $m.Seconds, $m.Error)
        $slowest = [Math]::Max($slowest, $m.Seconds)
    }
    return $slowest
}
function Test-ScanRunning {
    $lines = @(Get-Content (Join-Path $appData 'scan_engine.log') -Tail 200 -Encoding UTF8 -ErrorAction SilentlyContinue)
    for ($i = $lines.Count - 1; $i -ge 0; $i--) {
        if ($lines[$i] -match '\] (Downloaded to|Error:)') { return $false }
        if ($lines[$i] -match '^(\S+ \S+) \[ScanEngine\] Starting scan') { return ([datetime]$Matches[1] -gt (Get-Date).AddMinutes(-3)) }
    }
    return $false
}

$policy = Get-Item 'HKLM:\SOFTWARE\Policies\Microsoft\SystemCertificates\ChainEngine\Config' -ErrorAction SilentlyContinue
$set = if ($policy) { @($policy.GetValueNames() | ForEach-Object { "$_=$($policy.GetValue($_))" }) -join ', ' } else { '' }
Say '' "Windows policy for certificate checks: $(if ($set) { $set } else { 'none' })"

$recent = (@(Get-Content (Join-Path $appData 'scan_engine.log') -Tail 60 -Encoding UTF8 -ErrorAction SilentlyContinue) -join "`n").ToLower()
$secure = @()
foreach ($d in @($devices.Values | Where-Object { $_.protocol -eq 'escl-https' } | Sort-Object name)) {
    if ($secure.Count -ge 2) { break }
    if ($recent.Contains('//' + ([string]$d.name).ToLower())) { continue }     # may still have an open connection
    if (Test-TcpPort $d.name 443) { $secure += [string]$d.name }
}
if ($secure.Count -eq 0) { Say '' 'No secure scanner answers now.' 'Yellow' }
else {
    foreach ($n in $secure) {
        $s = Measure-Direct $n
        $text = if ($s -eq $null) { "Windows: $n gave no answer" } else { "Windows: {0} answered after {1:0.0} s" -f $n, $s }
        $report.Add($text); Write-Host "  $text"
    }
    $slow = Measure-PortalScanners 'now'
    if ($slow -ge 4 -and $mayRestart) {
        for ($i = 0; $i -lt 18 -and (Test-ScanRunning); $i++) { Write-Host '  a scan is running, waiting ...' -ForegroundColor DarkGray; Start-Sleep -Seconds 10 }
        if (Test-ScanRunning) { Say '' 'NOT restarted: somebody is still scanning.' 'Yellow' }
        else {
            try {
                Import-Module WebAdministration -ErrorAction Stop
                Restart-WebAppPool -Name 'PrintScanCentral' -ErrorAction Stop
                Say '' 'The portal was restarted.' 'Green'
                Start-Sleep -Seconds 5
                $slow = Measure-PortalScanners 'after the restart'
            } catch { Say '' "The restart failed: $($_.Exception.Message)" 'Red' }
        }
    }
    if ($slow -ne $null) {
        if ($slow -ge 4) { Say '' 'RESULT: the portal still waits.' 'Yellow'; Add-ByHand '' 'The portal still waits on secure scanners: restart it, and run this again.' }
        else             { Say '' 'RESULT: good, the wait is gone.' 'Green' }
    }
}

# ---- 2. Offline printers --------------------------------------------------------------
Title '2. Printers marked offline'
foreach ($id in $Offline) {
    $n = $real[$id]
    if (-not $devices.ContainsKey([string]$n)) { Say $id 'is no longer in the portal' 'Green'; continue }
    if (Test-DeviceAlive $n) { Say $id "ANSWERS AGAIN, $(Get-AddressState $n)" 'Green' }
    else {
        Say $id "no answer, $(Get-AddressState $n)" 'Yellow'
        Add-ByHand $id 'Offline: ask the branch if it is there and on, and which address its panel shows.'
    }
}

# ---- 3. Scan service ------------------------------------------------------------------
Title '3. Printers that do not scan'
foreach ($id in $Kyocera + $HpNoScan) {
    $n = [string]$real[$id]
    if (-not $devices.ContainsKey($n)) { Say $id 'is no longer in the portal' 'Green'; continue }
    if (-not (Test-DeviceAlive $n))    { Say $id "no answer, $(Get-AddressState $n)" 'Yellow'; Add-ByHand $id 'Does not answer: look at the printer.'; continue }
    if ($HpNoScan -contains $id) {
        $code = Get-ScanService "https://$n"
        $fix  = 'Its web page: Networking > Advanced > AirPrint > Enable WebScan. And Security > WebScan Auto Capture Jobs > Enable Remote User Auto Capture.'
    } else {
        $code = if (Test-TcpPort $n 9095) { Get-ScanService "http://${n}:9095" } else { 0 }
        $fix  = 'Switch eSCL on: Command Center RX > Network Settings > Protocol (or the factory reset you planned).'
    }
    if ($code -eq 200) { $again.Add($id); Say $id "SCAN SERVICE IS ON, portal has it as $($devices[$n].protocol), $(Get-AddressState $n)" 'Green' }
    else               { Say $id "scan service off (answer $code), $(Get-AddressState $n)" 'Yellow'; Add-ByHand $id $fix }
}

# ---- 4. A computer where a printer should be ------------------------------------------
Title '4. A Windows computer answers instead of the printer'
foreach ($id in $Computer) {
    $n  = [string]$real[$id]
    $ip = Get-Address $n
    if ($ip -eq '') { Say $id 'has no DNS address' 'Yellow'; Add-ByHand $id 'No DNS address: is this printer still there?'; continue }
    $server = ''
    try { $server = [string](Invoke-WebRequest -Uri "http://$n/" -UseBasicParsing -TimeoutSec 8 -ErrorAction Stop).Headers['Server'] }
    catch { if ($_.Exception.Response) { $server = [string]$_.Exception.Response.Headers['Server'] } }
    $printPort = Test-TcpPort $n 9100
    Say $id ("web server: {0}, print port open: {1}, {2}" -f $(if ($server) { $server } else { 'none' }), $printPort, (Get-AddressState $n)) $(if ($printPort) { 'Green' } else { 'Yellow' })

    $lease = Get-Lease $ip
    $known = Get-Hex ([string]$devices[$n].dhcpLease.mac)
    $nb    = @(nbtstat -A $ip 2>$null) -join "`n"
    $pcName = if ($nb -match '(?m)^\s*(\S+)\s+<00>\s+UNIQUE') { $Matches[1] } else { '' }
    $pcMac  = if ($nb -match '=\s*((?:[0-9A-Fa-f]{2}-){5}[0-9A-Fa-f]{2})') { Get-Hex $Matches[1] } else { '' }
    if ($pcName) { $learn.Add(@($pcName, 'PC')) }
    if ($lease -and $lease.HostName) { $learn.Add(@([string]$lease.HostName, 'PC')); $learn.Add(@(([string]$lease.HostName -split '\.')[0], 'PC')) }
    Say $id ("name of the computer: {0}, name in DHCP: {1}" -f $(if ($pcName) { $pcName } else { 'not given' }), $(if ($lease -and $lease.HostName) { $lease.HostName } else { 'none' }))
    # The first half of a network card address only names its maker.
    $maker = { param($hex) if ($hex.Length -ge 6) { $hex.Substring(0, 2) + '-' + $hex.Substring(2, 2) + '-' + $hex.Substring(4, 2) } else { 'unknown' } }
    Say $id ("maker code of the network card: known printer {0}, computer that answers {1}, DHCP record {2}" -f (& $maker $known), (& $maker $pcMac), (& $maker (Get-Hex ([string]$lease.ClientId))))
    if (-not $printPort) { Add-ByHand $id 'A computer has its address. Ask the branch if the printer is there, and which address its panel shows. Do not change DNS yet.' }
}

# ---- 5. Drivers and paper -------------------------------------------------------------
Title '5. Drivers and paper'
$queues = $null
try { $queues = @(Get-Printer -ErrorAction Stop) } catch { Say '' "Not checked, the queues are not readable: $($_.Exception.Message)" 'Red' }
foreach ($want in $Drivers.Keys) {
    if ($queues -eq $null) { break }
    foreach ($id in $Drivers[$want]) {
        $q = @($queues | Where-Object { $_.ShareName -eq $real[$id] -or $_.Name -eq $real[$id] })[0]
        if (-not $q) { Say $id 'has no queue' 'Yellow'; continue }
        $paper = ''; try { $paper = [string](Get-PrintConfiguration -PrinterName $q.Name -ErrorAction Stop).PaperSize } catch { $paper = 'not readable' }
        if ($maySetA4 -and $paper -ne 'A4' -and $paper -ne 'not readable') {
            $before = $paper
            try {
                Set-PrintConfiguration -PrinterName $q.Name -PaperSize A4 -ErrorAction Stop
                $paper = "$([string](Get-PrintConfiguration -PrinterName $q.Name -ErrorAction Stop).PaperSize) (was $before)"
            } catch { $paper = "$before, A4 FAILED: $($_.Exception.Message)" }
        }
        $ok = $q.DriverName -match [regex]::Escape($want) -and $paper -match '^A4\b'
        Say $id "$($q.DriverName), paper $paper, waiting jobs $($q.JobCount)" $(if ($ok) { 'Green' } else { 'Yellow' })
        if (-not $ok) { Add-ByHand $id 'Driver or paper is not right: Admin > Health Check > Fix driver or Set A4.' }
    }
}

# ---- 6. Toner, the new printer, the rest ----------------------------------------------
Title '6. Toner and the new printer'
foreach ($id in $Toner) {
    $d = $devices[[string]$real[$id]]
    if (-not $d) { Say $id 'is no longer in the portal' 'Green'; continue }
    $level = $d.snmp.tonerLevel
    if ($level -eq $null) { Say $id 'toner: no value in the portal' 'Yellow'; continue }
    Say $id "toner $level %, read $($d.lastSeen)" $(if ([int]$level -le 10) { 'Yellow' } else { 'Green' })
    if ([int]$level -le 10) { Add-ByHand $id 'Replace the toner.' }
}
foreach ($id in $NewOnes) {
    $n = [string]$real[$id]
    Say $id "answers: $(Test-DeviceAlive $n), $(Get-AddressState $n)"
}
$tasks = @(); $taskText = ''
try {
    $tasks = @((Read-DataFile (Join-Path $appData 'dns-tasks.json')) | ConvertFrom-Json | ForEach-Object { $_ })
    $taskText = [string]$tasks.Count
} catch { $taskText = "not readable: $($_.Exception.Message)" }
Say '' "open DNS and DHCP tasks in the portal: $taskText"
if ($tasks.Count -gt 0) { Add-ByHand '' 'Admin > DNS & DHCP Tasks: press Check DNS, then Dismiss when it is found.' }

Title '7. Server'
$copies = @(Get-ChildItem (Join-Path $appData 'Backups') -Directory -ErrorAction SilentlyContinue | Sort-Object Name)
Say '' "daily data copies: $($copies.Count), newest $(@($copies | Select-Object -Last 1).Name)"
$asked = 'never seen in the newest web server logs'
foreach ($f in @(Get-ChildItem 'C:\inetpub\logs\LogFiles\W3SVC*\u_ex*.log' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 3)) {
    $hit = @(Get-Content $f.FullName -Tail 30000 -ErrorAction SilentlyContinue | Where-Object { $_ -match '/status\.aspx ' })
    if ($hit.Count -gt 0) {
        $p = $hit[-1] -split ' '
        $asked = "$($hit.Count) times in the newest log, last $($p[0]) $($p[1]) UTC, answer $(@($hit[-1] | Select-String ' ([1-5]\d\d) \d+ \d+ \d+').Matches.Groups[1].Value)"
        break
    }
}
Say '' "status page for PRTG was asked: $asked"

# ---- 8. Check again and test ----------------------------------------------------------
Title '8. Check again and test a scan'
if (-not $mayCheck) { Say '' "not done (your answer was no). Scan service is on at: $(if ($again.Count) { $again -join ', ' } else { 'none' })" }
else {
    foreach ($id in $again) {
        if ([string]$devices[[string]$real[$id]].protocol -notlike 'escl*') {
            Say $id 'the portal checks it again:'
            Add-Output (Invoke-PortalScript 'Discover-Scanners.ps1' @{ NameFilter = $real[$id] } | Select-Object -Last 25)
        }
    }
    foreach ($id in @($again) + $TestScan) {
        $out = @(Invoke-PortalScript 'Test-EsclFleet.ps1' @{ NameFilter = $real[$id] })
        $row = @($out | Where-Object { $_ -match 'first=' })[0]
        $res = if ($row -match '(first=.*)$') { $Matches[1] } else { 'no result: ' + ($out -join ' / ') }
        Say $id "test scan: $res" $(if ($res -match 'PASS|warming') { 'Green' } else { 'Yellow' })
        if ($res -match 'FAIL') { Add-ByHand $id 'Refuses scans: HP needs Enable Remote User Auto Capture. Others: is there paper in the feeder, or somebody signed in?' }
    }
}

# ---- 9. DHCP --------------------------------------------------------------------------
Title '9. DHCP count and plan'
if (-not $mayPlan) { Say '' 'not done (your answer was no)' }
else {
    Add-Output (Invoke-PortalScript 'Sync-DhcpLeaseStatus.ps1' | Select-Object -Last 120)
    Add-Output (Invoke-PortalScript 'New-VlanMigrationPlan.ps1' | Select-Object -Last 120)
    Write-Host "  The reservation scripts are in $(Join-Path $appData 'Migration'). Read them before you run one." -ForegroundColor Yellow
}

# ---- What is left ---------------------------------------------------------------------
Title 'Still to do by hand'
if ($byHand.Count -eq 0) { Say '' 'Nothing.' 'Green' }
foreach ($g in @($byHand | Group-Object { ($_ -split '\|', 2)[1] })) {
    $ids = @($g.Group | ForEach-Object { ($_ -split '\|', 2)[0] } | Where-Object { $_ })
    $report.Add("- $($g.Name) $($ids -join ', ')")
    Write-Host "- $($g.Name)" -ForegroundColor Yellow
    foreach ($id in $ids) { Write-Host ("    {0,-8}{1}" -f $id, $real[$id]) }
}

# ---- The report: the debug export, then hide every name -------------------------------
Write-Host ''; Write-Host 'Making the report ...' -ForegroundColor Cyan
$tmp = Join-Path $env:TEMP ('todo_' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory $tmp
$exportSaid = @(Invoke-PortalScript 'Export-AnonymizedDebug.ps1' @{ OutDir = $tmp; PortalRoot = $PortalRoot })
$export = @(Get-ChildItem $tmp -Filter 'AnonDebug_*.txt')[0]
$exportText = if ($export) { [IO.File]::ReadAllText($export.FullName) } else { "The debug export was not made:`r`n" + ($exportSaid -join "`r`n") }
Remove-Item $tmp -Recurse -Force

try {
    # The numbers the export has just used, so that DEV267 is the same printer in both parts.
    $mapPath = Join-Path $logs 'anon-map.csv'
    $ctx = New-AnonContext
    Import-AnonMap $ctx (Import-Csv $mapPath -Encoding UTF8)
    foreach ($x in $learn) { $null = Add-AnonValue $ctx $x[0] $x[1] }
    if ($dhcpServer) { $null = Add-AnonValue $ctx $dhcpServer 'HOST' }
    $lines = @(Remove-AnonFreeText $report.ToArray() | ForEach-Object { Protect-AnonText $ctx $_ })
    if (-not $export) { $exportText = Protect-AnonText $ctx $exportText }
    $text = Protect-AnonKnown $ctx (($lines -join "`r`n") + "`r`n`r`n" + $exportText)

    # A line that still looks like a name or an address is taken out, not sent.
    $bad = @(Find-AnonLeak $ctx $text | ForEach-Object { $_.Line })
    if ($bad.Count -gt 0) {
        $all = $text -split "`n"
        foreach ($b in $bad) { $all[$b - 1] = "(line removed: it looked like a name or an address)`r" }
        $text = $all -join "`n"
    }
    if (@(Find-AnonLeak $ctx $text).Count -gt 0) { throw 'the report still holds a name or an address' }

    # New stand-ins go into the lookup file first. A later report must not give them to something else.
    $rows = @($ctx.Map.Values | ForEach-Object { [PSCustomObject]@{ Token = $_.Token; Value = $_.Value } } |
        Sort-Object Token, Value | ConvertTo-Csv -NoTypeInformation)
    Write-FileAtomic -Path $mapPath -Content (($rows -join "`r`n") + "`r`n")

    $out = Join-Path ([Environment]::GetFolderPath('Desktop')) ('Todo-Report_' + (Get-Date -Format 'yyyyMMdd_HHmm') + '.txt')
    [IO.File]::WriteAllText($out, $text, (New-Object Text.UTF8Encoding($true)))
    Write-Host ''
    Write-Host ("Done in {0:0} minutes. Lines taken out because they looked like a name: {1}" -f ((Get-Date) - $started).TotalMinutes, $bad.Count)
    Write-Host "Send this file: $out" -ForegroundColor Green
    Write-Host 'Do not send a photo or a copy of this window: it shows the real names.' -ForegroundColor Yellow
} catch {
    Write-Host "NO REPORT was written: $($_.Exception.Message)" -ForegroundColor Red
}
