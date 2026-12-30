# todo.ps1 - all open checks of the to-do list in one run, and one report to send back.
#
# Run it on the print server, in PowerShell ISE as administrator (F5).
# It only reads. Two steps that change something are asked first; Enter means no.
# The screen shows the real printer names. The report shows only stand-ins (DEV001, PC001, ...).
#
#   .\todo.ps1           the report is saved on the Desktop
#   .\todo.ps1 -Debug    the report is also mailed, with the settings in todo.psd1 (see todo.example.psd1)

param([switch]$Debug)

$Version    = '2026-12-30.3'
$PortalRoot = 'C:\inetpub\wwwroot\PrintScanCentral'

# ---- The printers of the to-do list ---------------------------------------------------
$Offline   = 'DEV020','DEV023','DEV042','DEV091','DEV095','DEV098','DEV125','DEV203','DEV258',
             'DEV001','DEV059','DEV089','DEV090','DEV119','DEV223','DEV250','DEV251'
$Kyocera   = 'DEV106','DEV100','DEV102','DEV105','DEV123','DEV222','DEV244','DEV264','DEV265','DEV272','DEV275'
$HpNoScan  = 'DEV074','DEV076','DEV079'
$WrongType = 'DEV003','DEV291'      # saved as "print only", but this model can scan
$Computer  = 'DEV080','DEV239'
$Toner     = 'DEV123','DEV175','DEV278','DEV231'
$TestScan  = 'DEV108'
$ToReserve = 'DEV001','DEV300'      # have no DHCP reservation yet
$Reserved  = 'DEV011','DEV014','DEV015','DEV016','DEV017','DEV023','DEV073','DEV108','DEV109','DEV131',
             'DEV145','DEV177','DEV178','DEV179','DEV182','DEV183','DEV228','DEV230','DEV236','DEV289'
                                    # were on DHCP and got a reservation on 30 December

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

# The mail settings are read first: a mistake in them must not show up only after all the checks.
function Get-MailSettings {
    if (-not $PSScriptRoot) { throw 'save this script as a file first, with todo.psd1 in the same folder' }
    $path = Join-Path $PSScriptRoot 'todo.psd1'
    if (-not (Test-Path $path)) { throw "there is no todo.psd1 in $PSScriptRoot. Copy todo.example.psd1 to that name and fill it in" }
    try { $own = Import-PowerShellDataFile $path -ErrorAction Stop } catch { throw "todo.psd1 cannot be read: $($_.Exception.Message)" }
    $portal = @{}
    try {
        $web = [xml][IO.File]::ReadAllText((Join-Path $PortalRoot 'web.config'))
        foreach ($a in $web.SelectNodes('//appSettings/add')) { $portal[$a.key] = $a.value }
    } catch { }     # then todo.psd1 has to have them all
    $m = @{
        To           = @($own.To | Where-Object { $_ })
        From         = [string]$(if ($own.From)       { $own.From }       else { $portal['SmtpFrom'] })
        Server       = [string]$(if ($own.SmtpServer) { $own.SmtpServer } else { $portal['SmtpServer'] })
        Port         = [int]$(if ($own.SmtpPort)      { $own.SmtpPort }   elseif ($portal['SmtpPort']) { $portal['SmtpPort'] } else { 25 })
        UseTls       = [bool]$own.UseTls
        WindowsLogin = [bool]$own.WindowsLogin
    }
    if ($m.To.Count -eq 0) { throw 'todo.psd1 has no address in To' }
    if (-not $m.Server)    { throw 'there is no mail server in todo.psd1 or in the web.config of the portal' }
    foreach ($address in $m.To + $m.From) {
        try { $null = New-Object Net.Mail.MailAddress($address) } catch { throw "todo.psd1: '$address' is not a mail address" }
        if ($address -match '@example\.com$') { throw "todo.psd1 still has the example address $address" }
    }
    return $m
}
function Send-Report($settings, [string]$path, [string]$text) {
    $message = New-Object Net.Mail.MailMessage
    $client  = New-Object Net.Mail.SmtpClient($settings.Server, $settings.Port)
    # The portal scripts accept any certificate, as printers need. For mail it has to be a real one.
    $accept = [Net.ServicePointManager]::ServerCertificateValidationCallback
    [Net.ServicePointManager]::ServerCertificateValidationCallback = $null
    try {
        $message.From = $settings.From
        foreach ($a in $settings.To) { $message.To.Add($a) }
        $message.Subject = 'To-do report ' + $started.ToString('yyyy-MM-dd HH:mm')
        $message.Body    = $text
        $message.Attachments.Add((New-Object Net.Mail.Attachment($path)))
        $client.EnableSsl = $settings.UseTls
        $client.UseDefaultCredentials = $settings.WindowsLogin
        $client.Timeout = 60000
        $client.Send($message)
    } finally {
        [Net.ServicePointManager]::ServerCertificateValidationCallback = $accept
        $message.Dispose(); $client.Dispose()
    }
}
if ($Debug) {
    try { $mail = Get-MailSettings }
    catch { Write-Host "Nothing was done: $($_.Exception.Message)." -ForegroundColor Red; return }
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
Write-Host 'Two questions first. Press Enter for no.' -ForegroundColor Yellow
$mayCheck = Ask '1. Where the scan service answers again: save that in the portal, and start one test scan that is cancelled at once?'
$mayPlan  = Ask '2. Make a new DHCP count and the reservation plan? This takes a few minutes and changes nothing on the DHCP server'
$started = Get-Date

$report.Add('To-do report')
$report.Add('Generated : ' + $started.ToString('yyyy-MM-dd HH:mm'))
$report.Add("Script    : $Version")
$report.Add("Answers   : check=$mayCheck plan=$mayPlan")

# ---- 1. Offline printers --------------------------------------------------------------
Title '1. Printers marked offline'
foreach ($id in $Offline) {
    $n = $real[$id]
    if (-not $devices.ContainsKey([string]$n)) { Say $id 'is no longer in the portal' 'Green'; continue }
    if (Test-DeviceAlive $n) { Say $id "ANSWERS AGAIN, $(Get-AddressState $n)" 'Green' }
    else {
        Say $id "no answer, $(Get-AddressState $n)" 'Yellow'
        Add-ByHand $id 'Offline: ask the branch if it is there and on, and which address its panel shows.'
    }
}

# ---- 2. Scan service ------------------------------------------------------------------
Title '2. Printers that do not scan'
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

foreach ($id in $WrongType) {
    $n = [string]$real[$id]
    if (-not $devices.ContainsKey($n)) { Say $id 'is no longer in the portal' 'Green'; continue }
    if ([string]$devices[$n].protocol -like 'escl*') { Say $id 'the portal has it as a scanner now' 'Green'; continue }
    if (-not (Test-DeviceAlive $n)) { Say $id "no answer, $(Get-AddressState $n)" 'Yellow'; Add-ByHand $id 'Does not answer: look at the printer.'; continue }
    $code = Get-ScanService "https://$n"
    if ($code -ne 200) { $code = [Math]::Max($code, (Get-ScanService "http://$n")) }
    if ($code -eq 200) { $again.Add($id); Say $id 'SCAN SERVICE IS ON, but the portal has it as print only' 'Green' }
    else               { Say $id "saved as print only, scan service off (answer $code)" 'Yellow'; Add-ByHand $id 'Saved as print only, but this model can scan: switch AirPrint / eSCL scanning on in its web page.' }
}

# ---- 3. A computer where a printer should be ------------------------------------------
Title '3. A Windows computer answers instead of the printer'
foreach ($id in $Computer) {
    $n  = [string]$real[$id]
    if (-not $devices.ContainsKey($n)) { Say $id 'is no longer in the portal' 'Green'; continue }
    $ip = Get-Address $n
    if ($ip -eq '') { Say $id 'has no DNS address' 'Yellow'; Add-ByHand $id 'No DNS address: is this printer still there?'; continue }
    $lease = Get-Lease $ip
    $pc    = [string]$lease.HostName
    if ($pc) { $learn.Add(@($pc, 'PC')); $learn.Add(@(($pc -split '\.')[0], 'PC')) }
    if (Test-TcpPort $n 9100) { Say $id "a printer answers now (print port is open), $(Get-AddressState $n)" 'Green' }
    else {
        Say $id "still no printer (print port is closed), name in DHCP: $(if ($pc) { $pc } else { 'none' }), $(Get-AddressState $n)" 'Yellow'
        Add-ByHand $id 'A computer has this address, and the DHCP reservation is for that computer. Ask the branch where the printer is, and which address and MAC address its panel shows.'
    }
}

# ---- 4. Toner and tasks ---------------------------------------------------------------
Title '4. Toner and open tasks'
foreach ($id in $Toner) {
    $d = $devices[[string]$real[$id]]
    if (-not $d) { Say $id 'is no longer in the portal' 'Green'; continue }
    $level = $d.snmp.tonerLevel
    if ($level -eq $null) { Say $id 'toner: no value in the portal' 'Yellow'; continue }
    Say $id "toner $level %, read $($d.lastSeen)" $(if ([int]$level -le 10) { 'Yellow' } else { 'Green' })
    if ([int]$level -le 10) { Add-ByHand $id 'Replace the toner.' }
}
$tasks = @(); $taskText = ''
try {
    $tasks = @((Read-DataFile (Join-Path $appData 'dns-tasks.json')) | ConvertFrom-Json | ForEach-Object { $_ })
    $taskText = [string]$tasks.Count
} catch { $taskText = "not readable: $($_.Exception.Message)" }
Say '' "open DNS and DHCP tasks in the portal: $taskText"
if ($tasks.Count -gt 0) { Add-ByHand '' 'Admin > DNS & DHCP Tasks: press Check DNS, then Dismiss when it is found.' }

# ---- 5. Server ------------------------------------------------------------------------
Title '5. Server'
$copies = @(Get-ChildItem (Join-Path $appData 'Backups') -Directory -ErrorAction SilentlyContinue | Sort-Object Name)
Say '' "daily data copies: $($copies.Count), newest $(@($copies | Select-Object -Last 1).Name)"
$asked = 'never seen in the newest web server logs'
foreach ($f in @(Get-ChildItem 'C:\inetpub\logs\LogFiles\W3SVC*\u_ex*.log' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 3)) {
    $hit = @(Get-Content $f.FullName -Tail 30000 -ErrorAction SilentlyContinue | Where-Object { $_ -match '/status\.aspx ' })
    if ($hit.Count -gt 0) {
        $p = $hit[-1] -split ' '
        $asked = "$($hit.Count) times in that log, last $($p[0]) $($p[1]) UTC, answer $(@($hit[-1] | Select-String ' ([1-5]\d\d) \d+ \d+ \d+').Matches.Groups[1].Value)"
        break
    }
}
Say '' "status page for PRTG was asked: $asked"

# ---- 6. Check again and test ----------------------------------------------------------
Title '6. Check again and test a scan'
if (-not $mayCheck) { Say '' "not done (your answer was no). Scan service is on at: $(if ($again.Count) { $again -join ', ' } else { 'none' })" }
else {
    foreach ($id in $again) {
        if ([string]$devices[[string]$real[$id]].protocol -notlike 'escl*') {
            Say $id 'the portal checks it again:'
            Add-Output (Invoke-PortalScript 'Discover-Scanners.ps1' @{ NameFilter = $real[$id]; ForceEsclProbe = $true } | Select-Object -Last 25)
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

# ---- 7. DHCP --------------------------------------------------------------------------
Title '7. DHCP'
# A new reservation shows as unused until the printer asks for its address again.
$used = @(); $unused = @(); $unknown = @()
foreach ($id in $Reserved) {
    $lease = Get-Lease (Get-Address ([string]$real[$id]))
    if (-not $lease)                                    { $unknown += $id }
    elseif ($lease.AddressState -eq 'ActiveReservation') { $used += $id }
    else                                                { $unused += $id }
}
Say '' "new reservations of 30 December, in use: $($used.Count) of $($Reserved.Count)"
if ($unused.Count)  { Say '' "not used yet: $($unused -join ', ')" 'Yellow' }
if ($unknown.Count) { Say '' "no DHCP record found: $($unknown -join ', ')" 'Yellow' }
foreach ($id in $ToReserve) {
    $n = [string]$real[$id]
    if (-not $devices.ContainsKey($n)) { Say $id 'is no longer in the portal' 'Green'; continue }
    $state = Get-AddressState $n
    if ($state -match 'Reservation') { Say $id "has its reservation now, $state" 'Green' }
    else                             { Say $id "no reservation yet, $state" 'Yellow' }
}
if (-not $mayPlan) { Say '' 'count and plan: not done (your answer was no)' }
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
    # The DHCP scripts print branch numbers and the first half of the addresses.
    $told = @($report | ForEach-Object { $_ -replace '(?i)\bbranch(es)?\s+\d+', 'branch (hidden)' -replace '\b\d{1,3}\.\d{1,3}\.(?=[^\d\s]|\s|$)', 'x.x.' })
    $lines = @(Remove-AnonFreeText $told | ForEach-Object { Protect-AnonText $ctx $_ })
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
    if ($Debug) {
        # The to-do part is the text of the mail, the whole report is the attachment.
        $end = $text.IndexOf('PrintScanCentral anonymised debug export')
        try {
            Send-Report $mail $out $(if ($end -gt 0) { $text.Substring(0, $end) } else { 'The report is attached.' })
            Write-Host "Mailed to $($mail.To -join ', ') through $($mail.Server). A copy is here: $out" -ForegroundColor Green
        } catch {
            $why = $_.Exception; while ($why.InnerException) { $why = $why.InnerException }
            Write-Host "NOT MAILED: $($why.Message)" -ForegroundColor Red
            Write-Host 'If it says relay or access denied: put your work address in To, or set WindowsLogin to $true in todo.psd1.' -ForegroundColor Yellow
            Write-Host "Send this file yourself: $out" -ForegroundColor Yellow
        }
    } else { Write-Host "Send this file: $out" -ForegroundColor Green }
    Write-Host 'Do not send a photo or a copy of this window: it shows the real names.' -ForegroundColor Yellow
} catch {
    Write-Host "NO REPORT was written: $($_.Exception.Message)" -ForegroundColor Red
}
