<#
.SYNOPSIS
    FGM MM Autopilot-Setup: registriert diesen PC in Windows Autopilot (Intune).

.DESCRIPTION
    Wird normalerweise über den Einzeiler gestartet:

        irm https://setup.fgm-mm.de/go.ps1 | iex

    Ablauf:
      1. Vorbereitung   - Adminrechte, Umgebung (OOBE / Desktop), Windows-Edition
      2. Netzwerk       - Verbindung zu Microsoft prüfen, Systemuhr korrigieren
      3. Hardware-Hash  - Seriennummer + Hash auslesen, CSV-Sicherung (lokal + USB)
      4. Anmeldung      - Entra-Admin per Gerätecode (Fallback: interaktiv)
      5. Registrierung  - Import in Autopilot (idempotent, erkennt Duplikate)
      6. Profil         - auf Zuweisung des Autopilot-Profils warten
      Abschluss         - OOBE: Neustart  |  Desktop: "PC zurücksetzen" starten

    Das Skript braucht keine zusätzlichen PowerShell-Module. Nur wenn die
    Gerätecode-Anmeldung blockiert ist, wird Microsoft.Graph.Authentication
    nachinstalliert und interaktiv angemeldet.

.NOTES
    Pflege: IT, F/G/M Mettchen Müller GmbH & Co. KG
    Quelle: https://setup.fgm-mm.de/autopilot.ps1
#>
[CmdletBinding()]
param(
    # Group Tag für das Autopilot-Gerät (leer = Standard aus $Config).
    [string]$GroupTag,

    # Anmeldeverfahren. DeviceCode = Code am Handy eingeben (Standard, keine Module nötig).
    [ValidateSet('DeviceCode', 'Interactive')]
    [string]$AuthMethod = 'DeviceCode',

    # Wie lange maximal auf die Profilzuweisung gewartet wird.
    [int]$ProfileTimeoutMinutes = 0,

    # Nur Hash auslesen und als CSV sichern, nichts hochladen.
    [switch]$OfflineOnly,

    # Nicht auf die Profilzuweisung warten.
    [switch]$SkipProfileWait,

    # Am Ende keinen Neustart / Reset anbieten.
    [switch]$NoRestart,

    # Testlauf: alles prüfen und anmelden, aber NICHTS in Intune ändern, nicht warten, nicht neu starten.
    [switch]$DryRun
)

# =============================================================================
#  KONFIGURATION  (hier anpassen)
# =============================================================================
$Config = [ordered]@{
    # Tenant: 'organizations' = jedes Geschäftskonto. Besser: Tenant-ID (GUID) eintragen,
    # dann können sich nur Konten aus dem FGM-MM-Tenant anmelden.
    TenantId              = 'organizations'

    # Optional: erwartete Tenant-ID (GUID). Wenn gesetzt, bricht das Skript ab, falls
    # sich jemand mit einem Konto aus einem anderen Tenant anmeldet.
    ExpectedTenantId      = ''

    # Öffentliche Client-App für die Anmeldung. Standard: "Microsoft Graph Command Line Tools"
    # (dieselbe App, die Get-WindowsAutopilotInfo -Online benutzt).
    # Empfehlung: eigene App-Registrierung (Public Client, Device Code erlaubt) eintragen.
    ClientId              = '14d82eec-204b-4c2f-b7e8-296a70dab67e'

    # Standard-Group-Tag (leer = keiner)
    GroupTag              = ''

    # Maximale Wartezeit auf die Profilzuweisung in Minuten
    ProfileTimeoutMinutes = 30

    # Arbeits-/Logverzeichnis
    WorkDir               = (Join-Path $env:ProgramData 'FGM-Autopilot')

    # Text, der bei Fehlern angezeigt wird
    SupportHint           = 'Bitte Screenshot machen und an die IT schicken.'

    # Adresse der Setup-Seite (für Hinweise)
    SetupUrl              = 'https://setup.fgm-mm.de'
}
# =============================================================================

$ScriptVersion = '2026.12.08-7'   # bei jeder Änderung hochzählen - wird im Banner und Protokoll angezeigt

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'   # macht Invoke-WebRequest in PS 5.1 deutlich schneller

if (-not $GroupTag)              { $GroupTag = $Config.GroupTag }
if ($ProfileTimeoutMinutes -le 0) { $ProfileTimeoutMinutes = $Config.ProfileTimeoutMinutes }

$Script:GraphBase   = 'https://graph.microsoft.com/beta'
$Script:GraphScope  = 'https://graph.microsoft.com/DeviceManagementServiceConfig.ReadWrite.All offline_access'
$Script:Auth        = @{ AccessToken = $null; RefreshToken = $null; ExpiresAt = [datetime]::MinValue; Method = $null; Refresher = $null }
$Script:TotalSteps  = 6
$Script:CsvPaths    = @()
$Script:LogFile     = $null

# =============================================================================
#  Ausgabe-Helfer
# =============================================================================
function Write-Line { param([string]$Text = '', [ConsoleColor]$Color = 'Gray') Write-Host $Text -ForegroundColor $Color }

function Write-Banner {
    Clear-Host
    Write-Host ''
    Write-Host '   ███████╗ ██████╗ ███╗   ███╗   ███╗   ███╗███╗   ███╗' -ForegroundColor Cyan
    Write-Host '   ██╔════╝██╔════╝ ████╗ ████║   ████╗ ████║████╗ ████║' -ForegroundColor Cyan
    Write-Host '   █████╗  ██║  ███╗██╔████╔██║   ██╔████╔██║██╔████╔██║' -ForegroundColor Cyan
    Write-Host '   ██╔══╝  ██║   ██║██║╚██╔╝██║   ██║╚██╔╝██║██║╚██╔╝██║' -ForegroundColor Cyan
    Write-Host '   ██║     ╚██████╔╝██║ ╚═╝ ██║   ██║ ╚═╝ ██║██║ ╚═╝ ██║' -ForegroundColor Cyan
    Write-Host '   ╚═╝      ╚═════╝ ╚═╝     ╚═╝   ╚═╝     ╚═╝╚═╝     ╚═╝' -ForegroundColor Cyan
    Write-Host ''
    Write-Host '   Geräte-Setup  ·  Windows Autopilot Registrierung' -ForegroundColor White -NoNewline
    Write-Host ("   v{0}" -f $ScriptVersion) -ForegroundColor DarkGray
    Write-Host '   ──────────────────────────────────────────────────────' -ForegroundColor DarkGray
    Write-Host ''
}

function Write-Step {
    param([int]$Number, [string]$Title)
    Write-Host ''
    Write-Host ("  [{0}/{1}] " -f $Number, $Script:TotalSteps) -ForegroundColor Cyan -NoNewline
    Write-Host $Title -ForegroundColor White
}
function Write-Ok   { param([string]$Text) Write-Host '        [OK] ' -ForegroundColor Green  -NoNewline; Write-Host $Text }
function Write-Info { param([string]$Text) Write-Host '        ···  ' -ForegroundColor DarkGray -NoNewline; Write-Host $Text -ForegroundColor Gray }
function Write-Warn { param([string]$Text) Write-Host '        [!]  ' -ForegroundColor Yellow -NoNewline; Write-Host $Text -ForegroundColor Yellow }
function Write-Bad  { param([string]$Text) Write-Host '        [X]  ' -ForegroundColor Red    -NoNewline; Write-Host $Text -ForegroundColor Red }

function Write-Box {
    param([string[]]$Lines, [ConsoleColor]$Color = 'Yellow')
    $width = ($Lines | Measure-Object -Property Length -Maximum).Maximum + 4
    Write-Host ''
    Write-Host ('   ╔' + ('═' * $width) + '╗') -ForegroundColor $Color
    foreach ($l in $Lines) { Write-Host ('   ║  ' + $l.PadRight($width - 2) + '║') -ForegroundColor $Color }
    Write-Host ('   ╚' + ('═' * $width) + '╝') -ForegroundColor $Color
    Write-Host ''
}

function Read-YesNo {
    param([string]$Question, [bool]$Default = $true)
    $hint = if ($Default) { '[J/n]' } else { '[j/N]' }
    Clear-KeyBuffer
    while ($true) {
        $a = Read-Host ("        {0} {1}" -f $Question, $hint)
        if ([string]::IsNullOrWhiteSpace($a)) { return $Default }
        switch -Regex ($a.Trim()) {
            '^(j|ja|y|yes)$' { return $true }
            '^(n|nein|no)$'  { return $false }
        }
    }
}

# Verwirft Tastendrücke, die noch im Puffer stehen (z.B. vom Einfügen des Befehls),
# damit sie keine Abfrage ungewollt auslösen.
function Clear-KeyBuffer {
    try { while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) } } catch { }
}

# Wartet $Seconds Sekunden; gibt die gedrückte Taste zurück (sonst $null).
function Wait-OrKey {
    param([int]$Seconds)
    $end = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $end) {
        try {
            if ([Console]::KeyAvailable) {
                $k = [Console]::ReadKey($true)
                return $k
            }
        } catch { }
        Start-Sleep -Milliseconds 250
    }
    return $null
}

# =============================================================================
#  Fehlerbehandlung
# =============================================================================
# Bekannte Fehler werden als Exception mit Data['Fgm'] = $true geworfen (keine PS-Klassen,
# damit das Skript auch als In-Memory-Scriptblock zuverlässig läuft).
function Stop-WithError {
    param([string]$Message, [string[]]$Hints = @())
    $ex = New-Object System.Exception $Message
    $ex.Data['Fgm'] = $true
    $ex.Data['FgmHints'] = $Hints
    throw $ex
}
function Test-FgmError { param($Exception) return ($Exception -and $Exception.Data -and $Exception.Data['Fgm']) }

# =============================================================================
#  Schritt 1: Vorbereitung
# =============================================================================
function Test-IsAdmin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        return ([Security.Principal.WindowsPrincipal]$id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { return $false }
}

function Test-IsOobe {
    # Während des Windows-Setups (OOBE) läuft die Konsole als defaultuser0 bzw. SYSTEM
    # und die Setup-Flags in der Registry sind gesetzt.
    try {
        $setup = Get-ItemProperty -Path 'HKLM:\SYSTEM\Setup' -ErrorAction SilentlyContinue
        if ($setup.OOBEInProgress -eq 1 -or $setup.SystemSetupInProgress -eq 1) { return $true }
    } catch { }
    if ($env:USERNAME -match '^defaultuser\d+$') { return $true }
    try {
        if (Get-Process -Name 'CloudExperienceHostBroker', 'msoobe' -ErrorAction SilentlyContinue) {
            if (-not (Get-Process -Name explorer -ErrorAction SilentlyContinue)) { return $true }
        }
    } catch { }
    return $false
}

# Verhindert Standby/Bildschirmabschaltung während das Skript läuft (Laptops im Akkubetrieb)
function Set-KeepAwake {
    param([bool]$On)
    try {
        if (-not ('Fgm.Power' -as [type])) {
            Add-Type -Namespace Fgm -Name Power -ErrorAction Stop -MemberDefinition `
                '[System.Runtime.InteropServices.DllImport("kernel32.dll")] public static extern uint SetThreadExecutionState(uint esFlags);'
        }
        # ES_CONTINUOUS (0x80000000) | ES_SYSTEM_REQUIRED (0x1) | ES_DISPLAY_REQUIRED (0x2)
        $flags = if ($On) { [Convert]::ToUInt32('80000003', 16) } else { [Convert]::ToUInt32('80000000', 16) }
        [void](('Fgm.Power' -as [type])::SetThreadExecutionState($flags))
    } catch { }
}

function Initialize-Environment {
    Write-Step 1 'Vorbereitung'

    if (-not (Test-IsAdmin)) {
        Stop-WithError 'Das Skript läuft ohne Administratorrechte.' @(
            'Im Windows-Setup: Umschalt+F10 drücken, "powershell" eingeben, dann den Befehl erneut eingeben.',
            'Am Desktop: Rechtsklick auf Start > "Terminal (Administrator)" öffnen und den Befehl dort einfügen.'
        )
    }
    Write-Ok 'Administratorrechte vorhanden'

    try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction SilentlyContinue } catch { }

    # TLS 1.2 (+1.3, falls verfügbar) erzwingen - PS 5.1 nutzt sonst teils veraltete Protokolle
    try {
        $proto = [Net.SecurityProtocolType]::Tls12
        try { $proto = $proto -bor [Net.SecurityProtocolType]::Tls13 } catch { }
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor $proto
    } catch { }
    # Systemproxy inkl. Anmeldedaten verwenden (falls vorhanden)
    try { [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials } catch { }

    New-Item -ItemType Directory -Path $Config.WorkDir -Force | Out-Null
    $Script:LogFile = Join-Path $Config.WorkDir ("log_{0:yyyyMMdd_HHmmss}.txt" -f (Get-Date))
    try { Start-Transcript -Path $Script:LogFile -Force | Out-Null; Write-Info "Protokoll: $($Script:LogFile)" } catch { }
    Write-Info "Skript-Version: $ScriptVersion"
    Set-KeepAwake $true
    if ($DryRun) { Write-Warn 'TESTLAUF (-DryRun): In Intune wird nichts verändert, kein Neustart/Reset.' }

    $Script:IsOobe = Test-IsOobe
    if ($Script:IsOobe) { Write-Ok 'Modus: Windows-Setup (OOBE) - am Ende wird neu gestartet' }
    else                { Write-Ok 'Modus: Windows-Desktop - am Ende wird "PC zurücksetzen" angeboten'; Show-LocalJoinState }

    # Windows-Edition prüfen (Home unterstützt kein Entra Join / Autopilot)
    try {
        $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
        $edition = $cv.EditionID
        $build = '{0}.{1}' -f $cv.CurrentBuildNumber, $cv.UBR
        Write-Info ("Windows-Edition: {0} (Build {1})" -f $edition, $build)
        if ($edition -match 'Core|Home') {
            Write-Warn 'Auf diesem PC ist Windows HOME installiert.'
            Write-Warn 'Autopilot / Entra-Join funktioniert nur mit Pro, Enterprise oder Education.'
            Write-Warn 'Die Registrierung ist trotzdem möglich, das Setup wird aber ohne Upgrade scheitern.'
            if (-not (Read-YesNo 'Trotzdem fortfahren?' $false)) { Stop-WithError 'Abgebrochen: Windows Home.' @('PC mit Windows Pro neu installieren oder Lieferanten kontaktieren.') }
        }
    } catch { Write-Info 'Windows-Edition konnte nicht ermittelt werden.' }

    # Hinweis, falls bereits ein Autopilot-Profil (evtl. vom Vorbesitzer) zwischengespeichert ist
    try {
        $ap = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Provisioning\Diagnostics\Autopilot' -ErrorAction SilentlyContinue
        if ($ap -and $ap.CloudAssignedTenantDomain) {
            $Script:CachedTenantDomain = $ap.CloudAssignedTenantDomain
            $Script:CachedTenantId     = $ap.CloudAssignedTenantId
            Write-Info ("Zwischengespeichertes Autopilot-Profil gefunden: {0}" -f $ap.CloudAssignedTenantDomain)
        }
    } catch { }
}

# =============================================================================
#  Schritt 2: Netzwerk & Uhrzeit
# =============================================================================
function Get-HttpStatusCode {
    param($ErrorRecord)
    try {
        $r = $ErrorRecord.Exception.Response
        if ($r -and $r.StatusCode) { return [int]$r.StatusCode }
    } catch { }
    return 0
}

# Kompletter Fehlertext inkl. innerer Exceptions (dort steht z.B. der eigentliche TLS-/DNS-Fehler)
function Get-ExceptionText {
    param($Exception)
    $msgs = @()
    $e = $Exception
    while ($e) { $msgs += $e.Message; $e = $e.InnerException }
    return (($msgs | Where-Object { $_ } | Select-Object -Unique) -join ' -> ')
}

# HTTP-Date (RFC 1123) kulturunabhängig parsen. [datetime]::Parse scheitert auf deutschem
# Windows an "Tue, 08 Dec 2026 ..." - deshalb immer InvariantCulture.
function ConvertFrom-HttpDate {
    param($Value)
    if ($Value -is [array]) { $Value = $Value[0] }
    if (-not $Value) { return $null }
    $s   = "$Value".Trim()
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $sty = [Globalization.DateTimeStyles]::AssumeUniversal
    foreach ($fmt in @('r', 'ddd, d MMM yyyy HH:mm:ss \G\M\T')) {
        try { return [DateTimeOffset]::ParseExact($s, $fmt, $inv, $sty).UtcDateTime } catch { }
    }
    try { return [DateTimeOffset]::Parse($s, $inv, $sty).UtcDateTime } catch { }
    return $null
}

# Serverzeit aus einer Antwort lesen (PS 5.1 HttpWebResponse, PS 7 HttpResponseMessage, Invoke-WebRequest-Ergebnis)
function Get-ResponseDate {
    param($Response)
    if (-not $Response) { return $null }
    try {
        if ($Response -is [System.Net.HttpWebResponse]) { return ConvertFrom-HttpDate $Response.Headers['Date'] }
        if ($Response.GetType().FullName -eq 'System.Net.Http.HttpResponseMessage') {
            $d = $Response.Headers.Date
            if ($d) { return ([DateTimeOffset]$d).UtcDateTime }
            return $null
        }
        return ConvertFrom-HttpDate $Response.Headers['Date']
    } catch { return $null }
}

# Prüft eine URL. Reachable = irgendeine HTTP-Antwort kam zurück (auch 4xx), Ok = 2xx.
function Invoke-Probe {
    param([string]$Url, [int]$TimeoutSec = 15)
    $r = [ordered]@{ Reachable = $false; Ok = $false; Utc = $null; Content = $null; Error = $null }
    try {
        $resp = Invoke-WebRequest -Uri $Url -UseBasicParsing -TimeoutSec $TimeoutSec -ErrorAction Stop
        $r.Reachable = $true
        $r.Ok        = $true
        $r.Utc       = Get-ResponseDate $resp
        $c = $resp.Content
        if ($c -is [byte[]]) { $c = [Text.Encoding]::UTF8.GetString($c) }
        $r.Content   = "$c"
    } catch {
        $r.Error = Get-ExceptionText $_.Exception
        $resp = $null
        try { $resp = $_.Exception.Response } catch { }
        if ($resp) { $r.Reachable = $true; $r.Utc = Get-ResponseDate $resp }
    }
    return [pscustomobject]$r
}

# Systemuhr stellen, wenn sie mehr als 5 Minuten abweicht. Gibt $true zurück, wenn korrigiert wurde.
function Sync-Clock {
    param($ServerUtc, [string]$Source)
    if (-not $ServerUtc) { return $false }
    $skew = [math]::Abs(([datetime]::UtcNow - $ServerUtc).TotalMinutes)
    if ($skew -le 5) { return $false }
    Write-Warn ("Systemuhr weicht um {0:N0} Minuten ab - wird korrigiert (Quelle: {1})." -f $skew, $Source)
    try {
        Set-Date -Date $ServerUtc.ToLocalTime() -ErrorAction Stop | Out-Null
        Write-Ok ("Uhrzeit gesetzt: {0:dd.MM.yyyy HH:mm}" -f (Get-Date))
    } catch {
        Write-Warn "Uhrzeit konnte nicht gesetzt werden: $($_.Exception.Message)"
    }
    # Zusätzlich Zeitdienst anstoßen (best effort, blockiert nicht)
    try { Start-Service -Name w32time -ErrorAction SilentlyContinue } catch { }
    try { Start-Process -FilePath w32tm.exe -ArgumentList '/resync', '/force' -WindowStyle Hidden -ErrorAction SilentlyContinue } catch { }
    return $true
}

function Test-Connectivity {
    Write-Step 2 'Netzwerk & Uhrzeit'

    $httpsTargets = [ordered]@{
        'login.microsoftonline.com' = 'https://login.microsoftonline.com/common/discovery/instance?api-version=1.1&authorization_endpoint=https://login.microsoftonline.com/common/oauth2/v2.0/authorize'
        'graph.microsoft.com'       = 'https://graph.microsoft.com/v1.0/$metadata'
    }

    $round = 0
    while ($true) {
        $round++

        # 1) Klartext-HTTP (Windows-Verbindungstest): funktioniert auch bei völlig falscher Uhr,
        #    liefert die Uhrzeit und erkennt Anmeldeseiten (Gast-WLAN / Captive Portal).
        $plain   = Invoke-Probe -Url 'http://www.msftconnecttest.com/connecttest.txt'
        $captive = $plain.Ok -and ($plain.Content.Trim() -ne 'Microsoft Connect Test')
        if ($plain.Reachable -and -not $captive) { [void](Sync-Clock -ServerUtc $plain.Utc -Source 'HTTP') }

        # 2) HTTPS zu den Diensten, die wirklich gebraucht werden
        $failed   = @()
        $httpsUtc = $null
        foreach ($name in $httpsTargets.Keys) {
            $p = Invoke-Probe -Url $httpsTargets[$name]
            if ($p.Reachable) { if (-not $httpsUtc) { $httpsUtc = $p.Utc } }
            else { $failed += [pscustomobject]@{ Name = $name; Error = $p.Error } }
        }

        if ($failed.Count -eq 0) {
            Write-Ok 'Microsoft-Dienste erreichbar'
            if (-not (Sync-Clock -ServerUtc $httpsUtc -Source 'HTTPS')) {
                Write-Ok ("Systemuhr korrekt ({0:dd.MM.yyyy HH:mm})" -f (Get-Date))
            }
            return
        }

        if ($round -le 3) {
            Write-Info "Microsoft noch nicht erreichbar - neuer Versuch in 5 Sekunden ($round/3) ..."
            Start-Sleep -Seconds 5
            continue
        }

        Write-Bad ('Keine Verbindung zu: ' + (($failed | ForEach-Object { $_.Name }) -join ', '))
        foreach ($f in $failed) { Write-Info ("  {0}: {1}" -f $f.Name, $f.Error) }
        if ($captive) {
            Write-Warn 'Das Netzwerk leitet auf eine Anmeldeseite um (Gast-WLAN / Hotspot).'
            Write-Info '  -> LAN-Kabel oder ein anderes Netzwerk verwenden.'
        } elseif ($plain.Ok) {
            Write-Warn 'Internet funktioniert, aber HTTPS zu Microsoft nicht.'
            Write-Info '  -> Firewall/Proxy mit TLS-Inspection? Datum/Uhrzeit im BIOS prüfen.'
        } else {
            Write-Info 'Mögliche Lösungen:'
            Write-Info '  - LAN-Kabel einstecken (am einfachsten)'
            Write-Info '  - Im Setup-Fenster (hinter diesem Fenster) bis zum WLAN-Schritt gehen und verbinden'
            Write-Info '  - Gast-/Hotspot-Netze mit Anmeldeseite funktionieren NICHT'
        }
        if (-not (Read-YesNo 'Erneut prüfen?' $true)) {
            Stop-WithError 'Keine Netzwerkverbindung zu Microsoft.' @('PC mit dem Internet verbinden und Skript erneut starten.')
        }
        $round = 0
    }
}

# =============================================================================
#  Schritt 3: Hardware-Hash
# =============================================================================
function Get-DeviceInfo {
    Write-Step 3 'Hardware-Hash auslesen'

    $bios = $null; $cs = $null
    try { $bios = Get-CimInstance -ClassName Win32_BIOS } catch { }
    try { $cs   = Get-CimInstance -ClassName Win32_ComputerSystem } catch { }

    $serial = if ($bios) { "$($bios.SerialNumber)".Trim() } else { '' }
    $info = [ordered]@{
        Serial       = $serial
        Manufacturer = if ($cs) { "$($cs.Manufacturer)".Trim() } else { '' }
        Model        = if ($cs) { "$($cs.Model)".Trim() } else { '' }
        Hash         = $null
        SerialTrusted = $false
    }

    # Hardware-Hash über die MDM-WMI-Bridge (wie Get-WindowsAutopilotInfo)
    for ($i = 1; $i -le 5 -and -not $info.Hash; $i++) {
        try {
            $dd = Get-CimInstance -Namespace 'root/cimv2/mdm/dmmap' -ClassName 'MDM_DevDetail_Ext01' `
                    -Filter "InstanceID='Ext' AND ParentID='./DevDetail'" -OperationTimeoutSec 60
            if ($dd -and $dd.DeviceHardwareData) { $info.Hash = $dd.DeviceHardwareData }
        } catch {
            Write-Info "Hash-Abfrage (CIM) Versuch $i fehlgeschlagen: $($_.Exception.Message)"
        }
        # Fallback: klassisches WMI (nur Windows PowerShell 5.1)
        if (-not $info.Hash -and (Get-Command -Name Get-WmiObject -ErrorAction SilentlyContinue)) {
            try {
                $dd = Get-WmiObject -Namespace 'root/cimv2/mdm/dmmap' -Class 'MDM_DevDetail_Ext01' `
                        -Filter "InstanceID='Ext' AND ParentID='./DevDetail'" -ErrorAction Stop
                if ($dd -and $dd.DeviceHardwareData) { $info.Hash = $dd.DeviceHardwareData }
            } catch { }
        }
        # Plausibilität: der Hash ist Base64 und mehrere KB groß
        if ($info.Hash) {
            $valid = $false
            try { $valid = ([Convert]::FromBase64String($info.Hash).Length -gt 1000) } catch { }
            if (-not $valid) { Write-Info "Hash-Abfrage Versuch ${i}: Ergebnis unplausibel, neuer Versuch."; $info.Hash = $null }
        }
        if (-not $info.Hash) { Start-Sleep -Seconds (3 * $i) }
    }

    if (-not $info.Hash) {
        Stop-WithError 'Der Hardware-Hash konnte nicht ausgelesen werden.' @(
            'PC einmal neu starten und das Skript erneut ausführen.',
            'Prüfen, ob Windows Pro/Enterprise installiert ist.',
            'Bei VMs: TPM / vTPM aktivieren.'
        )
    }

    Write-Ok ("Gerät: {0} {1}" -f $info.Manufacturer, $info.Model)
    Save-HashCsv -Info $info
    # Generische Platzhalter-Seriennummern (White-Label-Mainboards) sind nicht eindeutig
    $info.SerialTrusted = [bool]($info.Serial -and $info.Serial.Length -ge 4 -and
        $info.Serial -notmatch 'O\.?E\.?M|Default|System Serial|To be filled|Not Specified|Not Available|Not Applicable|None|Chassis Serial|^0+$|^1234567')
    if (-not $info.SerialTrusted) {
        Write-Warn "Seriennummer ungewöhnlich: '$($info.Serial)' - nicht eindeutig."
        Write-Warn 'Die Registrierung ist möglich, das Gerät ist in Intune aber schwer zuzuordnen.'
        if (-not (Read-YesNo 'Trotzdem fortfahren?' $false)) {
            Stop-WithError 'Abgebrochen: keine eindeutige Seriennummer.' @('Gerät an die IT geben. Die CSV-Sicherung wurde trotzdem erstellt.')
        }
    } else {
        Write-Ok ("Seriennummer: {0}" -f $info.Serial)
    }
    Write-Ok ("Hardware-Hash ausgelesen ({0:N0} Zeichen)" -f $info.Hash.Length)
    return $info
}

function Save-HashCsv {
    param($Info)
    $safeSerial = ($Info.Serial -replace '[^A-Za-z0-9_-]', '_')
    if (-not $safeSerial) { $safeSerial = $env:COMPUTERNAME }
    $fileName = "Autopilot_$safeSerial.csv"

    # Format wie Get-WindowsAutopilotInfo (Intune-Import-kompatibel, ASCII, ohne Anführungszeichen)
    $lines = @('Device Serial Number,Windows Product ID,Hardware Hash,Group Tag')
    $lines += ('{0},,{1},{2}' -f $Info.Serial, $Info.Hash, $GroupTag)

    $targets = @($Config.WorkDir)
    # Zusätzlich auf alle USB-Sticks (Wechseldatenträger) schreiben
    try {
        Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=2' | ForEach-Object {
            $targets += (Join-Path ($_.DeviceID + '\') 'Autopilot')
        }
    } catch { }

    foreach ($t in $targets) {
        try {
            New-Item -ItemType Directory -Path $t -Force | Out-Null
            $p = Join-Path $t $fileName
            [IO.File]::WriteAllLines($p, $lines, [Text.Encoding]::ASCII)
            $Script:CsvPaths += $p
        } catch { }
    }
    if ($Script:CsvPaths.Count) {
        Write-Ok ("Sicherung (CSV) gespeichert: {0}" -f ($Script:CsvPaths -join ', '))
    } else {
        Write-Warn 'CSV-Sicherung konnte nicht geschrieben werden.'
    }
}

# =============================================================================
#  Schritt 4: Anmeldung
# =============================================================================
function ConvertFrom-Jwt {
    param([string]$Token)
    try {
        $p = $Token.Split('.')[1].Replace('-', '+').Replace('_', '/')
        switch ($p.Length % 4) { 2 { $p += '==' } 3 { $p += '=' } }
        return ([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($p)) | ConvertFrom-Json)
    } catch { return $null }
}

function Get-OAuthError {
    param($ErrorRecord)
    $raw = $ErrorRecord.ErrorDetails.Message
    if (-not $raw) {
        try {
            $s = $ErrorRecord.Exception.Response.GetResponseStream()
            $raw = (New-Object IO.StreamReader($s)).ReadToEnd()
        } catch { }
    }
    try { return ($raw | ConvertFrom-Json) } catch { return [pscustomobject]@{ error = 'unknown'; error_description = "$raw $($ErrorRecord.Exception.Message)" } }
}

function Set-TokenResponse {
    param($Response, [string]$Method)
    $Script:Auth.AccessToken  = $Response.access_token
    if ($Response.refresh_token) { $Script:Auth.RefreshToken = $Response.refresh_token }
    $Script:Auth.ExpiresAt    = (Get-Date).AddSeconds([int]$Response.expires_in - 300)
    $Script:Auth.Method       = $Method
}

# Code in die Zwischenablage kopieren und Anmeldeseite im Standardbrowser öffnen (nur am Desktop).
function Open-DeviceLogin {
    param([string]$Url, [string]$Code)
    $copied = $false
    try { Set-Clipboard -Value $Code -ErrorAction Stop; $copied = $true } catch { }
    if (-not $copied) { try { $Code | & (Join-Path $env:windir 'System32\clip.exe'); $copied = $true } catch { } }

    # Über explorer.exe starten: der Browser läuft dann als normaler Benutzer, nicht mit Adminrechten
    $opened = $false
    try { Start-Process -FilePath (Join-Path $env:windir 'explorer.exe') -ArgumentList "`"$Url`"" -ErrorAction Stop; $opened = $true } catch { }
    if (-not $opened) { try { Start-Process -FilePath $Url -ErrorAction Stop; $opened = $true } catch { } }
    if (-not $opened) { try { Start-Process -FilePath 'rundll32.exe' -ArgumentList 'url.dll,FileProtocolHandler', $Url -ErrorAction Stop; $opened = $true } catch { } }

    if ($copied) { Write-Ok 'Code in die Zwischenablage kopiert - im Browser mit Strg+V einfügen.' }
    else         { Write-Warn 'Code konnte nicht kopiert werden - bitte abtippen.' }
    if ($opened) { Write-Ok 'Browser geöffnet - dort mit dem Admin-Konto anmelden.' }
    else         { Write-Warn "Browser konnte nicht geöffnet werden - Adresse manuell öffnen: $Url" }
}

function Connect-DeviceCode {
    $tenant = $Config.TenantId
    $dc = $null
    for ($i = 1; $i -le 3 -and -not $dc; $i++) {
        try {
            $dc = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$tenant/oauth2/v2.0/devicecode" `
                    -Body @{ client_id = $Config.ClientId; scope = $Script:GraphScope } -TimeoutSec 30
        } catch {
            if ($i -eq 3) { throw }
            Start-Sleep -Seconds (2 * $i)
        }
    }

    Write-Host ''
    Write-Host '        Mit dem Entra-Admin-Konto anmelden:' -ForegroundColor White
    Write-Host ''
    Write-Host '        1. Am Handy oder einem anderen PC öffnen:  ' -NoNewline; Write-Host $dc.verification_uri -ForegroundColor Cyan
    Write-Host '        2. Diesen Code eingeben:'
    Write-Box -Lines @(('      {0}      ' -f $dc.user_code)) -Color Green
    Write-Host '        3. Mit dem Admin-Konto anmelden und bestätigen.'
    Write-Host ''
    if (-not $Script:IsOobe) {
        Write-Host '        [Enter] = Browser öffnen und Code in die Zwischenablage kopieren' -ForegroundColor Cyan
        Write-Host ''
    }
    Write-Host ("        Warte auf Anmeldung (Code gültig für {0} Minuten) ..." -f [int]($dc.expires_in / 60)) -ForegroundColor DarkGray

    $interval = [int]$dc.interval; if ($interval -lt 2) { $interval = 5 }
    $deadline = (Get-Date).AddSeconds([int]$dc.expires_in)
    Clear-KeyBuffer
    while ((Get-Date) -lt $deadline) {
        $key = Wait-OrKey -Seconds $interval
        if ($key -and $key.Key -eq 'Enter' -and -not $Script:IsOobe) {
            Open-DeviceLogin -Url $dc.verification_uri -Code $dc.user_code
            continue
        }
        try {
            $tok = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$tenant/oauth2/v2.0/token" -TimeoutSec 30 -Body @{
                grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
                client_id   = $Config.ClientId
                device_code = $dc.device_code
            }
            Set-TokenResponse -Response $tok -Method 'DeviceCode'
            return
        } catch {
            $err = Get-OAuthError $_
            switch ($err.error) {
                'authorization_pending' { continue }
                'slow_down'             { $interval += 5; continue }
                'expired_token'         { Stop-WithError 'Der Anmeldecode ist abgelaufen.' @('Skript erneut starten und den Code zügig eingeben.') }
                'authorization_declined'{ Stop-WithError 'Die Anmeldung wurde abgelehnt.' @() }
                'unknown' {
                    # Netzwerkfehler o.ä. - einfach weiter versuchen
                    Write-Info 'Verbindungsproblem beim Warten auf die Anmeldung - versuche weiter ...'
                    continue
                }
                default {
                    $desc = "$($err.error_description)".Split("`n")[0]
                    throw [System.InvalidOperationException]::new("Anmeldung fehlgeschlagen: $($err.error) - $desc")
                }
            }
        }
    }
    Stop-WithError 'Der Anmeldecode ist abgelaufen.' @('Skript erneut starten und den Code zügig eingeben.')
}

function Update-DeviceCodeToken {
    if (-not $Script:Auth.RefreshToken) { return $false }
    try {
        $tok = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$($Config.TenantId)/oauth2/v2.0/token" -TimeoutSec 30 -Body @{
            grant_type    = 'refresh_token'
            client_id     = $Config.ClientId
            refresh_token = $Script:Auth.RefreshToken
            scope         = $Script:GraphScope
        }
        Set-TokenResponse -Response $tok -Method 'DeviceCode'
        return $true
    } catch { return $false }
}

function Connect-Interactive {
    # Fallback: Microsoft Graph SDK (Anmeldefenster). Benötigt PowerShell Gallery.
    Write-Info 'Bereite interaktive Anmeldung vor (Modul Microsoft.Graph.Authentication) ...'
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
        try {
            if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' })) {
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force -Scope AllUsers | Out-Null
            }
            try { Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction SilentlyContinue } catch { }
            Install-Module -Name Microsoft.Graph.Authentication -Scope AllUsers -Force -AllowClobber -Repository PSGallery
        } catch {
            Stop-WithError "Modul konnte nicht installiert werden: $($_.Exception.Message)" @('Internetverbindung prüfen (powershellgallery.com muss erreichbar sein).')
        }
    }
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop

    $connect = @{ Scopes = @('DeviceManagementServiceConfig.ReadWrite.All'); NoWelcome = $true; ErrorAction = 'Stop' }
    if ($Config.TenantId -and $Config.TenantId -ne 'organizations') { $connect.TenantId = $Config.TenantId }
    if ($Config.ClientId) { $connect.ClientId = $Config.ClientId }
    Write-Info 'Es öffnet sich ein Anmeldefenster - mit dem Entra-Admin-Konto anmelden.'
    Connect-MgGraph @connect | Out-Null

    # Access Token aus dem SDK holen, damit der Rest des Skripts einheitlich per REST arbeitet
    $Script:Auth.Refresher = {
        $resp = Invoke-MgGraphRequest -Method GET -Uri "$($Script:GraphBase)/deviceManagement/windowsAutopilotDeviceIdentities?`$top=1" -OutputType HttpResponseMessage -ErrorAction Stop
        $Script:Auth.AccessToken = $resp.RequestMessage.Headers.Authorization.Parameter
        $Script:Auth.ExpiresAt   = (Get-Date).AddMinutes(30)
        $Script:Auth.Method      = 'Interactive'
    }
    & $Script:Auth.Refresher
}

function Connect-Admin {
    Write-Step 4 'Anmeldung (Entra-Admin)'

    $method = $AuthMethod
    if ($method -eq 'DeviceCode') {
        try {
            Connect-DeviceCode
        } catch {
            if (Test-FgmError $_.Exception) { throw }
            Write-Warn $_.Exception.Message
            Write-Warn 'Anmeldung per Gerätecode nicht möglich (evtl. durch Richtlinie blockiert).'
            if (Read-YesNo 'Stattdessen mit Anmeldefenster versuchen?' $true) { $method = 'Interactive' }
            else { Stop-WithError 'Anmeldung abgebrochen.' @() }
        }
    }
    if ($method -eq 'Interactive') { Connect-Interactive }

    $claims = ConvertFrom-Jwt $Script:Auth.AccessToken
    $who = if ($claims.upn) { $claims.upn } elseif ($claims.unique_name) { $claims.unique_name } else { $claims.name }
    Write-Ok ("Angemeldet als {0}" -f $who)
    $Script:TenantIdOfToken = $claims.tid

    if ($Config.ExpectedTenantId -and $claims.tid -and $claims.tid -ne $Config.ExpectedTenantId) {
        Stop-WithError "Falscher Tenant ($($claims.tid))." @('Mit einem FGM-MM-Admin-Konto anmelden.')
    }
    if ($claims.scp -and $claims.scp -notmatch 'DeviceManagementServiceConfig\.ReadWrite\.All') {
        Write-Warn 'Dem Token fehlt die Berechtigung DeviceManagementServiceConfig.ReadWrite.All - der Upload wird vermutlich scheitern.'
    }

    if ($Script:CachedTenantId -and $claims.tid -and $Script:CachedTenantId -ne $claims.tid) {
        Write-Warn ("Achtung: Dieser PC hat bereits ein Autopilot-Profil von '{0}' geladen." -f $Script:CachedTenantDomain)
        Write-Warn 'Das Gerät ist offenbar noch beim Vorbesitzer/Lieferanten registriert.'
    }
}

# =============================================================================
#  Graph-Aufrufe mit Retry
# =============================================================================
function Invoke-Graph {
    param(
        [ValidateSet('GET', 'POST', 'DELETE', 'PATCH')] [string]$Method = 'GET',
        [Parameter(Mandatory)] [string]$Path,
        $Body,
        [int]$MaxAttempts = 6,
        # Abweichendes Token (z.B. für optionale Zusatzberechtigungen)
        [string]$Token,
        # 403 als normalen Fehler werfen statt das Skript abzubrechen (für optionale Prüfungen)
        [switch]$SoftFail
    )
    $uri = if ($Path -match '^https://') { $Path } else { "$($Script:GraphBase)/$($Path.TrimStart('/'))" }
    $refreshedOn401 = $false

    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        if (-not $Token -and (Get-Date) -ge $Script:Auth.ExpiresAt) { Update-Auth | Out-Null }
        $bearer = if ($Token) { $Token } else { $Script:Auth.AccessToken }

        $params = @{
            Method      = $Method
            Uri         = $uri
            Headers     = @{ Authorization = "Bearer $bearer" }
            ContentType = 'application/json; charset=utf-8'
            TimeoutSec  = 60
            ErrorAction = 'Stop'
        }
        if ($null -ne $Body) {
            $json = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 10 }
            $params.Body = [Text.Encoding]::UTF8.GetBytes($json)
        }

        try {
            return Invoke-RestMethod @params
        } catch {
            $status = Get-HttpStatusCode $_
            $detail = $_.ErrorDetails.Message
            if (-not $detail) { $detail = $_.Exception.Message }

            if ($status -eq 401 -and -not $refreshedOn401 -and -not $Token) {
                $refreshedOn401 = $true
                if (Update-Auth) { $attempt--; continue }
            }
            if ($status -eq 403 -and $SoftFail) {
                throw [System.UnauthorizedAccessException]::new("Graph $Method $Path verweigert (HTTP 403)")
            }
            if ($status -eq 403) {
                Stop-WithError 'Keine Berechtigung für Autopilot (HTTP 403).' @(
                    'Das Konto braucht eine Intune-Rolle (z.B. Intune Administrator) und',
                    'die App braucht Admin-Consent für DeviceManagementServiceConfig.ReadWrite.All.'
                )
            }
            $retryable = ($status -eq 0 -or $status -eq 408 -or $status -eq 429 -or $status -ge 500)
            if (-not $retryable -or $attempt -eq $MaxAttempts) {
                throw [System.InvalidOperationException]::new("Graph $Method $Path fehlgeschlagen (HTTP $status): $detail")
            }

            $wait = [math]::Min(60, [math]::Pow(2, $attempt))
            $ra = $null
            try { $ra = $_.Exception.Response.Headers['Retry-After'] } catch { }                        # PS 5.1
            if (-not $ra) { try { $ra = $_.Exception.Response.Headers.RetryAfter.Delta.TotalSeconds } catch { } }  # PS 7
            if ($ra) { try { $wait = [math]::Max($wait, [int]$ra) } catch { } }
            Write-Info ("Microsoft antwortet nicht wie erwartet (HTTP {0}) - neuer Versuch in {1} s ..." -f $status, $wait)
            Start-Sleep -Seconds $wait
        }
    }
}

function Update-Auth {
    if ($Script:Auth.Method -eq 'Interactive' -and $Script:Auth.Refresher) {
        try { & $Script:Auth.Refresher; return $true } catch { return $false }
    }
    if (Update-DeviceCodeToken) { return $true }
    Write-Warn 'Die Anmeldung ist abgelaufen - bitte erneut anmelden.'
    Connect-DeviceCode
    return $true
}

# =============================================================================
#  Intune-Status (nur Information, es wird nichts gelöscht)
# =============================================================================
function Format-GraphDate {
    param($Value)
    if (-not $Value) { return '-' }
    try { return ([datetime]$Value).ToLocalTime().ToString('dd.MM.yyyy HH:mm') } catch { return "$Value" }
}

# Zusatz-Token per Refresh Token holen (ohne erneute Anmeldung). Klappt nur, wenn die Berechtigung
# für die App im Tenant bereits freigegeben ist - sonst $null.
function Get-OptionalToken {
    param([string]$Scope)
    if ($Script:Auth.Method -ne 'DeviceCode' -or -not $Script:Auth.RefreshToken) { return $null }
    try {
        $tok = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$($Config.TenantId)/oauth2/v2.0/token" -TimeoutSec 30 -Body @{
            grant_type    = 'refresh_token'
            client_id     = $Config.ClientId
            refresh_token = $Script:Auth.RefreshToken
            scope         = $Scope
        }
        return $tok.access_token
    } catch { return $null }
}

# Lokaler Zustand: ist dieser PC gerade mit Entra ID / einer Domäne / einem MDM verbunden?
function Show-LocalJoinState {
    try {
        $map = @{}
        foreach ($l in @(& dsregcmd.exe /status 2>$null)) {
            if ($l -match '^\s*(\w+)\s*:\s*(.*)$' -and -not $map.ContainsKey($Matches[1])) { $map[$Matches[1]] = $Matches[2].Trim() }
        }
        if ($map['AzureAdJoined'] -eq 'YES') {
            # Tenant-Namen aus der Registry lesen - die dsregcmd-Ausgabe ist OEM-kodiert (Umlaute kaputt)
            $tn = $null
            try {
                if ($map['TenantId']) {
                    $tn = (Get-ItemProperty -Path ("HKLM:\SYSTEM\CurrentControlSet\Control\CloudDomainJoin\TenantInfo\{0}" -f $map['TenantId']) -ErrorAction Stop).DisplayName
                }
            } catch { }
            if (-not $tn) { $tn = if ($map['TenantName']) { $map['TenantName'] } else { $map['TenantId'] } }
            Write-Info ("Dieser PC ist aktuell mit Entra ID verbunden: {0}" -f $tn)
        }
        if ($map['DomainJoined'] -eq 'YES') { Write-Info 'Dieser PC ist aktuell Mitglied einer AD-Domäne.' }
    } catch { }
    try {
        $mdm = Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Enrollments' -ErrorAction SilentlyContinue |
            ForEach-Object { Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue } |
            Where-Object { $_.ProviderID -eq 'MS DM Server' }
        if ($mdm) { Write-Info 'Dieser PC ist aktuell in einer MDM-Verwaltung (z.B. Intune) registriert.' }
    } catch { }
}

# Gibt es in Intune schon einen verwalteten Geräteeintrag mit dieser Seriennummer?
# Benötigt DeviceManagementManagedDevices.Read.All - fehlt die Freigabe, wird die Prüfung übersprungen.
function Show-IntuneStatus {
    param($Info)
    if (-not $Info.SerialTrusted) { return }
    $s    = $Info.Serial.Replace("'", "''")
    $path = 'deviceManagement/managedDevices?$filter=' + [uri]::EscapeDataString("serialNumber eq '$s'") +
            '&$select=id,deviceName,lastSyncDateTime,enrolledDateTime,operatingSystem'
    $res = $null
    try { $res = Invoke-Graph -Path $path -MaxAttempts 3 -SoftFail }
    catch {
        $tok = Get-OptionalToken 'https://graph.microsoft.com/DeviceManagementManagedDevices.Read.All'
        if ($tok) { try { $res = Invoke-Graph -Path $path -MaxAttempts 3 -SoftFail -Token $tok } catch { } }
    }
    if (-not $res) {
        Write-Info 'Intune-Geräteliste nicht prüfbar (Berechtigung DeviceManagementManagedDevices.Read.All fehlt) - übersprungen.'
        return
    }
    $devs = @($res.value)
    if ($devs.Count -eq 0) { Write-Ok 'Kein bestehender Intune-Geräteeintrag mit dieser Seriennummer.'; return }

    Write-Warn ("Diese Seriennummer ist bereits in Intune verwaltet ({0} Eintrag/Einträge):" -f $devs.Count)
    foreach ($d in $devs) {
        Write-Info ("  {0}  |  registriert: {1}  |  letzter Kontakt: {2}" -f $d.deviceName, (Format-GraphDate $d.enrolledDateTime), (Format-GraphDate $d.lastSyncDateTime))
    }
    Write-Info 'Nach dem Zurücksetzen entsteht ein NEUER Eintrag. Den alten danach in Intune löschen (passiert nicht automatisch).'
}

# =============================================================================
#  Schritt 5: Registrierung
# =============================================================================
function Find-AutopilotDevices {
    param([string]$Serial)
    if (-not $Serial) { return @() }
    $s = $Serial.Replace("'", "''")
    $filter = [uri]::EscapeDataString("contains(serialNumber,'$s')")
    $res = Invoke-Graph -Path "deviceManagement/windowsAutopilotDeviceIdentities?`$filter=$filter"
    return @($res.value | Where-Object { $_.serialNumber -eq $Serial })
}

function Register-Device {
    param($Info)
    Write-Step 5 'Registrierung in Windows Autopilot'
    Show-IntuneStatus -Info $Info

    # Bestehende Einträge mit dieser Seriennummer merken, damit nach dem Import
    # eindeutig der NEUE Eintrag gefunden wird (wichtig bei generischen Seriennummern).
    $before    = @(Find-AutopilotDevices -Serial $Info.Serial)
    $beforeIds = @($before | ForEach-Object { $_.id })

    if ($Info.SerialTrusted -and $before.Count -gt 1) {
        Stop-WithError ("Die Seriennummer {0} ist {1}x in Autopilot vorhanden." -f $Info.Serial, $before.Count) @(
            'Doppelte Einträge in Intune prüfen: Geräte > Windows > Registrierung > Geräte.',
            'Danach das Skript erneut starten.'
        )
    }
    if ($Info.SerialTrusted -and $before.Count -eq 1) {
        $existing = $before[0]
        Write-Ok 'Gerät ist bereits in Autopilot registriert - Import wird übersprungen.'
        Write-Info ("Profil-Status: {0}  |  Enrollment-Status: {1}" -f $existing.deploymentProfileAssignmentStatus, $existing.enrollmentState)
        if ("$($existing.deploymentProfileAssignmentStatus)" -like 'assigned*') {
            $next = if ($Script:IsOobe) { 'Neustart' } else { 'Zurücksetzen' }
            Write-Ok ("Profil ist schon zugewiesen - hier ist nichts mehr zu tun, weiter mit: {0}" -f $next)
        }
        if ($existing.enrollmentState -eq 'enrolled') { Write-Info 'Laut Autopilot wurde dieses Gerät schon einmal über Autopilot in Intune registriert.' }
        if ($GroupTag -and $existing.groupTag -ne $GroupTag) {
            if ($DryRun) {
                Write-Info ("DryRun: Group Tag würde aktualisiert: '{0}' -> '{1}'" -f $existing.groupTag, $GroupTag)
            } else {
                Write-Info ("Group Tag wird aktualisiert: '{0}' -> '{1}'" -f $existing.groupTag, $GroupTag)
                try {
                    Invoke-Graph -Method POST -Path "deviceManagement/windowsAutopilotDeviceIdentities/$($existing.id)/updateDeviceProperties" -Body @{ groupTag = $GroupTag } | Out-Null
                } catch { Write-Warn "Group Tag konnte nicht gesetzt werden: $($_.Exception.Message)" }
            }
        }
        return $existing
    }
    if (-not $Info.SerialTrusted -and $before.Count) {
        Write-Warn ("{0} Autopilot-Eintrag/Einträge mit derselben (generischen) Seriennummer gefunden - werden nicht verwendet." -f $before.Count)
    }

    if ($DryRun) {
        Write-Ok 'DryRun: Gerät ist noch nicht in Autopilot - würde jetzt importiert. Es wurde nichts hochgeladen.'
        return $null
    }

    $body = [ordered]@{
        '@odata.type'             = '#microsoft.graph.importedWindowsAutopilotDeviceIdentity'
        groupTag                  = "$GroupTag"
        serialNumber              = $Info.Serial
        productKey                = ''
        hardwareIdentifier        = $Info.Hash
        assignedUserPrincipalName = ''
        state                     = [ordered]@{
            '@odata.type'        = 'microsoft.graph.importedWindowsAutopilotDeviceIdentityState'
            deviceImportStatus   = 'pending'
            deviceRegistrationId = ''
            deviceErrorCode      = 0
            deviceErrorName      = ''
        }
    }
    $imp = Invoke-Graph -Method POST -Path 'deviceManagement/importedWindowsAutopilotDeviceIdentities' -Body $body
    Write-Ok 'Hardware-Hash hochgeladen - warte auf Verarbeitung durch Microsoft ...'

    # Import-Status abfragen. Einzelne Fehler (z.B. 404 direkt nach dem Anlegen) werden toleriert.
    $start  = Get-Date
    $status = $null
    $errors = 0
    while (((Get-Date) - $start).TotalMinutes -lt 20) {
        Start-Sleep -Seconds 10
        try {
            $cur    = Invoke-Graph -Path "deviceManagement/importedWindowsAutopilotDeviceIdentities/$($imp.id)" -MaxAttempts 2
            $status = $cur.state
            $errors = 0
        } catch {
            $errors++
            if ($errors -ge 6) { Write-Host ''; Write-Warn "Import-Status nicht abrufbar: $($_.Exception.Message)"; break }
            continue
        }
        Write-Host ("`r        ···  Import-Status: {0,-10} ({1:mm\:ss})   " -f $status.deviceImportStatus, ((Get-Date) - $start)) -NoNewline -ForegroundColor Gray
        if ($status.deviceImportStatus -in @('complete', 'error')) { break }
    }
    Write-Host ''

    # Importeintrag aufräumen (wie WindowsAutopilotIntune)
    try { Invoke-Graph -Method DELETE -Path "deviceManagement/importedWindowsAutopilotDeviceIdentities/$($imp.id)" -MaxAttempts 2 | Out-Null } catch { }

    $alreadyAssigned = $false
    if ($status -and $status.deviceImportStatus -eq 'error') {
        switch ($status.deviceErrorCode) {
            806 { $alreadyAssigned = $true; Write-Ok 'Hardware-Hash war bereits in Autopilot registriert (ZtdDeviceAlreadyAssigned).' }
            808 {
                Stop-WithError 'Das Gerät ist noch im Autopilot eines ANDEREN Unternehmens registriert (ZtdDeviceAssignedToOtherTenant).' @(
                    'Typisch bei Refurbished-Geräten: Der Vorbesitzer/Lieferant muss das Gerät aus seinem Autopilot entfernen.',
                    'Lieferanten mit Seriennummer kontaktieren: ' + $Info.Serial,
                    'Danach das Skript einfach erneut starten.'
                )
            }
            default {
                Stop-WithError ("Import fehlgeschlagen: {0} (Code {1})" -f $status.deviceErrorName, $status.deviceErrorCode) @(
                    'Die CSV-Sicherung kann manuell in Intune importiert werden:',
                    'Intune > Geräte > Windows > Registrierung > Geräte > Importieren'
                )
            }
        }
    } elseif (-not $status -or $status.deviceImportStatus -ne 'complete') {
        Write-Warn 'Import-Status unklar - prüfe direkt in der Autopilot-Geräteliste ...'
    } else {
        Write-Ok 'Import abgeschlossen'
    }

    # Synchronisierung anstoßen (Fehler ignorieren - max. 1x pro 10 Minuten erlaubt)
    try { Invoke-Graph -Method POST -Path 'deviceManagement/windowsAutopilotSettings/sync' -MaxAttempts 1 | Out-Null } catch { }

    # Warten, bis das Gerät in der Autopilot-Liste auftaucht
    $limit  = if ($alreadyAssigned) { 3 } else { 15 }
    $start  = Get-Date
    $errors = 0
    while (((Get-Date) - $start).TotalMinutes -lt $limit) {
        $found = $null
        try { $found = @(Find-AutopilotDevices -Serial $Info.Serial); $errors = 0 }
        catch {
            $errors++
            if ($errors -ge 6) { throw }
        }
        if ($found) {
            $new = @($found | Where-Object { $beforeIds -notcontains $_.id })
            if ($new.Count -eq 1) { Write-Host ''; Write-Ok 'Gerät ist in Autopilot sichtbar'; return $new[0] }
            if ($new.Count -gt 1) {
                Write-Host ''
                Stop-WithError 'Mehrere neue Autopilot-Einträge mit dieser Seriennummer - Zuordnung nicht eindeutig.' @('In Intune unter Geräte > Windows > Registrierung > Geräte prüfen.')
            }
            if ($Info.SerialTrusted -and $found.Count -eq 1) { Write-Host ''; Write-Ok 'Gerät ist in Autopilot sichtbar'; return $found[0] }
        }
        Write-Host ("`r        ···  Warte auf Autopilot-Eintrag ({0:mm\:ss}) ...   " -f ((Get-Date) - $start)) -NoNewline -ForegroundColor Gray
        Start-Sleep -Seconds 15
    }
    Write-Host ''
    if ($alreadyAssigned) {
        Stop-WithError 'Der Hash ist bereits registriert, aber nicht unter dieser Seriennummer zu finden.' @(
            'Vermutlich wurde das Gerät früher mit anderer Seriennummer (z.B. nach Mainboard-Tausch) registriert.',
            'In Intune unter Geräte > Windows > Registrierung > Geräte prüfen und ggf. den alten Eintrag löschen.'
        )
    }
    Stop-WithError "Das Gerät taucht nach $limit Minuten nicht in Autopilot auf." @(
        'In Intune unter Geräte > Windows > Registrierung > Geräte nach der Seriennummer suchen.',
        "Seriennummer: $($Info.Serial)",
        'Skript kann gefahrlos erneut gestartet werden.'
    )
}

# =============================================================================
#  Schritt 6: Profilzuweisung
# =============================================================================
# Profil-Status ermitteln. Graph liefert für dasselbe Gerät je nach Abfrage unterschiedliche Werte
# (Liste: "assignedUnkownSyncState", Einzelabruf: "unknown") - deshalb beide abfragen, "assigned*" gewinnt.
function Get-ProfileState {
    param($Device, [string]$Serial)
    $states = @()
    try { $states += "$((Invoke-Graph -Path "deviceManagement/windowsAutopilotDeviceIdentities/$($Device.id)" -MaxAttempts 2).deploymentProfileAssignmentStatus)" } catch { }
    try {
        $hit = @(Find-AutopilotDevices -Serial $Serial | Where-Object { $_.id -eq $Device.id }) | Select-Object -First 1
        if ($hit) { $states += "$($hit.deploymentProfileAssignmentStatus)" }
    } catch { }
    $states = @($states | Where-Object { $_ })
    $assigned = $states | Where-Object { $_ -like 'assigned*' } | Select-Object -First 1
    if ($assigned) { return $assigned }
    if ($states -contains 'failed') { return 'failed' }
    $known = $states | Where-Object { $_ -ne 'unknown' } | Select-Object -First 1
    if ($known) { return $known }
    if ($states) { return $states[0] }
    return 'unbekannt'
}

function Wait-ProfileAssignment {
    param($Device, [string]$Serial)
    Write-Step 6 'Autopilot-Profil zuweisen'

    if ($SkipProfileWait) { Write-Info 'Übersprungen (-SkipProfileWait).'; return $false }

    # Schon bekannt? (z.B. Gerät war bereits registriert und hat ein Profil)
    if ("$($Device.deploymentProfileAssignmentStatus)" -like 'assigned*') {
        $profileName = $null
        try { $profileName = (Invoke-Graph -Path "deviceManagement/windowsAutopilotDeviceIdentities/$($Device.id)/deploymentProfile" -MaxAttempts 2).displayName } catch { }
        if ($profileName) { Write-Ok "Profil ist bereits zugewiesen: $profileName" } else { Write-Ok 'Profil ist bereits zugewiesen' }
        return $true
    }

    Write-Info 'Intune weist das Profil über eine (dynamische) Gruppe zu - das dauert meist 5-15 Minuten.'
    Write-Info 'Taste [S] = nicht weiter warten.'
    Clear-KeyBuffer
    $start = Get-Date
    $lastSync = Get-Date
    while (((Get-Date) - $start).TotalMinutes -lt $ProfileTimeoutMinutes) {
        $state = Get-ProfileState -Device $Device -Serial $Serial

        if ($state -like 'assigned*') {
            Write-Host ''
            $profileName = $null
            try { $profileName = (Invoke-Graph -Path "deviceManagement/windowsAutopilotDeviceIdentities/$($Device.id)/deploymentProfile" -MaxAttempts 2).displayName } catch { }
            if ($profileName) { Write-Ok "Profil zugewiesen: $profileName" } else { Write-Ok 'Profil zugewiesen' }
            return $true
        }
        if ($state -eq 'failed') {
            Write-Host ''
            Write-Warn 'Intune meldet einen Fehler bei der Profilzuweisung.'
            return $false
        }

        $label = switch ($state) { 'notAssigned' { 'noch nicht zugewiesen' } 'pending' { 'wird zugewiesen' } default { $state } }
        Write-Host ("`r        ···  Profil-Status: {0,-22} ({1:mm\:ss} / {2} min)   " -f $label, ((Get-Date) - $start), $ProfileTimeoutMinutes) -NoNewline -ForegroundColor Gray

        # Alle 11 Minuten erneut synchronisieren
        if (((Get-Date) - $lastSync).TotalMinutes -gt 11) {
            try { Invoke-Graph -Method POST -Path 'deviceManagement/windowsAutopilotSettings/sync' -MaxAttempts 1 | Out-Null } catch { }
            $lastSync = Get-Date
        }

        $key = Wait-OrKey -Seconds 20
        if ($key -and $key.Key -eq 'S') { Write-Host ''; Write-Info 'Warten abgebrochen.'; return $false }
    }
    Write-Host ''
    Write-Warn "Nach $ProfileTimeoutMinutes Minuten noch kein Profil zugewiesen."
    if ($GroupTag) { Write-Info "Prüfen, ob die dynamische Gruppe den Group Tag '$GroupTag' abdeckt." }
    else { Write-Info 'Prüfen, ob eine Gruppe mit Autopilot-Profil alle Autopilot-Geräte (ZTDId) enthält.' }
    return $false
}

# =============================================================================
#  Abschluss
# =============================================================================
function Complete-Setup {
    param([bool]$ProfileAssigned, $Info)

    Write-Host ''
    if ($ProfileAssigned) {
        Write-Box -Color Green -Lines @(
            'FERTIG - der PC ist in Windows Autopilot registriert.',
            ("Seriennummer: {0}" -f $Info.Serial)
        )
    } else {
        Write-Box -Color Yellow -Lines @(
            'Der PC ist registriert, das Profil ist aber noch nicht zugewiesen.',
            'Wenn jetzt neu gestartet wird, läuft evtl. das normale Setup ohne Autopilot.',
            'Empfehlung: einige Minuten warten und das Skript erneut starten.'
        )
    }

    if ($NoRestart) { return }

    if ($Script:IsOobe) {
        if (-not $ProfileAssigned -and -not (Read-YesNo 'Trotzdem jetzt neu starten?' $false)) {
            Write-Info 'Kein Neustart. Skript erneut starten mit:  irm https://setup.fgm-mm.de/go.ps1 | iex'
            return
        }
        # Evtl. zwischengespeichertes (leeres/fremdes) Profil entfernen, damit es neu geladen wird
        try { Remove-Item -Path (Join-Path $env:windir 'ServiceState\wmansvc\AutopilotDDSZTDFile.json') -Force -ErrorAction SilentlyContinue } catch { }

        Write-Host '        Neustart in 15 Sekunden - beliebige Taste = abbrechen' -ForegroundColor Cyan
        Clear-KeyBuffer
        $k = Wait-OrKey -Seconds 15
        if ($k) { Write-Info 'Neustart abgebrochen. Manuell neu starten mit:  shutdown /r /t 0'; return }
        try { Stop-Transcript | Out-Null } catch { }
        try { Restart-Computer -Force } catch { & shutdown.exe /r /t 0 }
    }
    else {
        Write-Host ''
        Write-Line '        Jetzt muss Windows zurückgesetzt werden ("Alles entfernen").' White
        Write-Line '        Danach startet das Setup automatisch mit Autopilot.' White
        if (-not $ProfileAssigned) { Write-Warn 'Erst zurücksetzen, wenn das Profil zugewiesen ist (Skript ggf. erneut starten).' }
        $doReset = Read-YesNo 'Zurücksetzen jetzt starten? (ALLE DATEN auf dem PC werden gelöscht)' $ProfileAssigned
        if ($doReset) {
            Write-Host ''
            Write-Host '        ACHTUNG: Der PC wird auf Werkseinstellungen zurückgesetzt.' -ForegroundColor Red
            $doReset = Read-YesNo 'Sind Sie sicher? Alle Daten auf dem Gerät werden gelöscht.' $false
            if (-not $doReset) { Write-Info 'Zurücksetzen abgebrochen.' }
        }
        if ($doReset) {
            $exe = Join-Path $env:windir 'System32\systemreset.exe'
            if (-not (Test-Path $exe)) { $exe = Join-Path $env:windir 'Sysnative\systemreset.exe' }
            try {
                Start-Process -FilePath $exe -ArgumentList '-factoryreset' -ErrorAction Stop
                Write-Ok 'Assistent gestartet: "Alles entfernen" wählen und bestätigen.'
            } catch {
                Write-Warn 'Assistent konnte nicht direkt gestartet werden - öffne die Wiederherstellungs-Einstellungen ...'
                try {
                    Start-Process -FilePath 'ms-settings:recovery' -ErrorAction Stop
                    Write-Info 'Dort: "PC zurücksetzen" > "Alles entfernen"'
                } catch {
                    Write-Info 'Manuell: Einstellungen > System > Wiederherstellung > PC zurücksetzen > Alles entfernen'
                }
            }
        } else {
            Write-Info 'Manuell: Einstellungen > System > Wiederherstellung > PC zurücksetzen > Alles entfernen'
        }
    }
}

# =============================================================================
#  Hauptprogramm
# =============================================================================
$exitCode = 0
try {
    Write-Banner
    Initialize-Environment
    if ($OfflineOnly) {
        $Script:TotalSteps = 3
        Write-Step 2 'Netzwerk (übersprungen, Offline-Modus)'
        $info = Get-DeviceInfo
        Write-Box -Color Green -Lines @('Hash gesichert. CSV in Intune importieren:', 'Geräte > Windows > Registrierung > Geräte > Importieren')
    } else {
        if ($DryRun) { $Script:TotalSteps = 5 }
        Test-Connectivity
        $info = Get-DeviceInfo
        Connect-Admin
        $device = Register-Device -Info $info
        if ($DryRun) {
            $state = if ($device) { "bereits registriert, Profil-Status: $($device.deploymentProfileAssignmentStatus)" } else { 'noch nicht registriert' }
            Write-Box -Color Green -Lines @(
                'TESTLAUF erfolgreich - in Intune wurde nichts verändert.',
                ("Seriennummer: {0}" -f $info.Serial),
                ("Autopilot:    {0}" -f $state)
            )
        } else {
            $assigned = Wait-ProfileAssignment -Device $device -Serial $info.Serial
            Complete-Setup -ProfileAssigned $assigned -Info $info
        }
    }
}
catch {
    $exitCode = 1
    $ex = $_.Exception
    Write-Host ''
    $lines = @('FEHLER: ' + $ex.Message)
    $hints = if (Test-FgmError $ex) { @($ex.Data['FgmHints']) } else { @() }
    if ($hints.Count) { $lines += ''; $lines += $hints }
    $lines += ''
    if ($Script:CsvPaths.Count) { $lines += ('Hash-Sicherung: ' + $Script:CsvPaths[0]) }
    if ($Script:LogFile)        { $lines += ('Protokoll:      ' + $Script:LogFile) }
    $lines += 'Erneut versuchen:  irm https://setup.fgm-mm.de/go.ps1 | iex'
    $lines += $Config.SupportHint
    Write-Box -Color Red -Lines $lines
    if (-not (Test-FgmError $ex)) { Write-Host ($_.ScriptStackTrace) -ForegroundColor DarkGray }
}
finally {
    Set-KeepAwake $false
    try { Stop-Transcript | Out-Null } catch { }
}
# FGM-AUTOPILOT-END
