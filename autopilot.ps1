<#
.SYNOPSIS
    FGM Autopilot-Setup: registriert diesen PC in Windows Autopilot (Intune).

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
    [switch]$NoRestart
)

# =============================================================================
#  KONFIGURATION  (hier anpassen)
# =============================================================================
$Config = [ordered]@{
    # Tenant: 'organizations' = jedes Geschäftskonto. Besser: Tenant-ID (GUID) eintragen,
    # dann können sich nur Konten aus dem FGM-Tenant anmelden.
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
    Write-Host '   ███████╗ ██████╗ ███╗   ███╗' -ForegroundColor Cyan
    Write-Host '   ██╔════╝██╔════╝ ████╗ ████║' -ForegroundColor Cyan
    Write-Host '   █████╗  ██║  ███╗██╔████╔██║' -ForegroundColor Cyan
    Write-Host '   ██╔══╝  ██║   ██║██║╚██╔╝██║' -ForegroundColor Cyan
    Write-Host '   ██║     ╚██████╔╝██║ ╚═╝ ██║' -ForegroundColor Cyan
    Write-Host '   ╚═╝      ╚═════╝ ╚═╝     ╚═╝' -ForegroundColor Cyan
    Write-Host ''
    Write-Host '   Geräte-Setup  ·  Windows Autopilot Registrierung' -ForegroundColor White
    Write-Host '   ─────────────────────────────────────────────────' -ForegroundColor DarkGray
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
    while ($true) {
        $a = Read-Host ("        {0} {1}" -f $Question, $hint)
        if ([string]::IsNullOrWhiteSpace($a)) { return $Default }
        switch -Regex ($a.Trim()) {
            '^(j|ja|y|yes)$' { return $true }
            '^(n|nein|no)$'  { return $false }
        }
    }
}

# Wartet $Seconds Sekunden; gibt $true zurück, wenn eine Taste gedrückt wurde.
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

    $Script:IsOobe = Test-IsOobe
    if ($Script:IsOobe) { Write-Ok 'Modus: Windows-Setup (OOBE) - am Ende wird neu gestartet' }
    else                { Write-Ok 'Modus: Windows-Desktop - am Ende wird "PC zurücksetzen" angeboten' }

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

# Gibt das Date-Headerfeld zurück, wenn der Host erreichbar ist (egal welcher HTTP-Status), sonst $null.
function Get-ServerDate {
    param([string]$Url)
    try {
        $resp = Invoke-WebRequest -Uri $Url -Method Head -UseBasicParsing -TimeoutSec 15
        return [datetime]::Parse($resp.Headers['Date']).ToUniversalTime()
    } catch {
        $r = $_.Exception.Response
        if ($r) {
            try {
                $d = $null
                if ($r.Headers -is [System.Net.WebHeaderCollection]) { $d = $r.Headers['Date'] }
                elseif ($r.Headers.Date) { $d = $r.Headers.Date.Value.UtcDateTime.ToString('R') }
                if ($d) { return [datetime]::Parse($d).ToUniversalTime() }
            } catch { }
            return [datetime]::UtcNow  # erreichbar, aber ohne Datum
        }
        return $null
    }
}

function Test-Connectivity {
    Write-Step 2 'Netzwerk & Uhrzeit'

    $endpoints = @(
        'https://login.microsoftonline.com/common/discovery/instance?api-version=1.1&authorization_endpoint=https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
        'https://graph.microsoft.com/v1.0/$metadata'
    )

    $attempt = 0
    while ($true) {
        $attempt++
        $dates = foreach ($e in $endpoints) { Get-ServerDate -Url $e }
        if (@($dates | Where-Object { $_ }).Count -eq $endpoints.Count) { break }

        if ($attempt -le 3) {
            Write-Info "Keine Verbindung zu Microsoft - neuer Versuch in 5 Sekunden ($attempt/3) ..."
            Start-Sleep -Seconds 5
            continue
        }
        Write-Bad 'Keine Internetverbindung zu Microsoft (login.microsoftonline.com / graph.microsoft.com).'
        Write-Info 'Mögliche Lösungen:'
        Write-Info '  - LAN-Kabel einstecken (am einfachsten)'
        Write-Info '  - Im Setup-Fenster (hinter diesem Fenster) bis zum WLAN-Schritt gehen und verbinden'
        Write-Info '  - Gast-/Hotspot-Netze mit Anmeldeseite funktionieren NICHT'
        if (-not (Read-YesNo 'Erneut prüfen?' $true)) { Stop-WithError 'Keine Netzwerkverbindung.' @('PC mit dem Internet verbinden und Skript erneut starten.') }
        $attempt = 0
    }
    Write-Ok 'Microsoft-Dienste erreichbar'

    # Uhrzeit prüfen - weicht sie stark ab, schlagen Anmeldung und TLS fehl
    $serverUtc = @($dates | Where-Object { $_ })[0]
    $skew = [math]::Abs(([datetime]::UtcNow - $serverUtc).TotalMinutes)
    if ($skew -gt 5) {
        Write-Warn ("Systemuhr weicht um {0:N0} Minuten ab - wird korrigiert." -f $skew)
        try {
            Set-Date -Date $serverUtc.ToLocalTime() | Out-Null
            Write-Ok ("Uhrzeit gesetzt: {0:dd.MM.yyyy HH:mm}" -f (Get-Date))
        } catch {
            Write-Warn 'Uhrzeit konnte nicht gesetzt werden - Anmeldung kann fehlschlagen.'
        }
        try { Start-Process -FilePath w32tm.exe -ArgumentList '/resync', '/force' -WindowStyle Hidden -ErrorAction SilentlyContinue } catch { }
    } else {
        Write-Ok 'Systemuhr korrekt'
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
    }

    # Hardware-Hash über die MDM-WMI-Bridge (wie Get-WindowsAutopilotInfo)
    for ($i = 1; $i -le 5 -and -not $info.Hash; $i++) {
        try {
            $dd = Get-CimInstance -Namespace 'root/cimv2/mdm/dmmap' -ClassName 'MDM_DevDetail_Ext01' `
                    -Filter "InstanceID='Ext' AND ParentID='./DevDetail'" -OperationTimeoutSec 60
            if ($dd -and $dd.DeviceHardwareData) { $info.Hash = $dd.DeviceHardwareData }
        } catch {
            Write-Info "Hash-Abfrage Versuch $i fehlgeschlagen: $($_.Exception.Message)"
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
    if (-not $info.Serial -or $info.Serial -match 'O\.?E\.?M|Default string|System Serial|^0+$|None') {
        Write-Warn "Seriennummer ungewöhnlich: '$($info.Serial)' - Registrierung klappt trotzdem, das Gerät ist in Intune aber schlecht zu finden."
    } else {
        Write-Ok ("Seriennummer: {0}" -f $info.Serial)
    }
    Write-Ok ("Hardware-Hash ausgelesen ({0:N0} Zeichen)" -f $info.Hash.Length)

    Save-HashCsv -Info $info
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
    Write-Host ("        Warte auf Anmeldung (Code gültig für {0} Minuten) ..." -f [int]($dc.expires_in / 60)) -ForegroundColor DarkGray

    $interval = [int]$dc.interval; if ($interval -lt 2) { $interval = 5 }
    $deadline = (Get-Date).AddSeconds([int]$dc.expires_in)
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds $interval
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
        Stop-WithError "Falscher Tenant ($($claims.tid))." @('Mit einem FGM-Admin-Konto anmelden.')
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
        [int]$MaxAttempts = 6
    )
    $uri = if ($Path -match '^https://') { $Path } else { "$($Script:GraphBase)/$($Path.TrimStart('/'))" }
    $refreshedOn401 = $false

    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        if ((Get-Date) -ge $Script:Auth.ExpiresAt) { Update-Auth | Out-Null }

        $params = @{
            Method      = $Method
            Uri         = $uri
            Headers     = @{ Authorization = "Bearer $($Script:Auth.AccessToken)" }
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

            if ($status -eq 401 -and -not $refreshedOn401) {
                $refreshedOn401 = $true
                if (Update-Auth) { $attempt--; continue }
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
#  Schritt 5: Registrierung
# =============================================================================
function Find-AutopilotDevice {
    param([string]$Serial)
    if (-not $Serial) { return $null }
    $s = $Serial.Replace("'", "''")
    $filter = [uri]::EscapeDataString("contains(serialNumber,'$s')")
    $res = Invoke-Graph -Path "deviceManagement/windowsAutopilotDeviceIdentities?`$filter=$filter"
    return @($res.value | Where-Object { $_.serialNumber -eq $Serial }) | Select-Object -First 1
}

function Register-Device {
    param($Info)
    Write-Step 5 'Registrierung in Windows Autopilot'

    $existing = Find-AutopilotDevice -Serial $Info.Serial
    if ($existing) {
        Write-Ok 'Gerät ist bereits in Autopilot registriert - Import wird übersprungen.'
        if ($GroupTag -and $existing.groupTag -ne $GroupTag) {
            Write-Info ("Group Tag wird aktualisiert: '{0}' -> '{1}'" -f $existing.groupTag, $GroupTag)
            try {
                Invoke-Graph -Method POST -Path "deviceManagement/windowsAutopilotDeviceIdentities/$($existing.id)/updateDeviceProperties" -Body @{ groupTag = $GroupTag } | Out-Null
            } catch { Write-Warn "Group Tag konnte nicht gesetzt werden: $($_.Exception.Message)" }
        }
        return $existing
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

    $start = Get-Date
    $status = $null
    while (((Get-Date) - $start).TotalMinutes -lt 20) {
        Start-Sleep -Seconds 10
        $cur = Invoke-Graph -Path "deviceManagement/importedWindowsAutopilotDeviceIdentities/$($imp.id)"
        $status = $cur.state
        Write-Host ("`r        ···  Import-Status: {0,-10} ({1:mm\:ss})   " -f $status.deviceImportStatus, ((Get-Date) - $start)) -NoNewline -ForegroundColor Gray
        if ($status.deviceImportStatus -in @('complete', 'error')) { break }
    }
    Write-Host ''

    # Importeintrag aufräumen (wie WindowsAutopilotIntune)
    try { Invoke-Graph -Method DELETE -Path "deviceManagement/importedWindowsAutopilotDeviceIdentities/$($imp.id)" -MaxAttempts 2 | Out-Null } catch { }

    if ($status.deviceImportStatus -eq 'error') {
        switch ($status.deviceErrorCode) {
            806 { Write-Ok 'Gerät war bereits registriert (ZtdDeviceAlreadyAssigned).' }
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
    } elseif ($status.deviceImportStatus -ne 'complete') {
        Write-Warn 'Der Import dauert ungewöhnlich lange - prüfe direkt in Autopilot ...'
    } else {
        Write-Ok 'Import abgeschlossen'
    }

    # Synchronisierung anstoßen (Fehler ignorieren - max. 1x pro 10 Minuten erlaubt)
    try { Invoke-Graph -Method POST -Path 'deviceManagement/windowsAutopilotSettings/sync' -MaxAttempts 1 | Out-Null } catch { }

    # Warten, bis das Gerät in der Autopilot-Liste auftaucht
    $start = Get-Date
    while (((Get-Date) - $start).TotalMinutes -lt 15) {
        $dev = Find-AutopilotDevice -Serial $Info.Serial
        if ($dev) {
            Write-Host ''
            Write-Ok 'Gerät ist in Autopilot sichtbar'
            return $dev
        }
        Write-Host ("`r        ···  Warte auf Autopilot-Eintrag ({0:mm\:ss}) ...   " -f ((Get-Date) - $start)) -NoNewline -ForegroundColor Gray
        Start-Sleep -Seconds 15
    }
    Write-Host ''
    Stop-WithError 'Das Gerät taucht nach 15 Minuten nicht in Autopilot auf.' @(
        'In Intune unter Geräte > Windows > Registrierung > Geräte nach der Seriennummer suchen.',
        "Seriennummer: $($Info.Serial)",
        'Skript kann gefahrlos erneut gestartet werden.'
    )
}

# =============================================================================
#  Schritt 6: Profilzuweisung
# =============================================================================
function Wait-ProfileAssignment {
    param($Device)
    Write-Step 6 'Autopilot-Profil zuweisen'

    if ($SkipProfileWait) { Write-Info 'Übersprungen (-SkipProfileWait).'; return $false }

    Write-Info 'Intune weist das Profil über eine (dynamische) Gruppe zu - das dauert meist 5-15 Minuten.'
    Write-Info 'Taste [S] = nicht weiter warten.'
    $start = Get-Date
    $lastSync = Get-Date
    while (((Get-Date) - $start).TotalMinutes -lt $ProfileTimeoutMinutes) {
        $dev = $null
        try { $dev = Invoke-Graph -Path "deviceManagement/windowsAutopilotDeviceIdentities/$($Device.id)" } catch { }
        $state = if ($dev) { $dev.deploymentProfileAssignmentStatus } else { 'unbekannt' }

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
        if (Read-YesNo 'Zurücksetzen jetzt starten? (ALLE DATEN auf dem PC werden gelöscht)' $ProfileAssigned) {
            $exe = Join-Path $env:windir 'System32\systemreset.exe'
            if (-not (Test-Path $exe)) { $exe = Join-Path $env:windir 'Sysnative\systemreset.exe' }
            try {
                Start-Process -FilePath $exe -ArgumentList '-factoryreset'
                Write-Ok 'Assistent gestartet: "Alles entfernen" wählen und bestätigen.'
            } catch {
                Write-Warn 'Assistent konnte nicht gestartet werden.'
                Write-Info 'Manuell: Einstellungen > System > Wiederherstellung > PC zurücksetzen > Alles entfernen'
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
        Test-Connectivity
        $info = Get-DeviceInfo
        Connect-Admin
        $device = Register-Device -Info $info
        $assigned = Wait-ProfileAssignment -Device $device
        Complete-Setup -ProfileAssigned $assigned -Info $info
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
    try { Stop-Transcript | Out-Null } catch { }
}
# FGM-AUTOPILOT-END
