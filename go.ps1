# FGM MM Autopilot Setup - Bootstrap
#
#   irm https://setup.fgm-mm.de/go.ps1 | iex
#
# Downloads autopilot.ps1 and runs it - elevated if necessary.
#  - two sources (setup.fgm-mm.de, raw.githubusercontent.com as mirror)
#  - two download methods (WebClient, Invoke-WebRequest -OutFile)
#  - fixes a wrong system clock via plain HTTP before retrying (TLS fails with a wrong clock)
#  - loads every source and runs the newest version (CDN caches can lag behind a deploy)
#  - falls back to the last successfully downloaded copy
# This file is intentionally ASCII-only so it survives any encoding guess made by Invoke-RestMethod.
#
# Optional parameters via a hashtable defined before the one-liner:
#   $AutopilotArgs = @{ DryRun = $true }; irm https://setup.fgm-mm.de/go.ps1 | iex

& {
    $ErrorActionPreference = 'Stop'
    $ProgressPreference    = 'SilentlyContinue'
    $sources = @(
        'https://setup.fgm-mm.de/autopilot.ps1',
        'https://raw.githubusercontent.com/FGM-MM/setup.fgm-mm.de/main/autopilot.ps1'
    )
    $marker = '# FGM-AUTOPILOT-END'

    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072 } catch { }  # TLS 1.2
    try { [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials } catch { }
    try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction SilentlyContinue } catch { }

    $dir = Join-Path $env:ProgramData 'FGM-Autopilot'
    $null = New-Item -ItemType Directory -Path $dir -Force
    $target = Join-Path $dir 'autopilot.ps1'

    function Get-RemoteText([string]$Url) {
        $u = $Url + '?v=' + [guid]::NewGuid().ToString('N')
        $bytes = $null
        try {
            $wc = New-Object System.Net.WebClient
            $wc.Headers['Cache-Control'] = 'no-cache'
            $bytes = $wc.DownloadData($u)
        } catch {
            $tmp = Join-Path $env:TEMP ('fgm_' + [guid]::NewGuid().ToString('N') + '.tmp')
            try {
                Invoke-WebRequest -Uri $u -OutFile $tmp -UseBasicParsing -TimeoutSec 60
                $bytes = [IO.File]::ReadAllBytes($tmp)
            } finally { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
        }
        return [Text.Encoding]::UTF8.GetString($bytes).TrimStart([char]0xFEFF)
    }

    # Wrong clock (dead CMOS battery) breaks TLS. Plain HTTP still works and returns the time.
    function Repair-Clock {
        try {
            $r = Invoke-WebRequest -Uri 'http://www.msftconnecttest.com/connecttest.txt' -UseBasicParsing -TimeoutSec 15
            $d = $r.Headers['Date']; if ($d -is [array]) { $d = $d[0] }
            $utc = [DateTimeOffset]::ParseExact("$d".Trim(), 'r', [Globalization.CultureInfo]::InvariantCulture).UtcDateTime
            if ([math]::Abs(([datetime]::UtcNow - $utc).TotalMinutes) -gt 5) {
                Set-Date -Date $utc.ToLocalTime() | Out-Null
                Write-Host ('  Systemuhr war falsch und wurde korrigiert: {0}' -f (Get-Date)) -ForegroundColor Yellow
                return $true
            }
        } catch { }
        return $false
    }

    Write-Host ''
    Write-Host '  FGM MM Geraete-Setup wird geladen ...' -ForegroundColor Cyan

    # Version key of a script text ('2026.12.08-7' -> '20261208-00007'); '' if none.
    # Used to pick the newest copy: CDN caches can serve an old file for a few minutes after a deploy.
    function Get-VersionKey([string]$Text) {
        $m = [regex]::Match($Text, "ScriptVersion\s*=\s*'(\d{4})\.(\d{2})\.(\d{2})-(\d+)'")
        if (-not $m.Success) { return '' }
        return ('{0}{1}{2}-{3:D5}' -f $m.Groups[1].Value, $m.Groups[2].Value, $m.Groups[3].Value, [int]$m.Groups[4].Value)
    }
    function Get-VersionLabel([string]$Text) {
        $m = [regex]::Match($Text, "ScriptVersion\s*=\s*'([^']+)'")
        if ($m.Success) { return $m.Groups[1].Value } else { return '?' }
    }

    $text = $null
    $textKey = ''
    $textHost = ''
    $clockChecked = $false
    for ($round = 1; $round -le 4 -and -not $text; $round++) {
        # Try every source and keep the newest complete copy
        foreach ($src in $sources) {
            try {
                $candidate = Get-RemoteText $src
                if ($candidate -notmatch [regex]::Escape($marker)) { throw 'Download unvollstaendig' }
                $key = Get-VersionKey $candidate
                if (-not $text -or $key -gt $textKey) { $text = $candidate; $textKey = $key; $textHost = ([uri]$src).Host }
            } catch {
                Write-Host ("  Download von {0} fehlgeschlagen ({1}/4): {2}" -f ([uri]$src).Host, $round, $_.Exception.Message) -ForegroundColor Yellow
            }
        }
        if (-not $text) {
            if (-not $clockChecked) { $clockChecked = $true; [void](Repair-Clock) }
            Start-Sleep -Seconds (3 * $round)
        }
    }

    if ($text) {
        # Save as UTF-8 with BOM so Windows PowerShell 5.1 reads umlauts correctly
        try { [IO.File]::WriteAllText($target, $text, (New-Object System.Text.UTF8Encoding $true)) } catch { }
        Write-Host ("  Version {0} geladen ({1})" -f (Get-VersionLabel $text), $textHost) -ForegroundColor Gray
    } elseif (Test-Path $target) {
        Write-Host '  Verwende zuvor geladene Version.' -ForegroundColor Yellow
        $text = [IO.File]::ReadAllText($target)
        Write-Host ("  Version {0} (zwischengespeichert)" -f (Get-VersionLabel $text)) -ForegroundColor Yellow
    } else {
        Write-Host ''
        Write-Host '  FEHLER: Setup-Skript konnte nicht geladen werden.' -ForegroundColor Red
        Write-Host '  - Ist der PC mit dem Internet verbunden (LAN-Kabel)?' -ForegroundColor Red
        Write-Host '  - Stimmen Datum und Uhrzeit im BIOS?' -ForegroundColor Red
        Write-Host '  - Gast-WLAN mit Anmeldeseite funktioniert nicht.' -ForegroundColor Red
        Write-Host '  - Weitere Hilfe: https://setup.fgm-mm.de' -ForegroundColor Red
        return
    }

    $scriptArgs = @{}
    $globalArgs = Get-Variable -Name AutopilotArgs -Scope Global -ValueOnly -ErrorAction SilentlyContinue
    if ($globalArgs -is [hashtable]) { $scriptArgs = $globalArgs }

    $isAdmin = $false
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        $isAdmin = ([Security.Principal.WindowsPrincipal]$id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { }

    if ($isAdmin) {
        & ([scriptblock]::Create($text)) @scriptArgs
    } else {
        Write-Host '  Administratorrechte erforderlich - bitte die Abfrage mit "Ja" bestaetigen.' -ForegroundColor Yellow
        $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-NoExit', '-File', "`"$target`"")
        foreach ($k in $scriptArgs.Keys) {
            $v = $scriptArgs[$k]
            if ($v -is [bool] -or $v -is [System.Management.Automation.SwitchParameter]) { if ($v) { $argList += "-$k" } }
            else { $argList += "-$k"; $argList += "`"$v`"" }
        }
        try {
            Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList $argList
        } catch {
            Write-Host '  Abgebrochen. Bitte PowerShell als Administrator starten und den Befehl erneut eingeben.' -ForegroundColor Red
        }
    }
}
