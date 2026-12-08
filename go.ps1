# FGM Autopilot Setup - Bootstrap
#
#   irm https://setup.fgm-mm.de/go.ps1 | iex
#
# Downloads autopilot.ps1 (with retries), stores it under %ProgramData%\FGM-Autopilot
# and runs it - elevated if necessary. This file is intentionally ASCII-only so it
# survives any encoding guess made by Invoke-RestMethod.
#
# Optional parameters can be passed via a hashtable defined before the one-liner:
#   $AutopilotArgs = @{ GroupTag = 'XYZ' }; irm https://setup.fgm-mm.de/go.ps1 | iex

& {
    $ErrorActionPreference = 'Stop'
    $ProgressPreference    = 'SilentlyContinue'
    $baseUrl = 'https://setup.fgm-mm.de'

    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072 } catch { }  # TLS 1.2
    try { [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials } catch { }
    try { Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force -ErrorAction SilentlyContinue } catch { }

    $dir = Join-Path $env:ProgramData 'FGM-Autopilot'
    $null = New-Item -ItemType Directory -Path $dir -Force
    $target = Join-Path $dir 'autopilot.ps1'

    Write-Host ''
    Write-Host '  FGM Geraete-Setup wird geladen ...' -ForegroundColor Cyan

    $text = $null
    for ($i = 1; $i -le 5 -and -not $text; $i++) {
        try {
            $wc = New-Object System.Net.WebClient
            $wc.Headers['Cache-Control'] = 'no-cache'
            $bytes = $wc.DownloadData("$baseUrl/autopilot.ps1?v=" + [guid]::NewGuid().ToString('N'))
            $candidate = [Text.Encoding]::UTF8.GetString($bytes).TrimStart([char]0xFEFF)
            if ($candidate -match '# FGM-AUTOPILOT-END') { $text = $candidate }
            else { throw 'Download unvollstaendig' }
        } catch {
            Write-Host ("  Download fehlgeschlagen ({0}/5): {1}" -f $i, $_.Exception.Message) -ForegroundColor Yellow
            Start-Sleep -Seconds (3 * $i)
        }
    }

    if ($text) {
        # Save as UTF-8 with BOM so Windows PowerShell 5.1 reads umlauts correctly
        [IO.File]::WriteAllText($target, $text, (New-Object System.Text.UTF8Encoding $true))
    } elseif (Test-Path $target) {
        Write-Host '  Verwende zuvor geladene Version.' -ForegroundColor Yellow
        $text = [IO.File]::ReadAllText($target)
    } else {
        Write-Host ''
        Write-Host '  FEHLER: Setup-Skript konnte nicht geladen werden.' -ForegroundColor Red
        Write-Host '  - Ist der PC mit dem Internet verbunden (LAN-Kabel)?' -ForegroundColor Red
        Write-Host '  - Stimmen Datum und Uhrzeit im BIOS?' -ForegroundColor Red
        Write-Host "  - Weitere Hilfe: $baseUrl" -ForegroundColor Red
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
