# setup.fgm-mm.de

Self-service page + one-liner for registering (refurbished) PCs in **Windows Autopilot**.
Hosted on GitHub Pages at <https://setup.fgm-mm.de>.

```powershell
irm https://setup.fgm-mm.de/go.ps1 | iex
```

## Files

| File | Purpose |
| --- | --- |
| `index.html` | Step-by-step instructions for installers (German, no external dependencies) |
| `go.ps1` | Bootstrap (ASCII only). Downloads `autopilot.ps1` with retries, saves it to `%ProgramData%\FGM-Autopilot`, self-elevates if needed, runs it |
| `autopilot.ps1` | The actual registration logic (UTF-8 with BOM) |
| `CNAME`, `.nojekyll`, `robots.txt` | Pages config; site is `noindex` |
| `.github/workflows/validate.yml` | Parses both scripts with Windows PowerShell 5.1 + PSScriptAnalyzer on every push |

## What `autopilot.ps1` does

It does not depend on `Get-WindowsAutopilotInfo` (the official script was broken for months). It talks to Graph directly. The manual fallback on the page uses [`Get-WindowsAutopilotInfoCommunity`](https://www.powershellgallery.com/packages/Get-WindowsAutopilotInfoCommunity) instead.

1. **Prep** – admin check, detects OOBE vs. desktop, forces TLS 1.2, warns on Windows Home, reads any cached Autopilot profile (previous owner).
2. **Network & clock** – waits for login.microsoftonline.com / graph.microsoft.com, fixes the system clock from the HTTP `Date` header if it is >5 min off (dead CMOS batteries on refurb hardware break TLS and token validation).
3. **Hardware hash** – `MDM_DevDetail_Ext01` via CIM with retries, writes an Intune-importable CSV to `%ProgramData%\FGM-Autopilot` **and every USB stick** (`<drive>:\Autopilot\`).
4. **Sign-in** – OAuth device code flow via plain REST (no modules needed). If device code is blocked (e.g. Conditional Access), falls back to `Connect-MgGraph` (interactive) after installing `Microsoft.Graph.Authentication`.
5. **Import** – idempotent: skips the import if the serial already exists (updates the group tag if needed), handles `806 ZtdDeviceAlreadyAssigned` and explains `808 ZtdDeviceAssignedToOtherTenant` (refurb device still registered at the previous owner), cleans up the import record, triggers an Autopilot sync.
6. **Profile** – polls `deploymentProfileAssignmentStatus` (default 30 min, `S` to skip), re-syncs every 11 min.
7. **Finish** – OOBE: removes the cached ZTD profile file and reboots after a 15 s countdown. Desktop: offers `systemreset -factoryreset`.

Graph calls retry on network errors / 408 / 429 (honours `Retry-After`) / 5xx, refresh the token on 401, and stop with a clear message on 403.

Parameters (pass via `$AutopilotArgs = @{ ... }` before the one-liner, or directly when running the file):
`-GroupTag`, `-AuthMethod DeviceCode|Interactive`, `-ProfileTimeoutMinutes`, `-OfflineOnly`, `-SkipProfileWait`, `-NoRestart`.

## Configuration (top of `autopilot.ps1`)

| Key | Default | Recommendation |
| --- | --- | --- |
| `TenantId` | `organizations` | Set the tenant GUID so only FGM accounts can sign in |
| `ExpectedTenantId` | empty | Tenant GUID – aborts if someone signs in to the wrong tenant |
| `ClientId` | `14d82eec-…` (Microsoft Graph Command Line Tools) | Own app registration: public client, "Allow public client flows" = yes, delegated `DeviceManagementServiceConfig.ReadWrite.All` with admin consent |
| `GroupTag` | empty | Set if your Autopilot profile groups use group tags |

## Requirements

- Account with an Intune role that can import Autopilot devices (e.g. Intune Administrator / Policy and Profile Manager).
- Admin consent for `DeviceManagementServiceConfig.ReadWrite.All` on the client app.
- Device code flow not blocked by Conditional Access for that account (otherwise the interactive fallback is used).
- A dynamic group like `(device.devicePhysicalIDs -any (_ -startsWith "[ZTDId]"))` with an Autopilot deployment profile assigned.

## Hosting

GitHub Pages from `main` / root, custom domain `setup.fgm-mm.de`, *Enforce HTTPS* on.
DNS (Terraform repo `FGM-MM/DNS-fgm-mm.de`): `CNAME setup -> fgm-mm.github.io`.
