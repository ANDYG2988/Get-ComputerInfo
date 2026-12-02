<#
.SYNOPSIS
    Gathers saved Wi-Fi profiles (with passwords, requires Admin), internal/external IP, gateway, subnet, and ISP details, and exports them to CSV spreadsheets.
.PARAMETER OutputPath
    Optional folder path to save the CSV files. If omitted, a folder browser dialog is shown.
.PARAMETER NoOpen
    If specified, does not automatically open the output folder after completion.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$OutputPath,

    [Parameter(Mandatory = $false)]
    [switch]$NoOpen
)

function Get-OutputFolder {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path)) {
        Add-Type -AssemblyName System.Windows.Forms
        $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
        $dialog.Description = "Select folder to save reports"
        $dialog.ShowNewFolderButton = $true

        if ($dialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
            return $null
        }
        return $dialog.SelectedPath
    }

    if (-not (Test-Path -Path $Path)) {
        New-Item -ItemType Directory -Path $Path -Force | Out-Null
    }
    return (Resolve-Path -Path $Path).Path
}

function Get-SavedWiFiProfiles {
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) {
        Write-Warning "Not running as Administrator. Wi-Fi passwords may not be visible."
    }

    $ifaceOutput = (netsh wlan show interfaces 2>$null) -join "`n"
    if ($LASTEXITCODE -ne 0 -or -not ($ifaceOutput -match '(?m)^\s*State\s*:\s*connected\s*$')) {
        return @([PSCustomObject]@{
            SSID           = "N/A"
            Authentication = "N/A"
            Cipher         = "N/A"
            Password       = "No active Wi-Fi connection."
        })
    }

    $currentSsid = if ($ifaceOutput -match '(?m)^\s*SSID\s*:\s*(.+)$') { $matches[1].Trim() } else { $null }
    if ([string]::IsNullOrWhiteSpace($currentSsid)) {
        return @([PSCustomObject]@{
            SSID           = "N/A"
            Authentication = "N/A"
            Cipher         = "N/A"
            Password       = "Unable to determine connected SSID."
        })
    }

    $detail = (netsh wlan show profile name="$currentSsid" key=clear 2>$null) -join "`n"
    $auth   = if ($detail -match '(?m)^\s*Authentication\s*:\s*(.+)$') { $matches[1].Trim() } else { "N/A" }
    $cipher = if ($detail -match '(?m)^\s*Cipher\s*:\s*(.+)$') { $matches[1].Trim() } else { "N/A" }
    $key    = if ($detail -match '(?m)^\s*Key Content\s*:\s*(.+)$') { $matches[1].Trim() } else { if ($isAdmin) { "None / Open" } else { "Requires Admin" } }

    return @([PSCustomObject]@{
        SSID           = $currentSsid
        Authentication = $auth
        Cipher         = $cipher
        Password       = $key
    })
}

function Get-InternetSpeed {
    $downloadMbps = "Unavailable"
    $uploadMbps   = "Unavailable"

    # Download test (10 MB from Cloudflare)
    try {
        Write-Host "  Running download speed test..." -ForegroundColor Gray
        $dlBytes = 10000000
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $null = Invoke-WebRequest -Uri "https://speed.cloudflare.com/__down?bytes=$dlBytes" -UseBasicParsing -TimeoutSec 20 -ErrorAction Stop
        $sw.Stop()
        if ($sw.Elapsed.TotalSeconds -gt 0) {
            $downloadMbps = [Math]::Round(($dlBytes * 8) / ($sw.Elapsed.TotalSeconds * 1000000), 2)
        }
    } catch {
        Write-Warning "Download speed test failed."
    }

    # Upload test (2 MB to Cloudflare)
    try {
        Write-Host "  Running upload speed test..." -ForegroundColor Gray
        $ulBytes = 2000000
        $payload = New-Object byte[] $ulBytes
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $null = Invoke-RestMethod -Uri "https://speed.cloudflare.com/__up" -Method Post -Body $payload -ContentType "application/octet-stream" -TimeoutSec 20 -ErrorAction Stop
        $sw.Stop()
        if ($sw.Elapsed.TotalSeconds -gt 0) {
            $uploadMbps = [Math]::Round(($ulBytes * 8) / ($sw.Elapsed.TotalSeconds * 1000000), 2)
        }
    } catch {
        Write-Warning "Upload speed test failed."
    }

    return [PSCustomObject]@{
        DownloadMbps = $downloadMbps
        UploadMbps   = $uploadMbps
    }
}

function Get-NetworkSummary {
    # Active IPv4 interface with a default gateway
    $activeConfig = Get-NetIPConfiguration -ErrorAction SilentlyContinue |
        Where-Object { $null -ne $_.IPv4DefaultGateway } |
        Select-Object -First 1

    $gateway  = if ($activeConfig) { ($activeConfig.IPv4DefaultGateway.NextHop) -join ", " } else { "N/A" }
    $localIP  = if ($activeConfig -and $activeConfig.IPv4Address) { $activeConfig.IPv4Address.IPAddress -join ", " } else { "N/A" }
    $prefix   = if ($activeConfig -and $activeConfig.IPv4Address) { "/$($activeConfig.IPv4Address[0].PrefixLength)" } else { "" }
    $dns      = if ($activeConfig -and $activeConfig.DNSServer) { ($activeConfig.DNSServer.ServerAddresses) -join ", " } else { "N/A" }
    $connType = if ($activeConfig) { $activeConfig.InterfaceAlias } else { "N/A" }

    # External IP & ISP
    $externalIP = "Unavailable"
    $provider   = "Unavailable"
    try {
        $ipInfo = Invoke-RestMethod -Uri "https://ipinfo.io/json" -TimeoutSec 5 -ErrorAction Stop
        $externalIP = $ipInfo.ip
        $provider   = $ipInfo.org
    } catch {
        Write-Warning "Could not reach ipinfo.io for external IP/ISP details."
    }

    $speed = Get-InternetSpeed
    $wifi  = (Get-SavedWiFiProfiles | Select-Object -First 1)

    # Combined into a single CSV
    return @(
        [PSCustomObject]@{ Section = "Wi-Fi"; Field = "SSID"; Value = $wifi.SSID },
        [PSCustomObject]@{ Section = "Wi-Fi"; Field = "Authentication"; Value = $wifi.Authentication },
        [PSCustomObject]@{ Section = "Wi-Fi"; Field = "Cipher"; Value = $wifi.Cipher },
        [PSCustomObject]@{ Section = "Wi-Fi"; Field = "Password"; Value = $wifi.Password },

        [PSCustomObject]@{ Section = "Router Main"; Field = "Router LAN IP address"; Value = $gateway },

        [PSCustomObject]@{ Section = "Internet Main Line"; Field = "Type of connection"; Value = $connType },
        [PSCustomObject]@{ Section = "Internet Main Line"; Field = "Provider"; Value = $provider },
        [PSCustomObject]@{ Section = "Internet Main Line"; Field = "IP address (External)"; Value = $externalIP },
        [PSCustomObject]@{ Section = "Internet Main Line"; Field = "IP address (Internal)"; Value = $localIP },
        [PSCustomObject]@{ Section = "Internet Main Line"; Field = "Gateway"; Value = $gateway },
        [PSCustomObject]@{ Section = "Internet Main Line"; Field = "Subnet"; Value = $prefix },
        [PSCustomObject]@{ Section = "Internet Main Line"; Field = "DNS Servers"; Value = $dns },
        [PSCustomObject]@{ Section = "Internet Main Line"; Field = "Download Speed (Mbps)"; Value = $speed.DownloadMbps },
        [PSCustomObject]@{ Section = "Internet Main Line"; Field = "Upload Speed (Mbps)"; Value = $speed.UploadMbps }
    )
}

# --- Main Execution ---
$runPath = Get-OutputFolder -Path $OutputPath
if (-not $runPath) {
    Write-Host "Export cancelled by user." -ForegroundColor Yellow
    return
}

Write-Host "`nGathering Wi-Fi profiles and network details..." -ForegroundColor Green

$networkPath = Join-Path $runPath "SiteNetworkInfo.csv"

Get-NetworkSummary | Export-Csv -Path $networkPath -NoTypeInformation -Encoding UTF8

Write-Host "`nExport complete:" -ForegroundColor Green
Write-Host "  Network Info : $networkPath" -ForegroundColor Cyan

if (-not $NoOpen) {
    Invoke-Item $runPath
}
