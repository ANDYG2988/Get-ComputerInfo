<#
.SYNOPSIS
    Gathers comprehensive system information and exports it to a master CSV spreadsheet and an HTML report.
.PARAMETER OutputPath
    Optional folder path to save the CSV and HTML files. If omitted, a folder browser dialog is shown.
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

#region Helper Functions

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

function Get-BitLockerStatus {
    param([string]$SystemDrive)

    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    $bitlocker = Get-BitLockerVolume -MountPoint $SystemDrive -ErrorAction SilentlyContinue

    if ($bitlocker) {
        $encrypted = if ($bitlocker.VolumeStatus -eq 'FullyEncrypted') { "Yes" } else { "No ($($bitlocker.VolumeStatus))" }
        $key = (($bitlocker.KeyProtector | Where-Object { $_.KeyProtectorType -eq 'RecoveryPassword' }).RecoveryPassword) -join ", "
        return [PSCustomObject]@{
            Encrypted   = $encrypted
            RecoveryKey = if ([string]::IsNullOrWhiteSpace($key)) { "N/A" } else { $key }
        }
    }

    if (-not $isAdmin) {
        return [PSCustomObject]@{ Encrypted = "Unknown (Requires Admin)"; RecoveryKey = "Unknown (Requires Admin)" }
    }

    return [PSCustomObject]@{ Encrypted = "No"; RecoveryKey = "N/A" }
}

function Get-SystemPolicyStatus {
    # AutoPlay: HKCU DisableAutoplay = 1 OR HKLM NoDriveTypeAutoRun = 255 (0xFF)
    $hkcuAutoPlay = (Get-ItemProperty -Path "HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\AutoplayHandlers" -Name "DisableAutoplay" -ErrorAction SilentlyContinue).DisableAutoplay
    $hklmAutoRun  = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer" -Name "NoDriveTypeAutoRun" -ErrorAction SilentlyContinue).NoDriveTypeAutoRun

    $autoPlayStatus = if ($hkcuAutoPlay -eq 1 -or $hklmAutoRun -eq 255) { "Disabled" } else { "Enabled" }

    # Windows Updates ("Get the latest updates as soon as they're available"): IsContinuousInnovationOptedIn = 1
    $ciOptIn  = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UX\Settings" -Name "IsContinuousInnovationOptedIn" -ErrorAction SilentlyContinue).IsContinuousInnovationOptedIn
    $wuStatus = if ($ciOptIn -eq 1) { "Enabled" } else { "Disabled" }

    return [PSCustomObject]@{
        AutoPlay       = $autoPlayStatus
        WindowsUpdates = $wuStatus
    }
}

function Get-PasswordPolicy {
    $netOutput = net accounts 2>$null
    if ($LASTEXITCODE -ne 0 -or -not $netOutput) {
        return [PSCustomObject]@{
            Status  = "Unknown"
            Details = @([PSCustomObject]@{ Setting = "Password Policy"; Value = "Unable to retrieve password policy." })
        }
    }

    $parsed = @{}
    $details = @()
    foreach ($line in $netOutput) {
        if ($line -match '^\s*(.+?)\s*:\s*(.+?)\s*$') {
            $key = $matches[1].Trim()
            $val = $matches[2].Trim()
            $parsed[$key] = $val
            $details += [PSCustomObject]@{ Setting = $key; Value = $val }
        }
    }

    # Standard Windows local defaults: MinAge=0, MaxAge=42, MinLen=0, History=None, LockoutThreshold=Never
    $isDefault = (
        $parsed["Minimum password age (days)"] -eq "0" -and
        $parsed["Maximum password age (days)"] -eq "42" -and
        $parsed["Minimum password length"] -eq "0" -and
        $parsed["Length of password history maintained"] -in @("None", "0") -and
        $parsed["Lockout threshold"] -in @("Never", "0")
    )

    return [PSCustomObject]@{
        Status  = if ($isDefault) { "Default" } else { "Modified" }
        Details = $details
    }
}

function Get-WiFiDetails {
    $wifiDetails = @()
    $netshOutput = (netsh wlan show interfaces 2>$null) -join "`n"

    if ($LASTEXITCODE -eq 0 -and -not [string]::IsNullOrWhiteSpace($netshOutput)) {
        $blocks = [regex]::Matches($netshOutput, '(?s)(Name\s*:\s*.+?)(?=Name\s*:|\Z)')
        foreach ($block in $blocks) {
            $text = $block.Groups[1].Value
            $getField = {
                param($pattern)
                $m = [regex]::Match($text, $pattern, [System.Text.RegularExpressions.RegexOptions]::Multiline)
                if ($m.Success) { $m.Groups[1].Value.Trim() } else { "N/A" }
            }

            if ((& $getField '^\s*State\s*:\s*(.+)') -eq 'connected') {
                $wifiDetails += [PSCustomObject]@{
                    InterfaceName  = & $getField '^\s*Name\s*:\s*(.+)'
                    SSID           = & $getField '^\s*SSID\s*:\s*(.+)'
                    SignalStrength = & $getField '^\s*Signal\s*:\s*(.+)'
                    RadioType      = & $getField '^\s*Radio type\s*:\s*(.+)'
                    Authentication = & $getField '^\s*Authentication\s*:\s*(.+)'
                }
            }
        }
    }

    if ($wifiDetails.Count -eq 0) {
        $wifiDetails = @([PSCustomObject]@{
            InterfaceName  = "N/A"
            SSID           = "No active Wi-Fi connections found."
            SignalStrength = "N/A"
            RadioType      = "N/A"
            Authentication = "N/A"
        })
    }

    return $wifiDetails
}

function Get-InstalledSoftware {
    $paths = @(
        "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"
    )

    $programs = @(Get-ItemProperty -Path $paths -ErrorAction SilentlyContinue |
        Where-Object {
            $null -ne $_.DisplayName -and
            $_.SystemComponent -ne 1 -and
            $_.ReleaseType -ne "Update" -and
            $null -eq $_.ParentKeyName
        } |
        Sort-Object DisplayName |
        Select-Object -Unique DisplayName, DisplayVersion, Publisher, InstallDate)

    if ($programs.Count -eq 0) {
        return @([PSCustomObject]@{
            DisplayName    = "N/A"
            DisplayVersion = "No installed applications found."
            Publisher      = "N/A"
            InstallDate    = "N/A"
        })
    }

    return $programs
}

function Get-SystemInventory {
    $cs       = Get-CimInstance -ClassName Win32_ComputerSystem
    $os       = Get-CimInstance -ClassName Win32_OperatingSystem
    $cpuList  = @(Get-CimInstance -ClassName Win32_Processor)
    $cpu      = $cpuList | Select-Object -First 1
    $chassis  = (Get-CimInstance -ClassName Win32_SystemEnclosure).ChassisTypes
    $winVer   = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion" -ErrorAction SilentlyContinue

    $deviceName = $env:COMPUTERNAME
    $timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"

    $user = (Get-Process -Name explorer -IncludeUserName -ErrorAction SilentlyContinue | Select-Object -First 1).UserName
    if ([string]::IsNullOrWhiteSpace($user)) {
        $user = if ($cs.UserName) { $cs.UserName } else { "$env:USERDOMAIN\$env:USERNAME" }
    }

    $osVersion = if ($winVer.DisplayVersion) { $winVer.DisplayVersion } elseif ($winVer.ReleaseId) { $winVer.ReleaseId } else { $os.Version }
    $ramGB     = [Math]::Round($cs.TotalPhysicalMemory / 1GB, 2)
    $antivirus = (Get-CimInstance -Namespace root/SecurityCenter2 -ClassName AntiVirusProduct -ErrorAction SilentlyContinue | Select-Object -ExpandProperty displayName) -join ", "
    if ([string]::IsNullOrWhiteSpace($antivirus)) { $antivirus = "None Detected" }

    $bitlocker      = Get-BitLockerStatus -SystemDrive $os.SystemDrive
    $policy         = Get-SystemPolicyStatus
    $passwordPolicy = Get-PasswordPolicy
    $chassisType = if ($chassis | Where-Object { $_ -in 8, 9, 10, 14, 30, 31, 32 }) { "Laptop" } else { "Desktop" }
    $cpuName     = if ($cpu.Name) { $cpu.Name.Trim() } else { "Unknown" }

    $summary = [PSCustomObject]@{
        "Timestamp"       = $timestamp
        "Device Name"     = $deviceName
        "User"            = $user
        "Make"            = $cs.Manufacturer
        "Model"           = $cs.Model
        "Processor"       = $cpuName
        "RAM (GB)"        = $ramGB
        "OS"              = $os.Caption
        "OS Version"      = $osVersion
        "Antivirus"       = $antivirus
        "Type"            = $chassisType
        "Encrypted"       = $bitlocker.Encrypted
        "Recovery Key"    = $bitlocker.RecoveryKey
        "AutoPlay"        = $policy.AutoPlay
        "Windows Updates" = $policy.WindowsUpdates
        "Password Policy" = $passwordPolicy.Status
    }

    $sharedDrives = @(Get-PSDrive -PSProvider FileSystem | Where-Object { $_.DisplayRoot -like '\\*' } | Select-Object Root, DisplayRoot)
    if ($sharedDrives.Count -eq 0) {
        $sharedDrives = @([PSCustomObject]@{ Root = "N/A"; DisplayRoot = "No mapped network drives available." })
    }

    $ipConfig = @(Get-NetIPConfiguration -ErrorAction SilentlyContinue |
        Select-Object InterfaceAlias,
            @{Name = "IPv4 Address(es)"; Expression = { $_.IPv4Address.IPAddress -join ", " }},
            @{Name = "IPv4 Default Gateway(s)"; Expression = { $_.IPv4DefaultGateway.NextHop -join ", " }},
            @{Name = "DNS Server(s)"; Expression = { $_.DNSServer.ServerAddresses -join ", " }})
    if ($ipConfig.Count -eq 0) {
        $ipConfig = @([PSCustomObject]@{ "InterfaceAlias" = "N/A"; "IPv4 Address(es)" = "No IP configuration information available."; "IPv4 Default Gateway(s)" = "N/A"; "DNS Server(s)" = "N/A" })
    }

    $video = @(Get-CimInstance -ClassName Win32_VideoController |
        Select-Object Name, CurrentHorizontalResolution, CurrentVerticalResolution,
            @{Name = "Adapter RAM (GB)"; Expression = { if ($_.AdapterRAM) { [math]::Round($_.AdapterRAM / 1GB, 2) } else { "N/A" } }})
    if ($video.Count -eq 0) {
        $video = @([PSCustomObject]@{ Name = "N/A"; CurrentHorizontalResolution = "N/A"; CurrentVerticalResolution = "N/A"; "Adapter RAM (GB)" = "No video controller information available." })
    }

    $printers = @(Get-CimInstance -ClassName Win32_Printer -ErrorAction SilentlyContinue |
        Select-Object Name, DriverName, PortName, Default, Shared,
            @{Name = "Status"; Expression = { if ($_.WorkOffline) { "Offline" } else { "Online" } }})
    if ($printers.Count -eq 0) {
        $printers = @([PSCustomObject]@{ Name = "N/A"; DriverName = "No printers found."; PortName = "N/A"; Default = "N/A"; Shared = "N/A"; Status = "N/A" })
    }

    # Ordered list of report sections — add new sections here
    $sections = @(
        @{
            Title = "General System Information"
            Data  = [PSCustomObject]@{
                "Computer Name"    = $deviceName
                "Manufacturer"     = $cs.Manufacturer
                "Model"            = $cs.Model
                "System Type"      = $cs.SystemType
                "Chassis Type"     = $chassisType
                "OS Name"          = $os.Caption
                "OS Version"       = $osVersion
                "OS Build"         = $os.BuildNumber
                "Last Boot Time"   = $os.LastBootUpTime
                "BitLocker Status" = $bitlocker.Encrypted
                "AutoPlay"         = $policy.AutoPlay
                "Windows Updates"  = $policy.WindowsUpdates
            }
        },
        @{
            Title = "Processor Information"
            Data  = $cpuList | Select-Object Name, NumberOfCores, NumberOfLogicalProcessors, @{Name = "Max Clock (MHz)"; Expression = { $_.MaxClockSpeed }}, Manufacturer
        },
        @{
            Title = "Memory Modules (RAM)"
            Data  = @(Get-CimInstance -ClassName Win32_PhysicalMemory | Select-Object DeviceLocator, Manufacturer, PartNumber, SerialNumber, @{Name = "Capacity (GB)"; Expression = { [math]::Round($_.Capacity / 1GB, 2) }}, @{Name = "Speed (MHz)"; Expression = { $_.Speed }})
        },
        @{
            Title = "Logical Disk Information (Fixed)"
            Data  = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DriveType=3" | Select-Object DeviceID, FileSystem, VolumeName, @{Name = "Size (GB)"; Expression = { [math]::Round($_.Size / 1GB, 2) }}, @{Name = "Free Space (GB)"; Expression = { [math]::Round($_.FreeSpace / 1GB, 2) }}, @{Name = "Free (%)"; Expression = { if ($_.Size -gt 0) { [math]::Round(($_.FreeSpace / $_.Size) * 100, 1) } else { 0 } }})
        },
        @{
            Title = "Physical Disk Information"
            Data  = @(Get-CimInstance -ClassName Win32_DiskDrive | Select-Object Model, MediaType, Partitions, SerialNumber, @{Name = "Size (GB)"; Expression = { if ($_.Size) { [math]::Round($_.Size / 1GB, 2) } else { "N/A" } }})
        },
        @{
            Title = "Network Adapters"
            Data  = @(Get-CimInstance -ClassName Win32_NetworkAdapter | Where-Object { $null -ne $_.NetConnectionID } | Select-Object NetConnectionID, Description, MACAddress, @{Name = "Connection Status"; Expression = { if ($_.NetConnectionStatus -eq 2) { "Connected" } else { "Disconnected" } }})
        },
        @{ Title = "IP Configuration"; Data = $ipConfig },
        @{ Title = "Current Wi-Fi Connection Details"; Data = Get-WiFiDetails },
        @{ Title = "Video Controller Information"; Data = $video },
        @{ Title = "Mapped Network Drives"; Data = $sharedDrives },
        @{ Title = "Printers"; Data = $printers },
        @{ Title = "Password Policy ($($passwordPolicy.Status))"; Data = $passwordPolicy.Details },
        @{
            Title = "Installed Updates (Hotfixes)"
            Data  = @(Get-HotFix -ErrorAction SilentlyContinue | Sort-Object InstalledOn -Descending | Select-Object Description, HotFixID, InstalledBy, @{Name = "InstalledOn"; Expression = { if ($_.InstalledOn) { $_.InstalledOn.ToString("yyyy-MM-dd") } else { "N/A" } }})
        },
        @{ Title = "Installed Applications"; Data = Get-InstalledSoftware }
    )

    return @{
        DeviceName = $deviceName
        Timestamp  = $timestamp
        Summary    = $summary
        Sections   = $sections
    }
}

function New-HtmlReport {
    param([hashtable]$Inventory)

    $s = $Inventory.Summary
    $navLinks = @()
    $tableBlocks = @()
    for ($i = 0; $i -lt $Inventory.Sections.Count; $i++) {
        $sec = $Inventory.Sections[$i]
        $secId = "section-$i"
        $navLinks += "<a href='#$secId'>$($sec.Title)</a>"
        $fragment = $sec.Data | ConvertTo-Html -Fragment -As Table -PreContent "<h2 id='$secId'>$($sec.Title)</h2>"
        $tableBlocks += "<div class='table-wrap'>$fragment</div>"
    }
    $navHtml   = $navLinks -join "`n            "
    $tableHtml = $tableBlocks -join "`n        "

    return @"
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>System Report - $($Inventory.DeviceName) ($($Inventory.Timestamp))</title>
    <style>
        :root {
            --bg: #111827; --surface: #1f2937; --surface-alt: #283548;
            --text: #e5e7eb; --muted: #9ca3af; --accent: #3b82f6;
            --border: #374151; --th-bg: #263142; --row-even: #232e3f;
        }
        body.light {
            --bg: #f0f2f5; --surface: #ffffff; --surface-alt: #f8f9fa;
            --text: #333333; --muted: #666666; --accent: #0056b3;
            --border: #dee2e6; --th-bg: #f1f3f5; --row-even: #f8f9fa;
        }
        html { scroll-behavior: smooth; }
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; margin: 20px; background-color: var(--bg); color: var(--text); transition: background-color 0.2s, color 0.2s; }
        .container { max-width: 1200px; margin: auto; padding: 28px; background-color: var(--surface); border-radius: 8px; box-shadow: 0 4px 16px rgba(0,0,0,0.25); position: relative; }
        .theme-toggle { position: absolute; top: 20px; right: 24px; background: var(--surface-alt); color: var(--text); border: 1px solid var(--border); padding: 6px 12px; border-radius: 6px; cursor: pointer; font-size: 0.85em; }
        .theme-toggle:hover { border-color: var(--accent); }
        h1 { color: var(--accent); text-align: center; margin-bottom: 4px; }
        .subtitle { text-align: center; color: var(--muted); font-size: 0.95em; margin-bottom: 24px; }
        .summary-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; margin-bottom: 28px; }
        @media (max-width: 600px) { .summary-grid { grid-template-columns: 1fr; } }
        .summary-card { background: var(--surface-alt); border-left: 4px solid var(--accent); padding: 12px 14px; border-radius: 4px; }
        .summary-card .label { font-size: 0.78em; text-transform: uppercase; color: var(--muted); letter-spacing: 0.04em; }
        .summary-card .value { font-size: 1.05em; font-weight: 600; color: var(--text); margin-top: 4px; word-break: break-word; }
        .section-nav { margin-bottom: 24px; padding: 12px 14px; background: var(--surface-alt); border-radius: 6px; border: 1px solid var(--border); }
        .section-nav .nav-title { font-size: 0.78em; text-transform: uppercase; color: var(--muted); letter-spacing: 0.04em; margin-bottom: 8px; font-weight: 600; }
        .section-nav .nav-links { display: flex; flex-wrap: wrap; gap: 8px; }
        .section-nav a { color: var(--text); text-decoration: none; font-size: 0.85em; padding: 5px 10px; border-radius: 4px; background: var(--surface); border: 1px solid var(--border); transition: border-color 0.15s, color 0.15s; }
        .section-nav a:hover { border-color: var(--accent); color: var(--accent); }
        h2 { color: var(--accent); border-bottom: 2px solid var(--border); padding-bottom: 6px; margin-top: 30px; font-size: 1.2em; }
        .table-wrap { overflow-x: auto; }
        table { width: 100%; border-collapse: collapse; margin-bottom: 20px; font-size: 0.92em; }
        th, td { border: 1px solid var(--border); padding: 8px 12px; text-align: left; }
        th { background-color: var(--th-bg); font-weight: 600; color: var(--text); }
        tr:nth-child(even) { background-color: var(--row-even); }
        .footer { text-align: center; margin-top: 40px; font-size: 0.85em; color: var(--muted); border-top: 1px solid var(--border); padding-top: 16px; }
        @media print { body { background: #fff; color: #000; margin: 0; } .container { box-shadow: none; background: #fff; } .theme-toggle, .section-nav { display: none; } }
    </style>
</head>
<body>
    <div class="container">
        <button class="theme-toggle" onclick="document.body.classList.toggle('light'); this.textContent = document.body.classList.contains('light') ? 'Dark Mode' : 'Light Mode';">Light Mode</button>
        <h1>System Report: $($Inventory.DeviceName)</h1>
        <p class="subtitle">Generated by AndyWare on $($Inventory.Timestamp)</p>

        <div class="summary-grid">
            <div class="summary-card"><div class="label">User</div><div class="value">$($s.User)</div></div>
            <div class="summary-card"><div class="label">Model</div><div class="value">$($s.Make) $($s.Model)</div></div>
            <div class="summary-card"><div class="label">OS</div><div class="value">$($s.OS) ($($s.'OS Version'))</div></div>
            <div class="summary-card"><div class="label">RAM</div><div class="value">$($s.'RAM (GB)') GB</div></div>
            <div class="summary-card"><div class="label">BitLocker</div><div class="value">$($s.Encrypted)</div></div>
            <div class="summary-card"><div class="label">Antivirus</div><div class="value">$($s.Antivirus)</div></div>
            <div class="summary-card"><div class="label">AutoPlay</div><div class="value">$($s.AutoPlay)</div></div>
            <div class="summary-card"><div class="label">Windows Updates</div><div class="value">$($s.'Windows Updates')</div></div>
        </div>

        <nav class="section-nav">
            <div class="nav-title">Navigation Shortcuts</div>
            <div class="nav-links">
                $navHtml
            </div>
        </nav>

        $tableHtml

        <div class="footer">Generated by AndyWare</div>
    </div>
</body>
</html>
"@
}

#endregion

# --- Main Execution ---
$runPath = Get-OutputFolder -Path $OutputPath
if (-not $runPath) {
    Write-Host "Export cancelled by user." -ForegroundColor Yellow
    return
}

Write-Host "`nPlease wait, gathering system information..." -ForegroundColor Green
$inventory = Get-SystemInventory

$fileStamp  = Get-Date -Format "ddMMyy-HHmmss"
$masterPath = Join-Path $runPath "AllSystems.csv"
$outPath    = Join-Path $runPath "$($inventory.DeviceName)-$fileStamp.html"

$inventory.Summary | Export-Csv -Path $masterPath -NoTypeInformation -Encoding UTF8 -Append
New-HtmlReport -Inventory $inventory | Out-File -FilePath $outPath -Encoding UTF8

Write-Host "`nAll System Information Gathered & Exported:" -ForegroundColor Green
Write-Host "  CSV  : $masterPath" -ForegroundColor Cyan
Write-Host "  HTML : $outPath" -ForegroundColor Cyan

if (-not $NoOpen) {
    Invoke-Item $runPath
}
