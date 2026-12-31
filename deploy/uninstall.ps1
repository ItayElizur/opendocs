# Run this ON THE TARGET MACHINE to remove the add-in(s) installed by
# install.ps1.
#
# Usage (default: removes the machine-wide install made by install.ps1; needs an ELEVATED PowerShell):
#   .\uninstall.ps1                        # removes Word, Excel, PowerPoint, and Outlook for all users
#   .\uninstall.ps1 -App Word              # removes just Word
#   .\uninstall.ps1 -RemoveTrustedCert     # also untrusts the signing certificate
#   .\uninstall.ps1 -CurrentUser           # removes an install made with install.ps1 -CurrentUser (no admin needed)
#   .\uninstall.ps1 -WhatIf                # list what it would remove and remove nothing
#   .\uninstall.ps1 -CurrentUser -RemoveUserData   # also deletes this account's chats, settings, keys, skills and memory notes
#
# The user's data (%LOCALAPPDATA%\OpenDocs\<App>\: chats, settings, API keys, own and Marketplace skills) is kept unless
# -RemoveUserData is given, and then only the account running this script loses it.

[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidateSet('Word', 'Excel', 'PowerPoint', 'Outlook', 'All')]
    [string]$App = 'All',
    [string]$InstallRoot,
    [switch]$RemoveTrustedCert,
    [switch]$CurrentUser,
    [switch]$RemoveUserData
)

$ErrorActionPreference = 'Stop'
$AllUsers = -not $CurrentUser
$Apps = if ($App -eq 'All') { @('Word', 'Excel', 'PowerPoint', 'Outlook') } else { @($App) }
$OfficeApps = @{ Word = 'Word'; Excel = 'Excel'; PowerPoint = 'PowerPoint'; Outlook = 'Outlook' }

if ($AllUsers) {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    if (-not ([Security.Principal.WindowsPrincipal]$identity).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        $needAdmin = "Removing a machine-wide install touches Program Files and HKLM, so it needs an elevated PowerShell (Run as administrator). Use -CurrentUser to remove a per-user install."
        if ($WhatIfPreference) { Write-Host "NOTE: $needAdmin (continuing only because of -WhatIf; nothing will be changed)." -ForegroundColor Yellow }
        else { throw $needAdmin }
    }
}

if (-not $InstallRoot) {
    if ($AllUsers) {
        $programFiles = if ($env:ProgramW6432) { $env:ProgramW6432 } else { $env:ProgramFiles }
        $InstallRoot = Join-Path $programFiles 'OpenDocs'
    }
    else {
        $InstallRoot = "$env:LOCALAPPDATA\Programs\OpenDocs"
    }
}
# An older -CurrentUser install put the program in %LOCALAPPDATA%\OpenDocs (now the data folder): remove its program files too.
$installRoots = @($InstallRoot)
if (-not $AllUsers -and -not $PSBoundParameters.ContainsKey('InstallRoot')) { $installRoots += "$env:LOCALAPPDATA\OpenDocs" }
$registryRoots = if ($AllUsers) { @('HKLM:\SOFTWARE\Microsoft\Office', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office') } else { @('HKCU:\Software\Microsoft\Office') }
$removed = if ($WhatIfPreference) { 'Would remove' } else { 'Removed' }

foreach ($appName in $Apps) {
    $projName = "${appName}AiAddIn"
    foreach ($officeRoot in $registryRoots) {
        $regKey = "$officeRoot\$($OfficeApps[$appName])\Addins\$projName"
        if (Test-Path $regKey) {
            Remove-Item $regKey -Recurse -Force
            Write-Host "$removed registration for $projName ($regKey)."
        }
    }
    foreach ($root in $installRoots) {
        $destDir = Join-Path $root $projName
        if (Test-Path $destDir) {
            Remove-Item $destDir -Recurse -Force
            Write-Host "$removed installed files at $destDir."
        }
    }
    if ($RemoveUserData) {
        $dataDir = "$env:LOCALAPPDATA\OpenDocs\$appName"
        if (Test-Path $dataDir) {
            Remove-Item $dataDir -Recurse -Force
            Write-Host "$removed this account's data at $dataDir."
        }
    }

    if ($appName -eq 'Outlook' -and -not $AllUsers) {
        foreach ($ver in @('16.0', '15.0')) {
            $dna = "HKCU:\Software\Microsoft\Office\$ver\Outlook\Resiliency\DoNotDisableAddinList"
            if (Test-Path $dna) { Remove-ItemProperty -Path $dna -Name $projName -ErrorAction SilentlyContinue }
        }
    }
}

if (($App -eq 'All' -or $App -eq 'Word') -and [Environment]::GetEnvironmentVariable('OPENDOCS_FRAMELESS_PANE', 'User') -and $PSCmdlet.ShouldProcess('OPENDOCS_FRAMELESS_PANE', 'remove user environment variable')) {
    [Environment]::SetEnvironmentVariable('OPENDOCS_FRAMELESS_PANE', $null, 'User')
    Write-Host "$removed the user environment variable OPENDOCS_FRAMELESS_PANE."
}

foreach ($root in $installRoots) {
    $policyPath = Join-Path $root 'policy.json'
    if ($App -eq 'All' -and (Test-Path $policyPath)) {
        Remove-Item $policyPath -Force
        Write-Host "$removed the editing-mode policy at $policyPath."
    }
    $skillsPath = Join-Path $root 'skills'
    if ($App -eq 'All' -and (Test-Path $skillsPath)) {
        Remove-Item $skillsPath -Recurse -Force
        Write-Host "$removed the installed skills at $skillsPath."
    }
}

# The memory notes are shared by all four apps, so they go only when every app is removed.
if ($RemoveUserData -and $App -eq 'All') {
    $memoryDir = "$env:LOCALAPPDATA\OpenDocs\Memory"
    if (Test-Path $memoryDir) {
        if ($PSCmdlet.ShouldProcess($memoryDir, 'Remove')) { Remove-Item $memoryDir -Recurse -Force }
        Write-Host "$removed this account's memory notes at $memoryDir."
    }
}

if ($RemoveTrustedCert) {
    $Thumbprint = 'D7C0D2DECAE0E7D967DE0A2C1B5DBFF185A932FD'
    $location = if ($AllUsers) { 'LocalMachine' } else { 'CurrentUser' }
    $cert = Get-ChildItem "Cert:\$location\TrustedPublisher\$Thumbprint" -ErrorAction SilentlyContinue
    if ($cert) {
        Remove-Item $cert.PSPath -Force
        Write-Host "$removed trusted certificate from $location."
    }
}

Write-Host "Uninstall complete. Restart Office applications for changes to take effect."
