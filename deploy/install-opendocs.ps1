# Installs OpenDocs on one computer from a folder you provide, prerequisites first. Run it ON THE TARGET COMPUTER.
#
#   .\install-opendocs.ps1 -SourceDir \\server\share\OpenDocs                       # elevated: for all users
#   .\install-opendocs.ps1 -SourceDir D:\OpenDocs -PolicyFile D:\it\policy.json     # also put your own policy in place
#   .\install-opendocs.ps1 -SourceDir D:\OpenDocs -WhatIf                           # show what it would do, change nothing
#
# -SourceDir holds (searched in subfolders too; x64 names on 64-bit Windows, x86 on 32-bit):
#   OpenDocs-<version>-x64.msi                                   required
#   vstor40_x64.msi (+ vstor40_x64.cab next to it)                the VSTO runtime MSI (deploy\msi\prerequisites\VSTO-Runtime)
#   MicrosoftEdgeWebView2RuntimeInstallerX64.exe                   the WebView2 runtime, standalone installer
#   ndp48*.exe                                                     .NET Framework 4.8 offline installer (only for old Windows)
#   policy.json                                                    optional, or pass -PolicyFile
# A prerequisite installer only has to be there when the computer needs it.
#
# What it does, in order:
#   1. Prerequisites. Each is checked against what -SourceDir has: an older one is replaced, a missing one installed.
#      - VSTO runtime: installed version < the MSI's version -> its older MSI installs are removed, then the new one is installed.
#      - WebView2: missing, or older than -MinWebView2Version -> the installer runs (it upgrades in place; Windows does
#        not allow removing WebView2, it is part of Windows 11).
#      - .NET Framework: Release < -MinNetRelease -> the installer runs (.NET cannot be removed, only upgraded).
#   2. OpenDocs. Any installed version other than the MSI's is removed (MSI installs by msiexec /x; an install.ps1
#      install: its registrations and its program files under the usual install folders), then the MSI is installed.
#      The same version already installed is left alone (pass -Force to reinstall it).
#   3. policy.json, if given: checked with OpenDocs' own parser, then copied over the installed one. An upgrade puts
#      the MSI's built-in copy back, so run this script again for every upgrade.
#
# Elevated, it installs for all users; not elevated, for the current user only (and cannot install the VSTO runtime or
# .NET, which need admin). Close Word, Excel, PowerPoint and Outlook first. Logs go to %TEMP%\OpenDocs-setup-<time>\.
# Exit code 0 = done, 3010 = done but Windows needs a restart, anything else = failed (the message says why).

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$SourceDir,
    [string]$PolicyFile,
    [string]$MinWebView2Version = '0.0.0.0',
    [int]$MinNetRelease = 528040,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
$UpgradeCode = '{A51AEEE1-4241-4A44-8A75-4E09D9C3358F}' # OpenDocs.wxs
$Apps = @('Word', 'Excel', 'PowerPoint', 'Outlook')
$Arch = if ([Environment]::Is64BitOperatingSystem) { 'x64' } else { 'x86' }
$AllUsers = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$LogDir = Join-Path $env:TEMP ('OpenDocs-setup-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
$script:NeedsRestart = $false

function Say([string]$text, [string]$color = 'Gray') { Write-Host $text -ForegroundColor $color }
function Fail([string]$text) { Write-Host "FAILED: $text" -ForegroundColor Red; exit 1 }

# One file in -SourceDir (subfolders too) matching a name pattern, or $null. Several matches: the highest version in
# the name (OpenDocs-0.23.0-x64.msi over OpenDocs-0.4.0-x64.msi).
function Find-Source([string]$pattern) {
    Get-ChildItem -Path $SourceDir -Filter $pattern -Recurse -File -ErrorAction SilentlyContinue |
        Sort-Object { ConvertTo-Version (($_.BaseName -replace '^[^\d]*', '') -replace '-.*$', '') }, Name -Descending | Select-Object -First 1
}

function Get-MsiProperty([string]$msi, [string]$name) {
    $wi = New-Object -ComObject WindowsInstaller.Installer
    $db = $wi.GetType().InvokeMember('OpenDatabase', 'InvokeMethod', $null, $wi, @($msi, 0))
    $view = $db.GetType().InvokeMember('OpenView', 'InvokeMethod', $null, $db, @("SELECT Value FROM Property WHERE Property='$name'"))
    $view.GetType().InvokeMember('Execute', 'InvokeMethod', $null, $view, $null) | Out-Null
    $row = $view.GetType().InvokeMember('Fetch', 'InvokeMethod', $null, $view, $null)
    if ($row) { $row.GetType().InvokeMember('StringData', 'GetProperty', $null, $row, @(1)) } else { $null }
}

function ConvertTo-Version([string]$s) {
    $v = $null
    if ($s -and [version]::TryParse(($s -replace '[^0-9.]', ''), [ref]$v)) { $v } else { [version]'0.0' }
}

# Runs an installer and waits. 0 and 3010 (restart needed) count as success.
function Invoke-Installer([string]$file, [string[]]$arguments, [string]$what, [string]$log) {
    if (-not $PSCmdlet.ShouldProcess($what, "$file $($arguments -join ' ')")) { return }
    Say "  $what ..."
    $p = Start-Process -FilePath $file -ArgumentList $arguments -Wait -PassThru
    if ($p.ExitCode -eq 3010) { $script:NeedsRestart = $true; return }
    if ($p.ExitCode -ne 0) {
        # OpenDocs.wxs says why it refused (a missing prerequisite, another install in the way) in the log.
        if ($log -and (Test-Path $log)) {
            Select-String -Path $log -Pattern 'cannot be installed|already installed|Remove it first|Install these first' -Encoding Unicode |
                Select-Object -First 3 | ForEach-Object { Write-Host "  $($_.Line.Trim())" -ForegroundColor Yellow }
        }
        Fail "$what returned exit code $($p.ExitCode). Logs: $LogDir"
    }
}

function Invoke-Msi([string[]]$arguments, [string]$what, [string]$log) {
    Invoke-Installer 'msiexec.exe' ($arguments + @('/qn', '/norestart', '/l*v', "`"$log`"")) $what $log
}

# ---- preflight ----
if (-not (Test-Path $SourceDir)) { Fail "-SourceDir $SourceDir does not exist." }
$openDocsMsi = Find-Source "OpenDocs-*-$Arch.msi"
if (-not $openDocsMsi) { Fail "No OpenDocs-<version>-$Arch.msi in $SourceDir." }
$target = ConvertTo-Version (Get-MsiProperty $openDocsMsi.FullName 'ProductVersion')
if ($PolicyFile -and -not (Test-Path $PolicyFile)) { Fail "-PolicyFile $PolicyFile does not exist." }
if (-not $PolicyFile) { $p = Find-Source 'policy.json'; if ($p) { $PolicyFile = $p.FullName } }

$mySession = (Get-Process -Id $PID).SessionId
$running = @(Get-Process -Name WINWORD, EXCEL, POWERPNT, OUTLOOK -ErrorAction SilentlyContinue | Where-Object { $AllUsers -or $_.SessionId -eq $mySession })
if ($running.Count -gt 0 -and -not $WhatIfPreference) { Fail ("Close " + (($running | ForEach-Object { $_.ProcessName } | Sort-Object -Unique) -join ', ') + " first: Office keeps the add-in files locked.") }

New-Item -ItemType Directory -Force -Path $LogDir | Out-Null
Say ("OpenDocs {0} ({1}) from {2}, for {3}. Logs: {4}" -f $target, $Arch, $openDocsMsi.FullName, $(if ($AllUsers) { 'all users' } else { 'the current user only' }), $LogDir) 'Cyan'

# ---- 1. prerequisites ----
Say '1. Prerequisites' 'Cyan'

# .NET Framework 4.8+
$release = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -Name Release -ErrorAction SilentlyContinue).Release
if ($release -ge $MinNetRelease) { Say "  .NET Framework: OK (Release $release)" }
else {
    $ndp = Find-Source 'ndp48*.exe'
    if (-not $ndp) { Fail ".NET Framework 4.8 is missing (Release $release, needs $MinNetRelease) and there is no ndp48*.exe in $SourceDir." }
    if (-not $AllUsers) { Fail '.NET Framework 4.8 is missing; installing it needs an elevated prompt.' }
    Invoke-Installer $ndp.FullName @('/q', '/norestart', '/log', "`"$LogDir\dotnet.log`"") "Installing .NET Framework from $($ndp.Name)"
}

# VSTO runtime: the registry value OpenDocs.wxs checks, in either view; required = the provided MSI's version.
$vstoInstalled = [version]'0.0'
foreach ($k in 'HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4R', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R') {
    $v = ConvertTo-Version (Get-ItemProperty $k -Name Version -ErrorAction SilentlyContinue).Version
    if ($v -gt $vstoInstalled) { $vstoInstalled = $v }
}
$vstoMsi = Find-Source "vstor40_$Arch.msi"
$vstoRequired = if ($vstoMsi) { ConvertTo-Version (Get-MsiProperty $vstoMsi.FullName 'ProductVersion') } else { [version]'0.0' }
if ($vstoInstalled -gt [version]'0.0' -and $vstoInstalled -ge $vstoRequired) { Say "  VSTO runtime: OK ($vstoInstalled)" }
else {
    if (-not $vstoMsi) { Fail "The VSTO runtime is missing and there is no vstor40_$Arch.msi in $SourceDir." }
    if (-not $AllUsers) { Fail 'The VSTO runtime needs installing or updating, which needs an elevated prompt.' }
    # Older MSI installs of the runtime (uninstall entries named by product code), removed before the new one.
    $old = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*' -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName -match 'Visual Studio 2010 Tools for Office Runtime' -and $_.PSChildName -match '^\{[0-9A-F-]+\}$' -and (ConvertTo-Version $_.DisplayVersion) -lt $vstoRequired }
    foreach ($o in $old) { Invoke-Msi @('/x', $o.PSChildName) "Removing VSTO runtime $($o.DisplayVersion)" "$LogDir\vsto-remove-$($o.DisplayVersion).log" }
    Invoke-Msi @('/i', "`"$($vstoMsi.FullName)`"") "Installing VSTO runtime $vstoRequired (was $vstoInstalled)" "$LogDir\vsto-install.log"
}

# WebView2: Edge Update's client key, all users (HKLM, 32-bit view) or this user (HKCU); 0.0.0.0 means removed.
$wvKey = 'SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}'
$wvMachine = ConvertTo-Version (Get-ItemProperty "HKLM:\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}" -Name pv -ErrorAction SilentlyContinue).pv
if (-not [Environment]::Is64BitOperatingSystem) { $wvMachine = ConvertTo-Version (Get-ItemProperty "HKLM:\$wvKey" -Name pv -ErrorAction SilentlyContinue).pv }
$wvUser = ConvertTo-Version (Get-ItemProperty "HKCU:\$wvKey" -Name pv -ErrorAction SilentlyContinue).pv
$wvHave = if ($AllUsers) { $wvMachine } else { @($wvMachine, $wvUser) | Sort-Object -Descending | Select-Object -First 1 }
$wvMin = ConvertTo-Version $MinWebView2Version
if ($wvHave -gt [version]'0.0.0.0' -and $wvHave -ge $wvMin) { Say "  WebView2 runtime: OK ($wvHave)" }
else {
    $wv = Find-Source "MicrosoftEdgeWebView2RuntimeInstaller$($Arch.ToUpper()).exe"
    if (-not $wv) { Fail "The WebView2 runtime is missing or older than $MinWebView2Version, and there is no MicrosoftEdgeWebView2RuntimeInstaller$($Arch.ToUpper()).exe in $SourceDir." }
    Invoke-Installer $wv.FullName @('/silent', '/install') "Installing the WebView2 runtime (was $wvHave)"
}

# ---- 2. OpenDocs ----
Say '2. OpenDocs' 'Cyan'
$wi = New-Object -ComObject WindowsInstaller.Installer
$related = @($wi.GetType().InvokeMember('RelatedProducts', 'GetProperty', $null, $wi, @($UpgradeCode)))
$same = $false
foreach ($code in $related) {
    $ver = ConvertTo-Version ($wi.GetType().InvokeMember('ProductInfo', 'GetProperty', $null, $wi, @($code, 'VersionString')))
    if ($ver -eq $target -and -not $Force) { $same = $true; Say "  OpenDocs $ver is already installed: left as it is (-Force reinstalls it)."; continue }
    Invoke-Msi @('/x', $code) "Removing OpenDocs $ver" "$LogDir\opendocs-remove-$ver.log"
}

# An install.ps1 (or development build) registration the MSI does not own: OpenDocs.wxs refuses to install over it.
# This account's own registration counts for an all-users install too: Office would keep using it for this user, so
# OpenDocs.wxs refuses to install for all users while it exists.
$roots = @('HKCU:\Software\Microsoft\Office')
$programRoots = @("$env:LOCALAPPDATA\Programs\OpenDocs", "$env:LOCALAPPDATA\OpenDocs")
$installRoot = "$env:LOCALAPPDATA\Programs\OpenDocs"
if ($AllUsers) {
    $installRoot = Join-Path $(if ($env:ProgramW6432) { $env:ProgramW6432 } else { $env:ProgramFiles }) 'OpenDocs'
    $roots += @('HKLM:\SOFTWARE\Microsoft\Office', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office')
    $programRoots += $installRoot
}
if (-not $same) {
    foreach ($app in $Apps) {
        foreach ($root in $roots) {
            $key = "$root\$app\Addins\${app}AiAddIn"
            if ((Test-Path $key) -and $PSCmdlet.ShouldProcess($key, 'Remove the old OpenDocs registration')) {
                Remove-Item $key -Recurse -Force
                Say "  Removed the old registration $key"
            }
        }
        # Only program files in the known install folders; never user data (OpenDocs\<App>\) or a folder elsewhere.
        foreach ($pr in $programRoots) {
            $dir = Join-Path $pr "${app}AiAddIn"
            if ((Test-Path $dir) -and $PSCmdlet.ShouldProcess($dir, 'Remove the old OpenDocs program files')) { Remove-Item $dir -Recurse -Force; Say "  Removed $dir" }
        }
    }
    foreach ($pr in $programRoots) {
        foreach ($name in 'policy.json', 'skills') {
            $p = Join-Path $pr $name
            if ((Test-Path $p) -and $PSCmdlet.ShouldProcess($p, 'Remove the old OpenDocs file')) { Remove-Item $p -Recurse -Force }
        }
    }
    Invoke-Msi @('/i', "`"$($openDocsMsi.FullName)`"") "Installing OpenDocs $target" "$LogDir\opendocs-install.log"
}

# ---- 3. policy.json ----
if ($PolicyFile) {
    Say '3. policy.json' 'Cyan'
    $lib = Join-Path $installRoot 'ExcelAiAddIn'
    if (Test-Path "$lib\OfficeAi.Shared.dll") {
        # OpenDocs' own parser, as build-msi.ps1 does: a typo in an app or mode name switches every mode off in every app.
        $resolve = [ResolveEventHandler] { param($s, $e) $f = Join-Path $lib ((New-Object Reflection.AssemblyName $e.Name).Name + '.dll'); if (Test-Path $f) { [Reflection.Assembly]::LoadFrom($f) } else { $null } }
        [AppDomain]::CurrentDomain.add_AssemblyResolve($resolve)
        try {
            Add-Type -Path "$lib\OfficeAi.Shared.dll"
            $rules = [OfficeAi.Shared.ModePolicy]::Load((Resolve-Path $PolicyFile).Path)
            $allOff = @($Apps | Where-Object { $rules.Disabled[$_].Count -eq 4 }).Count -eq $Apps.Count
            $ai = $rules.AiDefaults
            $aiText = if ($ai) { "AI defaults: $($ai.Provider) $($ai.BaseUrl) $($ai.Model)" } else { 'no AI defaults' }
            $serverText = if ($rules.SkillServer) { "skill server $($rules.SkillServer.Url)" } else { 'no skill server' }
        }
        finally { [AppDomain]::CurrentDomain.remove_AssemblyResolve($resolve) }
        if ($allOff) { Fail "$PolicyFile switches every editing mode off in every app (a misspelled app or mode name, or invalid JSON). Not copied." }
        Say "  $PolicyFile : $aiText; $serverText"
    }
    elseif (-not $WhatIfPreference) { Fail "OpenDocs is not in $installRoot, so the policy cannot be checked or copied." }
    if ($PSCmdlet.ShouldProcess("$installRoot\policy.json", "Replace with $PolicyFile")) {
        Copy-Item $PolicyFile (Join-Path $installRoot 'policy.json') -Force
        Say "  Copied to $installRoot\policy.json. Users get it the next time they start Office."
    }
}

Say 'Done.' 'Green'
if ($script:NeedsRestart) { Say 'Windows needs a restart to finish installing a prerequisite.' 'Yellow'; exit 3010 }
exit 0
