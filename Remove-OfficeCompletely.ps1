<#
.SYNOPSIS
    Removes every trace of Microsoft Office (MSI and Click-to-Run, 2007 through 2024 / Microsoft 365)
    from a Windows 10 or Windows 11 machine (x64, x86 or ARM64) so a fresh install no longer reports "another version is installed".

.DESCRIPTION
    Steps, in order:
      1. Stops Office processes and services.
      2. Removes Office product keys / licenses from the Windows licensing service.
      3. Tries a normal uninstall first (Click-to-Run OfficeClickToRun.exe and msiexec /x for MSI products).
      4. Removes Office Store (AppX) apps.
      5. Deletes Office services and scheduled tasks.
      6. Deletes Office folders (program files, ProgramData, per-user caches and licenses, shortcuts).
      7. Cleans Windows Installer registrations for Office (product codes ending in 0000000FF1CE).
      8. Cleans Office registry keys (HKLM, WOW6432Node, every user profile's HKCU).
      9. Schedules anything still locked for deletion at the next reboot.

    User documents are NOT touched. Outlook data files (PST/OST) are kept unless -RemoveOutlookData is used.
    A full log is written to C:\OfficeRemovalLogs.

.PARAMETER WhatIf
    Dry run: lists what would be removed without changing anything.

.PARAMETER SkipUninstall
    Skips step 3 (normal uninstall attempts) and goes straight to the forced cleanup.

.PARAMETER RemoveOutlookData
    Also deletes %LOCALAPPDATA%\Microsoft\Outlook (OST/PST caches). Back up PST files first!

.PARAMETER NoReboot
    Does not offer to reboot at the end.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Remove-OfficeCompletely.ps1 -WhatIf
    powershell -ExecutionPolicy Bypass -File .\Remove-OfficeCompletely.ps1

.NOTES
    Run as Administrator. Reboot when it finishes, then install Office again.
    Use at your own risk: this is a forced removal tool.
#>
[CmdletBinding()]
param(
    [switch]$WhatIf,
    [switch]$SkipUninstall,
    [switch]$RemoveOutlookData,
    [switch]$NoReboot
)

$ErrorActionPreference = 'Continue'
$ProgressPreference    = 'SilentlyContinue'

# ---------------------------------------------------------------------------------------------
# Pre-checks and logging
# ---------------------------------------------------------------------------------------------
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Host 'This script must be run as Administrator.' -ForegroundColor Red
    exit 1
}
if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
    Write-Host 'Run this script from 64-bit PowerShell (C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe).' -ForegroundColor Red
    exit 1
}

$LogDir  = 'C:\OfficeRemovalLogs'
New-Item -Path $LogDir -ItemType Directory -Force | Out-Null
$LogFile = Join-Path $LogDir ("OfficeRemoval_{0:yyyyMMdd_HHmmss}.log" -f (Get-Date))

function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $line = '{0:yyyy-MM-dd HH:mm:ss} [{1}] {2}' -f (Get-Date), $Level, $Message
    Add-Content -Path $LogFile -Value $line
    switch ($Level) {
        'ERROR' { Write-Host $line -ForegroundColor Red }
        'WARN'  { Write-Host $line -ForegroundColor Yellow }
        'STEP'  { Write-Host "`n$line" -ForegroundColor Cyan }
        default { Write-Host $line }
    }
}

if ($WhatIf) { Write-Log 'DRY RUN (-WhatIf): nothing will be changed.' 'WARN' }

# P/Invoke to delete locked files at next boot
Add-Type -Namespace Win32 -Name Native -MemberDefinition @'
[DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
public static extern bool MoveFileEx(string lpExistingFileName, string lpNewFileName, int dwFlags);
'@ -ErrorAction SilentlyContinue
$MOVEFILE_DELAY_UNTIL_REBOOT = 0x4

$script:PendingReboot = 0

function Remove-PathForce {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return }
    if ($WhatIf) { Write-Log "Would delete: $Path"; return }
    Write-Log "Deleting: $Path"
    # Take ownership and grant Administrators full control so nothing is denied
    & takeown.exe /F "$Path" /R /D Y /A 2>&1 | Out-Null
    & icacls.exe "$Path" /grant '*S-1-5-32-544:(OI)(CI)F' /T /C /Q 2>&1 | Out-Null
    Remove-Item -LiteralPath $Path -Recurse -Force -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $Path) {
        # Whatever is still locked gets deleted on reboot (files first, then folders deepest first)
        $items = @(Get-ChildItem -LiteralPath $Path -Recurse -Force -ErrorAction SilentlyContinue)
        $items | Where-Object { -not $_.PSIsContainer } | ForEach-Object {
            [void][Win32.Native]::MoveFileEx($_.FullName, $null, $MOVEFILE_DELAY_UNTIL_REBOOT)
            $script:PendingReboot++
        }
        $items | Where-Object { $_.PSIsContainer } | Sort-Object { $_.FullName.Length } -Descending | ForEach-Object {
            [void][Win32.Native]::MoveFileEx($_.FullName, $null, $MOVEFILE_DELAY_UNTIL_REBOOT)
        }
        [void][Win32.Native]::MoveFileEx($Path, $null, $MOVEFILE_DELAY_UNTIL_REBOOT)
        Write-Log "Locked items in $Path scheduled for deletion at reboot." 'WARN'
    }
}

function Remove-RegKeyForce {
    param([string]$Key)   # PowerShell provider path, e.g. HKLM:\SOFTWARE\Microsoft\Office
    if (-not (Test-Path -LiteralPath $Key)) { return }
    if ($WhatIf) { Write-Log "Would delete registry key: $Key"; return }
    Write-Log "Deleting registry key: $Key"
    Remove-Item -LiteralPath $Key -Recurse -Force -ErrorAction SilentlyContinue
    if (Test-Path -LiteralPath $Key) {
        # Fallback to reg.exe (handles some ACL / long path cases better)
        $native = $Key -replace '^HKLM:\\', 'HKLM\' -replace '^HKCU:\\', 'HKCU\' -replace '^HKU:\\', 'HKU\' -replace '^HKCR:\\', 'HKCR\' -replace '^Registry::', ''
        & reg.exe delete "$native" /f 2>&1 | Out-Null
        if (Test-Path -LiteralPath $Key) { Write-Log "Could not delete registry key: $Key" 'WARN' }
    }
}

if (-not (Test-Path 'HKU:\'))  { New-PSDrive -Name HKU  -PSProvider Registry -Root HKEY_USERS        | Out-Null }
if (-not (Test-Path 'HKCR:\')) { New-PSDrive -Name HKCR -PSProvider Registry -Root HKEY_CLASSES_ROOT | Out-Null }

# Office MSI product codes end with 0000000FF1CE; in the Installer's "compressed GUID" form that is F01FEC
$OfficeGuidPattern       = '\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-0000000FF1CE\}'
$OfficeCompressedPattern = '^[0-9A-F]{26}F01FEC$'
$OfficeAppId             = '0ff1ce15-a989-479d-af46-f275c6370663'

$PF   = $env:ProgramFiles
$PF86 = ${env:ProgramFiles(x86)}
$CPF  = $env:CommonProgramFiles
$CPF86 = ${env:CommonProgramFiles(x86)}
$PD   = $env:ProgramData

# ---------------------------------------------------------------------------------------------
# 1. Stop processes and services
# ---------------------------------------------------------------------------------------------
Write-Log '1/9 Stopping Office processes and services' 'STEP'
$procs = 'winword','excel','powerpnt','outlook','msaccess','mspub','onenote','onenotem','lync','teams','visio','winproj',
         'groove','infopath','msosync','msouc','officeclicktorun','officec2rclient','integratedoffice','appvshnotify',
         'firstrun','setup','mavinject32','msoia','msoadfsb','msoasb','ose','ose64','sdxhelper','officesvcmgr',
         'msoxmled','onedrive','ucmapi','perfboost','bcssync','officeclicktorun','skypeforbusiness'
foreach ($p in $procs) {
    Get-Process -Name $p -ErrorAction SilentlyContinue | ForEach-Object {
        Write-Log "Stopping process $($_.Name) ($($_.Id))"
        if (-not $WhatIf) { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue }
    }
}
$services = 'ClickToRunSvc','OfficeSvc','ose','ose64','osppsvc','AppVClient'
foreach ($s in $services) {
    $svc = Get-Service -Name $s -ErrorAction SilentlyContinue
    if ($svc) {
        Write-Log "Stopping service $s"
        if (-not $WhatIf) { Stop-Service -Name $s -Force -ErrorAction SilentlyContinue }
    }
}

# ---------------------------------------------------------------------------------------------
# 2. Remove Office licenses / product keys
# ---------------------------------------------------------------------------------------------
Write-Log '2/9 Removing Office product keys and licenses' 'STEP'
foreach ($cls in 'SoftwareLicensingProduct','OfficeSoftwareProtectionProduct') {
    try {
        $lic = Get-CimInstance -ClassName $cls -Filter "ApplicationID='$OfficeAppId' AND PartialProductKey IS NOT NULL" -ErrorAction Stop
        foreach ($l in $lic) {
            Write-Log "Removing product key ...$($l.PartialProductKey) ($($l.Name))"
            if (-not $WhatIf) { Invoke-CimMethod -InputObject $l -MethodName UninstallProductKey -ErrorAction SilentlyContinue | Out-Null }
        }
    } catch { }
}

# ---------------------------------------------------------------------------------------------
# 3. Try a normal uninstall first
# ---------------------------------------------------------------------------------------------
$uninstallRoots = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
                  'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'

if (-not $SkipUninstall) {
    Write-Log '3/9 Trying a normal uninstall (Click-to-Run and MSI)' 'STEP'

    # Click-to-Run
    $c2rExe = @("$CPF\Microsoft Shared\ClickToRun\OfficeClickToRun.exe",
                "$CPF86\Microsoft Shared\ClickToRun\OfficeClickToRun.exe") | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
    $c2rCfg = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    if ($c2rExe) {
        Write-Log "Click-to-Run uninstall of all products ($($c2rCfg.ProductReleaseIds))"
        if (-not $WhatIf) {
            $c2rArgs = 'scenario=install scenariosubtype=ARP sourcetype=None productstoremove=AllProducts DisplayLevel=False'
            Start-Process -FilePath $c2rExe -ArgumentList $c2rArgs -Wait -ErrorAction SilentlyContinue
        }
    } else {
        Write-Log 'No Click-to-Run installation registered (or its uninstaller is missing).'
    }

    # MSI products (product code ends with 0000000FF1CE)
    $msiCodes = foreach ($root in $uninstallRoots) {
        Get-ChildItem $root -ErrorAction SilentlyContinue |
            Where-Object { $_.PSChildName -match "^$OfficeGuidPattern$" } |
            ForEach-Object { $_.PSChildName }
    }
    foreach ($code in ($msiCodes | Sort-Object -Unique)) {
        Write-Log "MSI uninstall: $code"
        if (-not $WhatIf) {
            $p = Start-Process msiexec.exe -ArgumentList "/x $code /qn /norestart REBOOT=ReallySuppress" -Wait -PassThru -ErrorAction SilentlyContinue
            if ($p) { Write-Log "  msiexec exit code: $($p.ExitCode)" }
        }
    }
} else {
    Write-Log '3/9 Skipped normal uninstall (-SkipUninstall)' 'STEP'
}

# Stop anything the uninstallers may have restarted
foreach ($p in $procs) { Get-Process -Name $p -ErrorAction SilentlyContinue | ForEach-Object { if (-not $WhatIf) { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue } } }

# ---------------------------------------------------------------------------------------------
# 4. Store (AppX) versions of Office
# ---------------------------------------------------------------------------------------------
Write-Log '4/9 Removing Office Store (AppX) apps' 'STEP'
$appxPatterns = 'Microsoft.Office.Desktop*','Microsoft.MicrosoftOfficeHub','Microsoft.Office.OneNote','Microsoft.Office.Sway','Microsoft.Office.Excel','Microsoft.Office.Word','Microsoft.Office.PowerPoint','Microsoft.Office.Outlook'
foreach ($pat in $appxPatterns) {
    Get-AppxPackage -AllUsers -Name $pat -ErrorAction SilentlyContinue | ForEach-Object {
        Write-Log "Removing AppX: $($_.PackageFullName)"
        if (-not $WhatIf) { Remove-AppxPackage -Package $_.PackageFullName -AllUsers -ErrorAction SilentlyContinue }
    }
    Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -like $pat } | ForEach-Object {
        Write-Log "Removing provisioned AppX: $($_.PackageName)"
        if (-not $WhatIf) { Remove-AppxProvisionedPackage -Online -PackageName $_.PackageName -ErrorAction SilentlyContinue | Out-Null }
    }
}

# ---------------------------------------------------------------------------------------------
# 5. Services and scheduled tasks
# ---------------------------------------------------------------------------------------------
Write-Log '5/9 Removing Office services and scheduled tasks' 'STEP'
foreach ($s in 'ClickToRunSvc','OfficeSvc','ose','ose64','osppsvc') {
    if (Get-Service -Name $s -ErrorAction SilentlyContinue) {
        Write-Log "Deleting service $s"
        if (-not $WhatIf) { & sc.exe delete $s | Out-Null }
    }
}
Get-ScheduledTask -ErrorAction SilentlyContinue |
    Where-Object { $_.TaskPath -like '\Microsoft\Office\*' -or $_.TaskName -like 'Office *' -or $_.TaskName -like '*ClickToRun*' } |
    ForEach-Object {
        Write-Log "Deleting scheduled task $($_.TaskPath)$($_.TaskName)"
        if (-not $WhatIf) { Unregister-ScheduledTask -TaskName $_.TaskName -TaskPath $_.TaskPath -Confirm:$false -ErrorAction SilentlyContinue }
    }

# ---------------------------------------------------------------------------------------------
# 6. Folders
# ---------------------------------------------------------------------------------------------
Write-Log '6/9 Deleting Office folders' 'STEP'
$folders = @(
    "$PF\Microsoft Office", "$PF86\Microsoft Office",
    "$PF\Microsoft Office 15", "$PF\Microsoft Office 16",
    "$PF86\Microsoft Office 15", "$PF86\Microsoft Office 16",
    "$PF\Microsoft Analysis Services", "$PF86\Microsoft Analysis Services",
    "$CPF\Microsoft Shared\ClickToRun", "$CPF86\Microsoft Shared\ClickToRun",
    "$CPF\Microsoft Shared\OFFICE12", "$CPF\Microsoft Shared\OFFICE14", "$CPF\Microsoft Shared\OFFICE15", "$CPF\Microsoft Shared\OFFICE16",
    "$CPF86\Microsoft Shared\OFFICE12", "$CPF86\Microsoft Shared\OFFICE14", "$CPF86\Microsoft Shared\OFFICE15", "$CPF86\Microsoft Shared\OFFICE16",
    "$CPF\Microsoft Shared\OfficeSoftwareProtectionPlatform", "$CPF86\Microsoft Shared\OfficeSoftwareProtectionPlatform",
    "$CPF\Microsoft Shared\Source Engine", "$CPF86\Microsoft Shared\Source Engine",
    "$PD\Microsoft\ClickToRun", "$PD\Microsoft\Office", "$PD\Microsoft\OfficeSoftwareProtectionPlatform",
    "$PD\Microsoft\Windows\Start Menu\Programs\Microsoft Office", "$PD\Microsoft\Windows\Start Menu\Programs\Microsoft Office 2013",
    "$PD\Microsoft\Windows\Start Menu\Programs\Microsoft Office 2016 Tools", "$PD\Microsoft\Windows\Start Menu\Programs\Microsoft Office Tools",
    "$env:SystemDrive\MSOCache"
) | Where-Object { $_ -and $_ -notmatch '^\\' } | Sort-Object -Unique

foreach ($f in $folders) { Remove-PathForce $f }

# Start Menu shortcuts (all users)
$officeLinks = 'Word*.lnk','Excel*.lnk','PowerPoint*.lnk','Outlook*.lnk','Access*.lnk','Publisher*.lnk','OneNote*.lnk','Visio*.lnk','Project*.lnk','Skype for Business*.lnk','Microsoft Office*.lnk','Office*.lnk'
$startMenu = "$PD\Microsoft\Windows\Start Menu\Programs"
foreach ($l in $officeLinks) {
    Get-ChildItem -Path $startMenu -Filter $l -File -ErrorAction SilentlyContinue | ForEach-Object { Remove-PathForce $_.FullName }
}

# Per-user folders (every profile on the machine)
$profiles = Get-CimInstance Win32_UserProfile -ErrorAction SilentlyContinue | Where-Object { -not $_.Special -and $_.LocalPath }
foreach ($prof in $profiles) {
    $u = $prof.LocalPath
    $userFolders = @(
        "$u\AppData\Local\Microsoft\Office",
        "$u\AppData\Roaming\Microsoft\Office",
        "$u\AppData\Local\Microsoft\OneAuth",
        "$u\AppData\Local\Microsoft\IdentityCache",
        "$u\AppData\Local\Microsoft\Office\Licenses",
        "$u\AppData\Local\Microsoft\Windows\Temporary Internet Files\Content.MSO",
        "$u\AppData\Local\Microsoft\Windows\INetCache\Content.MSO",
        "$u\AppData\Roaming\Microsoft\Windows\Start Menu\Programs\Microsoft Office",
        "$u\AppData\Roaming\Microsoft\Windows\Start Menu\Programs\Microsoft Office Tools"
    )
    if ($RemoveOutlookData) { $userFolders += "$u\AppData\Local\Microsoft\Outlook" }
    foreach ($f in $userFolders) { Remove-PathForce $f }
    foreach ($l in $officeLinks) {
        Get-ChildItem -Path "$u\AppData\Roaming\Microsoft\Windows\Start Menu\Programs" -Filter $l -File -ErrorAction SilentlyContinue | ForEach-Object { Remove-PathForce $_.FullName }
        Get-ChildItem -Path "$u\Desktop" -Filter $l -File -ErrorAction SilentlyContinue | ForEach-Object { Remove-PathForce $_.FullName }
        Get-ChildItem -Path "$u\AppData\Roaming\Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar" -Filter $l -File -ErrorAction SilentlyContinue | ForEach-Object { Remove-PathForce $_.FullName }
    }
}
Get-ChildItem -Path "$env:PUBLIC\Desktop" -File -ErrorAction SilentlyContinue | Where-Object { $n = $_.Name; ($officeLinks | Where-Object { $n -like $_ }) } | ForEach-Object { Remove-PathForce $_.FullName }

# ---------------------------------------------------------------------------------------------
# 7. Windows Installer registrations (what makes setup say "a version is already installed")
# ---------------------------------------------------------------------------------------------
Write-Log '7/9 Cleaning Windows Installer registrations for Office' 'STEP'

# 7a. Uninstall entries (Programs and Features)
foreach ($root in $uninstallRoots) {
    Get-ChildItem $root -ErrorAction SilentlyContinue | ForEach-Object {
        $props = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
        $isOffice = ($_.PSChildName -match "^$OfficeGuidPattern$") -or
                    ($_.PSChildName -like 'O365*') -or ($_.PSChildName -like 'Office1*') -or
                    ($props.UninstallString -match 'OfficeClickToRun\.exe|OfficeC2RClient\.exe') -or
                    ($props.DisplayName -match '^Microsoft (Office|365)( |$)' -and $props.Publisher -like 'Microsoft*')
        if ($isOffice) { Remove-RegKeyForce $_.PSPath.Replace('Microsoft.PowerShell.Core\Registry::', 'Registry::') }
    }
}

# 7b. Installer product / feature / patch keys whose compressed GUID ends with F01FEC
$installerKeys = @(
    'HKCR:\Installer\Products', 'HKCR:\Installer\Features', 'HKCR:\Installer\Patches',
    'HKLM:\SOFTWARE\Classes\Installer\Products', 'HKLM:\SOFTWARE\Classes\Installer\Features', 'HKLM:\SOFTWARE\Classes\Installer\Patches',
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products'
)
foreach ($k in $installerKeys) {
    Get-ChildItem $k -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match $OfficeCompressedPattern } | ForEach-Object {
        Remove-RegKeyForce ("Registry::" + $_.Name)
    }
}
# Per-user installs (UserData\<SID>\Products and HKU\<SID>\Software\Microsoft\Installer\Products)
Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData' -ErrorAction SilentlyContinue | ForEach-Object {
    Get-ChildItem ("Registry::" + $_.Name + '\Products') -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match $OfficeCompressedPattern } | ForEach-Object {
        Remove-RegKeyForce ("Registry::" + $_.Name)
    }
}

# 7c. UpgradeCodes and Components: remove values that point at Office products
function Remove-OfficeValuesUnder {
    param([string]$Root)
    Get-ChildItem $Root -ErrorAction SilentlyContinue | ForEach-Object {
        $key = $_
        $officeVals = @($key.GetValueNames() | Where-Object { $_ -match $OfficeCompressedPattern })
        if ($officeVals.Count -eq 0) { return }
        $path = "Registry::" + $key.Name
        if ($officeVals.Count -eq $key.ValueCount) {
            Remove-RegKeyForce $path   # key only referenced Office products
        } else {
            foreach ($v in $officeVals) {
                if ($WhatIf) { Write-Log "Would delete value $v in $path" }
                else { Remove-ItemProperty -LiteralPath $path -Name $v -Force -ErrorAction SilentlyContinue }
            }
        }
    }
}
Write-Log 'Scanning Installer UpgradeCodes and Components (can take a few minutes)...'
Remove-OfficeValuesUnder 'HKLM:\SOFTWARE\Classes\Installer\UpgradeCodes'
Remove-OfficeValuesUnder 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UpgradeCodes'
Get-ChildItem 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData' -ErrorAction SilentlyContinue | ForEach-Object {
    Remove-OfficeValuesUnder ("Registry::" + $_.Name + '\Components')
}

# ---------------------------------------------------------------------------------------------
# 8. Office registry keys (machine and every user)
# ---------------------------------------------------------------------------------------------
Write-Log '8/9 Cleaning Office registry keys' 'STEP'
$machineKeys = @(
    'HKLM:\SOFTWARE\Microsoft\Office',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office',
    'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun',
    'HKLM:\SOFTWARE\Microsoft\AppVISV',
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Run\Lync',
    'HKLM:\SOFTWARE\Policies\Microsoft\Office',
    'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform\0ff1ce15-a989-479d-af46-f275c6370663',
    'HKLM:\SOFTWARE\Microsoft\OfficeSoftwareProtectionPlatform',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\OfficeSoftwareProtectionPlatform',
    'HKLM:\SYSTEM\CurrentControlSet\Services\ClickToRunSvc',
    'HKLM:\SYSTEM\CurrentControlSet\Services\OfficeSvc',
    'HKLM:\SYSTEM\CurrentControlSet\Services\ose',
    'HKLM:\SYSTEM\CurrentControlSet\Services\ose64',
    'HKLM:\SYSTEM\CurrentControlSet\Services\osppsvc'
)
foreach ($k in $machineKeys) { Remove-RegKeyForce $k }

# Every user hive: loaded ones directly, the others by loading NTUSER.DAT temporarily
$userKeys = 'Software\Microsoft\Office', 'Software\Wow6432Node\Microsoft\Office', 'Software\Policies\Microsoft\Office',
            'Software\Microsoft\Windows\CurrentVersion\Uninstall\Office16.ClickToRun'
$loaded = @()
foreach ($prof in $profiles) {
    $sid = $prof.SID
    $hiveRoot = "Registry::HKEY_USERS\$sid"
    if (-not (Test-Path $hiveRoot)) {
        $dat = Join-Path $prof.LocalPath 'NTUSER.DAT'
        if (Test-Path $dat) {
            & reg.exe load "HKU\OfficeScrub_$($sid -replace '-','_')" "$dat" 2>&1 | Out-Null
            if ($LASTEXITCODE -eq 0) {
                $hiveRoot = "Registry::HKEY_USERS\OfficeScrub_$($sid -replace '-','_')"
                $loaded += "HKU\OfficeScrub_$($sid -replace '-','_')"
            } else { Write-Log "Could not load hive for $($prof.LocalPath)" 'WARN'; continue }
        } else { continue }
    }
    foreach ($uk in $userKeys) { Remove-RegKeyForce "$hiveRoot\$uk" }
    # Per-user Installer products
    Get-ChildItem "$hiveRoot\Software\Microsoft\Installer\Products" -ErrorAction SilentlyContinue |
        Where-Object { $_.PSChildName -match $OfficeCompressedPattern } | ForEach-Object { Remove-RegKeyForce ("Registry::" + $_.Name) }
    Get-ChildItem "$hiveRoot\Software\Microsoft\Installer\Features" -ErrorAction SilentlyContinue |
        Where-Object { $_.PSChildName -match $OfficeCompressedPattern } | ForEach-Object { Remove-RegKeyForce ("Registry::" + $_.Name) }
}
# The default profile, so new users don't inherit Office settings
$defDat = "$env:SystemDrive\Users\Default\NTUSER.DAT"
if (Test-Path $defDat) {
    & reg.exe load 'HKU\OfficeScrub_Default' "$defDat" 2>&1 | Out-Null
    if ($LASTEXITCODE -eq 0) {
        $loaded += 'HKU\OfficeScrub_Default'
        foreach ($uk in $userKeys) { Remove-RegKeyForce "Registry::HKEY_USERS\OfficeScrub_Default\$uk" }
    }
}
[GC]::Collect(); [GC]::WaitForPendingFinalizers()
foreach ($h in $loaded) { & reg.exe unload $h 2>&1 | Out-Null }

# ---------------------------------------------------------------------------------------------
# 9. Final check
# ---------------------------------------------------------------------------------------------
Write-Log '9/9 Final check' 'STEP'
$left = @()
foreach ($root in $uninstallRoots) {
    Get-ChildItem $root -ErrorAction SilentlyContinue | ForEach-Object {
        $dn = (Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue).DisplayName
        if ($dn -match 'Microsoft (Office|365)') { $left += $dn }
    }
}
if ($left) { Write-Log ("Still listed in Programs and Features: " + ($left -join '; ')) 'WARN' }
else       { Write-Log 'No Office entries left in Programs and Features.' }
if ($script:PendingReboot -gt 0) { Write-Log "$($script:PendingReboot) locked file(s) will be deleted at the next reboot." 'WARN' }

Write-Log "Done. Log: $LogFile" 'STEP'
if (-not $WhatIf) {
    Write-Host "`nREBOOT the computer before installing Office again." -ForegroundColor Green
    if (-not $NoReboot) {
        $ans = Read-Host 'Reboot now? (Y/N)'
        if ($ans -match '^[YySs]') { Restart-Computer -Force }
    }
}
