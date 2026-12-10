# view-pptx guest setup. Signed in as the account that should log on automatically (a local
# account without a password), double-click setup.cmd on the tools CD, or run in an elevated
# PowerShell:
#   powershell -ExecutionPolicy Bypass -File X:\setup.ps1
# Safe to run again. This script never reads or sets a password.
#   -Quiet     no questions at the end (view-pptx-setup ps --setup)
#   -Shutdown  shut Windows down when done (the unattended install)
#Requires -RunAsAdministrator
param([switch]$Quiet, [switch]$Shutdown)
$ErrorActionPreference = 'Stop'
$cd = Split-Path -Parent $MyInvocation.MyCommand.Path
$dir = 'C:\view-pptx'
New-Item -ItemType Directory -Force $dir | Out-Null

function Set-Reg($path, $name, $value, $type = 'DWord') {
    if (-not (Test-Path $path)) { New-Item -Path $path -Force | Out-Null }
    New-ItemProperty -Path $path -Name $name -Value $value -PropertyType $type -Force | Out-Null
}
function Find-PowerPoint {
    Get-ChildItem 'C:\Program Files\Microsoft Office', 'C:\Program Files (x86)\Microsoft Office' `
        -Recurse -Filter POWERPNT.EXE -ErrorAction SilentlyContinue | Select-Object -First 1
}

# 1. Guest tools: QXL display and virtio-serial drivers, QEMU guest agent, SPICE agent.
if (-not (Get-Service QEMU-GA -ErrorAction SilentlyContinue)) {
    Write-Host 'Installing virtio-win guest tools ...'
    Start-Process "$cd\virtio-win-guest-tools.exe" -ArgumentList '/install', '/quiet', '/norestart' -Wait
}

# 2. PowerPoint through the Office Deployment Tool (extra\setup.exe, or the downloaded
#    officedeploymenttool_*.exe, which is extracted first). Needs the network once.
$ppt = Find-PowerPoint
if (-not $ppt) {
    $odt = Join-Path $cd 'extra\setup.exe'
    $sfx = Get-ChildItem (Join-Path $cd 'extra') -Filter 'officedeploymenttool*.exe' -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not (Test-Path $odt) -and $sfx) {
        Start-Process $sfx.FullName -ArgumentList '/quiet', "/extract:$dir\odt" -Wait
        $odt = "$dir\odt\setup.exe"
    }
    if (Test-Path $odt) {
        Write-Host 'Installing PowerPoint (Office Deployment Tool) ...'
        $config = Get-Content -Raw "$cd\odt-powerpoint.xml"
        # With nobody at the screen (-Quiet, -Shutdown) the installer shows no window: its last
        # one ("You're all set") waits for a click on Close, and so would this script.
        if ($Quiet -or $Shutdown) { $config = $config -replace 'Display Level="Full"', 'Display Level="None"' }
        Set-Content -Encoding ASCII "$dir\odt-powerpoint.xml" $config
        Start-Process $odt -ArgumentList '/configure', "$dir\odt-powerpoint.xml" -Wait
        $ppt = Find-PowerPoint
    }
    if (-not $ppt) { Write-Warning 'PowerPoint is not installed: put the Office Deployment Tool in extra\ on the host and run setup.ps1 again' }
}

# 3. Viewer mode: unlicensed, read-only Microsoft 365 Apps (opening files and slide shows only).
Set-Reg 'HKLM:\SOFTWARE\Policies\Microsoft\Office\16.0\Common\Licensing' 'ViewerMode' 1
# No first-run, privacy or sign-in prompts, no connected experiences (the guest is offline).
Set-Reg 'HKCU:\Software\Microsoft\Office\16.0\Common\General' 'ShownFirstRunOptin' 1
Set-Reg 'HKCU:\Software\Microsoft\Office\16.0\Registration' 'AcceptAllEulas' 1
Set-Reg 'HKCU:\Software\Policies\Microsoft\Office\16.0\Common\privacy' 'disconnectedstate' 2
Set-Reg 'HKCU:\Software\Policies\Microsoft\Office\16.0\Common\privacy' 'usercontentdisabled' 2
Set-Reg 'HKCU:\Software\Policies\Microsoft\Office\16.0\Common\privacy' 'downloadcontentdisabled' 2
Set-Reg 'HKCU:\Software\Policies\Microsoft\Office\16.0\Common\privacy' 'controllerconnectedservicesenabled' 2
Set-Reg 'HKCU:\Software\Policies\Microsoft\Office\16.0\Common\SignIn' 'SignInOptions' 3
# The first-run notices ("Microsoft respects your privacy" and the two after it) and the file
# format question count as answered. Clicking them away in PowerPoint once sets the same values;
# otherwise the snapshot would open them in front of every slide show.
$anon = 'HKCU:\Software\Microsoft\Office\16.0\Common\Privacy\SettingsStore\Anonymous'
foreach ($v in 'RequiredDiagnosticDataNoticeVersion', 'OptionalDiagnosticDataConsentVersion', 'ConnectedExperiencesNoticeVersion') {
    Set-Reg $anon $v 1
}
Set-Reg 'HKCU:\Software\Microsoft\Office\16.0\Common\General' 'ShownFileFmtPrompt' 1

# 4. Fonts from fonts\ (Aptos, Calibri, Cambria, ...): copied and registered for all
#    users. Existing files are kept (system fonts such as Segoe UI are protected).
$fontKey = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts'
Get-ChildItem (Join-Path $cd 'fonts') -Recurse -File -ErrorAction SilentlyContinue |
    Where-Object { $_.Extension -in '.ttf', '.otf', '.ttc' } | ForEach-Object {
        $dst = Join-Path $env:windir "Fonts\$($_.Name)"
        if (-not (Test-Path $dst)) {
            Copy-Item $_.FullName $dst
            $kind = if ($_.Extension -eq '.otf') { '(OpenType)' } else { '(TrueType)' }
            Set-Reg $fontKey "$($_.BaseName) $kind" $_.Name 'String'
            Write-Host "font: $($_.Name)"
        }
    }

# 5. Helper scripts and the slide-show task (runs in this user's desktop session).
foreach ($f in 'run.cmd', 'start.cmd', 'poll.cmd', 'ready.cmd') { Copy-Item "$cd\$f" $dir -Force }
attrib -r "$dir\*" | Out-Null
$pptPath = if ($ppt) { $ppt.FullName } else { '' }
Set-Content -Encoding ASCII "$dir\config.cmd" "@set `"PPT=$pptPath`""
$action = New-ScheduledTaskAction -Execute 'C:\Windows\System32\cmd.exe' -Argument "/c start `"`" /min $dir\run.cmd"
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName 'view-pptx' -Action $action -Principal $principal -Settings $settings -Force | Out-Null

# 6. Autologon for this account (works only for an account without a password).
$wl = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon'
Set-Reg $wl 'AutoAdminLogon' '1' 'String'
Set-Reg $wl 'DefaultUserName' $env:USERNAME 'String'
Set-Reg $wl 'DefaultDomainName' $env:COMPUTERNAME 'String'
if (-not (Get-ItemProperty $wl -Name DefaultPassword -ErrorAction SilentlyContinue)) { Set-Reg $wl 'DefaultPassword' '' 'String' }
# A logon count (an answer file's AutoLogon sets one) would switch the automatic logon off again.
Remove-ItemProperty $wl -Name AutoLogonCount -ErrorAction SilentlyContinue

# 7. A quiet guest: no sleep, screen-off, hibernation, lock screen, screensaver, AutoPlay,
#    toasts, first-logon animation, Windows Update or time sync (the host sets the clock).
powercfg /change standby-timeout-ac 0
powercfg /change monitor-timeout-ac 0
powercfg /change hibernate-timeout-ac 0
powercfg /hibernate off
Set-Reg 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Personalization' 'NoLockScreen' 1
Set-Reg 'HKCU:\Control Panel\Desktop' 'ScreenSaveActive' '0' 'String'
Set-Reg 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\AutoplayHandlers' 'DisableAutoplay' 1
Set-Reg 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer' 'NoDriveTypeAutoRun' 255
Set-Reg 'HKCU:\Software\Microsoft\Windows\CurrentVersion\PushNotifications' 'ToastEnabled' 0
Set-Reg 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' 'EnableFirstLogonAnimation' 0
# 8. No Windows key at all: many host desktops use Super as their modifier, and the viewer
#    forwards every Super press the desktop does not handle itself (a lone tap would open Start
#    over the slide show). Scancode Map maps Left Win (E0 5B) and Right Win (E0 5C) to nothing
#    in the keyboard driver, for every account; it takes effect after a reboot. NoWinKeys also
#    switches off the Win+<key> shortcuts in Explorer.
[byte[]]$map = 0,0,0,0, 0,0,0,0, 3,0,0,0, 0,0,0x5B,0xE0, 0,0,0x5C,0xE0, 0,0,0,0
Set-Reg 'HKLM:\SYSTEM\CurrentControlSet\Control\Keyboard Layout' 'Scancode Map' $map 'Binary'
Set-Reg 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\Explorer' 'NoWinKeys' 1

foreach ($svc in 'wuauserv', 'UsoSvc', 'W32Time') {
    # Disabled first, then stopped without waiting: Windows may have started the update service
    # again (its self-repair), and waiting for it to stop can take minutes.
    try { Set-Service $svc -StartupType Disabled -ErrorAction Stop; Stop-Service $svc -Force -NoWait -ErrorAction Stop }
    catch { Write-Warning "could not disable ${svc}: $($_.Exception.Message)" }
}

Write-Host ''
Write-Host "PowerPoint: $(if ($ppt) { $ppt.FullName } else { 'MISSING' })"
if ($Shutdown) {
    if ($ppt) { Stop-Computer -Force; return }
    # Without PowerPoint there is nothing to capture yet: stay up, so this can be read and fixed.
    Write-Warning 'PowerPoint is missing, so Windows stays up: fix that, run setup.ps1 again, shut down.'
    Read-Host 'Press Enter to close this window' | Out-Null
    return
}
if ($Quiet) { return }
Write-Host 'Next: shut Windows down. view-pptx-setup then offers to capture the snapshot; that'
Write-Host 'checks the automatic logon and starts PowerPoint once by itself.'
if ((Read-Host 'Shut Windows down now? [Y/n]') -notmatch '^\s*n') { Stop-Computer -Force }
