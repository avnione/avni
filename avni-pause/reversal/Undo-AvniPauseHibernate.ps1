#Requires -Version 5.1
<#
.SYNOPSIS
  Reverses the Hibernate-based "AVNI PAUSE" made earlier on SEHGAL-PC.
  Request REQ-PAUSE-03-12-2026-01, step 1 (reversal). Written 03-12-2026 by Claude (cloud session).

.DESCRIPTION
  Two modes:
    (default)  PREVIEW - measures and lists what it would do. Changes nothing. Writes no files.
    -Apply     Makes the change. Needs Windows PowerShell started with "Run as administrator".

  What -Apply does, in order:
    1. Measures BEFORE: C: free space, C:\hiberfil.sys size, "powercfg /a" text, Fast Startup flag,
       Start > Power hibernate flag, AutoHotkey processes, the AVNI PAUSE shortcuts.
    2. Writes a SHA-256 list of every file in C:\AVNI-LANES\_tools\avni-pause\ (the old scripts and logs).
       Nothing in that folder is changed or deleted. It stays as the reference record.
    3. Runs: powercfg /hibernate off
       Windows then deletes C:\hiberfil.sys itself. Fast Startup also stops, as it needs Hibernate.
       This is the state the PC was in before the earlier chat (Hibernate was off then).
    4. MOVES (does not delete) each AVNI PAUSE shortcut (.lnk) from the Desktop and Start menu folders into
       C:\AVNI-LANES\_tools\avni-pause\_retired-hibernate-<stamp>\shortcuts\ and records where each came from.
       Taskbar pins are only reported, never moved.
    5. Measures AFTER and writes undo-log.json and undo-log.txt into the same _retired-hibernate-<stamp> folder.

  It NEVER: shuts down, restarts, sleeps or hibernates the PC; stops, freezes or touches AutoHotkey or
  C:\Users\sehga\Desktop\copilotremap.ahk; deletes any file; writes to E:; changes any other power setting.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File .\Undo-AvniPauseHibernate.ps1
  (preview only)

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File .\Undo-AvniPauseHibernate.ps1 -Apply
  (from an administrator window)

.NOTES
  Status when written: WRITTEN - NOT RUN. It could not be run or syntax-checked in the cloud session
  (no Windows and no PowerShell there). Run PREVIEW first and read its output before -Apply.
#>
[CmdletBinding()]
param(
    [switch]$Apply,
    [string]$ToolsFolder = 'C:\AVNI-LANES\_tools\avni-pause',
    [string]$UserProfile = 'C:\Users\sehga',
    [string[]]$ExtraShortcutFolders = @()
)

$ErrorActionPreference = 'Stop'
$RequestId = 'REQ-PAUSE-03-12-2026-01'
$KeyboardFile = 'C:\Users\sehga\Desktop\copilotremap.ahk'

function Stamp { (Get-Date).ToString('dd-MM-yyyy HH:mm:ss') }

function Get-FreeGB([string]$Letter) {
    $d = New-Object System.IO.DriveInfo($Letter)
    return [math]::Round($d.AvailableFreeSpace / 1GB, 2)
}

function Get-HiberfilGB {
    # Directory listing works even while Windows holds the file locked.
    $f = Get-ChildItem -LiteralPath 'C:\' -Force -Filter 'hiberfil.sys' -ErrorAction SilentlyContinue
    if ($f) { return [math]::Round($f.Length / 1GB, 2) }
    return 0
}

function Get-RegValue([string]$Path, [string]$Name) {
    try { return (Get-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction Stop).$Name } catch { return $null }
}

function Get-AhkProcesses {
    $p = Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -like 'AutoHotkey*' }
    $list = @()
    foreach ($x in $p) { $list += [pscustomobject]@{ Name = $x.ProcessName; Id = $x.Id } }
    return ,$list
}

function Get-State {
    $pa = ''
    try { $pa = (& powercfg.exe /a 2>&1 | Out-String).Trim() } catch { $pa = "powercfg /a failed: $($_.Exception.Message)" }
    return [pscustomobject]@{
        At                    = Stamp
        CFreeGB               = Get-FreeGB 'C'
        HiberfilGB            = Get-HiberfilGB
        FastStartupFlag       = Get-RegValue 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\Power' 'HiberbootEnabled'
        StartMenuHibernateFlag = Get-RegValue 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\FlyoutMenuSettings' 'ShowHibernateOption'
        HiberFileType         = Get-RegValue 'HKLM:\SYSTEM\CurrentControlSet\Control\Power' 'HiberFileType'
        HiberFileSizePercent  = Get-RegValue 'HKLM:\SYSTEM\CurrentControlSet\Control\Power' 'HiberFileSizePercent'
        PowercfgA             = $pa
        AutoHotkey            = Get-AhkProcesses
        KeyboardFileExists    = Test-Path -LiteralPath $KeyboardFile
    }
}

function Find-PauseShortcuts {
    $shell = New-Object -ComObject WScript.Shell
    # Ravi's own profile is named explicitly, so an elevated window that runs under another account
    # still looks at Ravi's Desktop and Start menu.
    $roots = @(
        (Join-Path $UserProfile 'Desktop'),
        (Join-Path $UserProfile 'AppData\Roaming\Microsoft\Windows\Start Menu\Programs'),
        [Environment]::GetFolderPath('Desktop'),
        (Join-Path $env:PUBLIC 'Desktop'),
        (Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs'),
        (Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs')
    ) + $ExtraShortcutFolders
    $taskbar = Join-Path $UserProfile 'AppData\Roaming\Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar'
    $found = @()
    foreach ($root in ($roots + $taskbar | Select-Object -Unique)) {
        if (-not $root -or -not (Test-Path -LiteralPath $root)) { continue }
        $depth = 3
        $files = Get-ChildItem -LiteralPath $root -Filter '*.lnk' -File -Recurse -Depth $depth -Force -ErrorAction SilentlyContinue
        foreach ($f in $files) {
            if ($f.FullName -like "$ToolsFolder*") { continue }
            $target = ''; $lnkArgs = ''
            try { $l = $shell.CreateShortcut($f.FullName); $target = $l.TargetPath; $lnkArgs = $l.Arguments } catch { }
            $byName = $f.BaseName -like '*AVNI PAUSE*'
            $byTarget = ($target -like '*\avni-pause\*') -or ($lnkArgs -like '*\avni-pause\*')
            if ($byName -or $byTarget) {
                $found += [pscustomobject]@{
                    Path      = $f.FullName
                    Target    = $target
                    Arguments = $lnkArgs
                    IsTaskbar = $f.FullName -like "$taskbar*"
                    Sha256    = (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash
                }
            }
        }
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($shell)
    return ,$found
}

function Get-ToolsManifest {
    if (-not (Test-Path -LiteralPath $ToolsFolder)) { return ,@() }
    $m = @()
    Get-ChildItem -LiteralPath $ToolsFolder -File -Recurse -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -notlike (Join-Path $ToolsFolder '_retired-hibernate-*') + '*' } |
        ForEach-Object {
            $m += [pscustomobject]@{
                Path     = $_.FullName
                Bytes    = $_.Length
                Modified = $_.LastWriteTime.ToString('dd-MM-yyyy HH:mm:ss')
                Sha256   = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
            }
        }
    return ,$m
}

function Show-State($label, $s) {
    Write-Host ""
    Write-Host "== $label ($($s.At)) =="
    Write-Host ("C: free             : {0} GB" -f $s.CFreeGB)
    Write-Host ("C:\hiberfil.sys     : {0} GB" -f $s.HiberfilGB)
    Write-Host ("Fast Startup flag   : {0}" -f $s.FastStartupFlag)
    Write-Host ("Start>Power flag    : {0}" -f $s.StartMenuHibernateFlag)
    Write-Host ("AutoHotkey running  : {0}" -f (($s.AutoHotkey | ForEach-Object { "$($_.Name)#$($_.Id)" }) -join ', '))
    Write-Host ("copilotremap.ahk    : {0}" -f $(if ($s.KeyboardFileExists) { 'present' } else { 'NOT FOUND' }))
    Write-Host "powercfg /a :"
    Write-Host $s.PowercfgA
}

# ---------------- main ----------------
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)

Write-Host "AVNI PAUSE - undo the Hibernate version   ($RequestId)"
Write-Host ("Mode: {0}   Administrator: {1}" -f $(if ($Apply) { 'APPLY' } else { 'PREVIEW (no change)' }), $isAdmin)
if ($env:USERPROFILE -ne $UserProfile) {
    Write-Host "NOTE: this window runs as $env:USERPROFILE. Shortcuts are still searched in $UserProfile."
}

$before = Get-State
Show-State 'BEFORE' $before
$shortcuts = Find-PauseShortcuts
$tools = Get-ToolsManifest

Write-Host ""
Write-Host "AVNI PAUSE shortcuts found: $($shortcuts.Count)"
foreach ($s in $shortcuts) {
    $what = $(if ($s.IsTaskbar) { 'REPORT ONLY (taskbar pin)' } else { 'would be MOVED to the retired folder' })
    Write-Host ("  {0}  ->  {1}" -f $s.Path, $what)
}
Write-Host "Old implementation files kept as reference: $($tools.Count) file(s) in $ToolsFolder"

if (-not $Apply) {
    Write-Host ""
    Write-Host "PREVIEW ONLY. Nothing was changed. To apply, open PowerShell with 'Run as administrator' and add -Apply."
    exit 0
}

if (-not $isAdmin) {
    Write-Host "STOPPED: -Apply needs an administrator PowerShell. Nothing was changed."
    exit 1
}

$stampName = (Get-Date).ToString('yyyyMMdd-HHmmss')
$retired = Join-Path $ToolsFolder "_retired-hibernate-$stampName"
$retiredLinks = Join-Path $retired 'shortcuts'
New-Item -ItemType Directory -Path $retiredLinks -Force | Out-Null

# Step 3: turn Hibernate off (Windows deletes C:\hiberfil.sys).
$pcOut = (& powercfg.exe /hibernate off 2>&1 | Out-String).Trim()
$pcCode = $LASTEXITCODE
Start-Sleep -Seconds 3

# Step 4: move (not delete) the shortcuts.
$moved = @()
foreach ($s in $shortcuts) {
    if ($s.IsTaskbar) { continue }
    $safeName = ($s.Path -replace '[:\\]', '_')
    $dest = Join-Path $retiredLinks $safeName
    if (Test-Path -LiteralPath $dest) { $dest = Join-Path $retiredLinks ("{0}_{1}" -f (Get-Random), $safeName) }
    Move-Item -LiteralPath $s.Path -Destination $dest
    $moved += [pscustomobject]@{ From = $s.Path; To = $dest; Sha256 = $s.Sha256 }
}

$after = Get-State
Show-State 'AFTER' $after

# Keyboard guard: AutoHotkey must be exactly as before.
$ahkBefore = ($before.AutoHotkey | ForEach-Object { $_.Id }) -join ','
$ahkAfter = ($after.AutoHotkey | ForEach-Object { $_.Id }) -join ','
$ahkOk = ($ahkBefore -eq $ahkAfter)

$result = 'OK'
if ($pcCode -ne 0) { $result = "powercfg returned $pcCode" }
elseif ($after.HiberfilGB -gt 0) { $result = 'hiberfil.sys still present - check again after a minute' }

$log = [pscustomobject]@{
    RequestId          = $RequestId
    Script             = $MyInvocation.MyCommand.Path
    Result             = $result
    PowercfgOutput     = $pcOut
    PowercfgExitCode   = $pcCode
    Before             = $before
    After              = $after
    CFreeGainedGB      = [math]::Round($after.CFreeGB - $before.CFreeGB, 2)
    ShortcutsMoved     = $moved
    ShortcutsReported  = @($shortcuts | Where-Object { $_.IsTaskbar })
    OldFilesManifest   = $tools
    AutoHotkeyUnchanged = $ahkOk
    Note               = 'Old scripts and logs in the tools folder were not changed. To undo this undo: powercfg /hibernate on (admin) and move the shortcuts back from the shortcuts folder.'
}
$log | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $retired 'undo-log.json') -Encoding UTF8

$txt = @(
    "AVNI PAUSE - Hibernate version undone   $RequestId",
    "Result            : $result",
    "C: free before    : $($before.CFreeGB) GB",
    "C: free after     : $($after.CFreeGB) GB   (gained $($log.CFreeGainedGB) GB)",
    "hiberfil.sys      : $($before.HiberfilGB) GB -> $($after.HiberfilGB) GB",
    "Shortcuts moved   : $($moved.Count)   (to $retiredLinks)",
    "AutoHotkey same   : $ahkOk   (before: $ahkBefore / after: $ahkAfter)",
    "Old files kept    : $($tools.Count) in $ToolsFolder",
    "Logged at         : $(Stamp)"
)
$txt | Set-Content -LiteralPath (Join-Path $retired 'undo-log.txt') -Encoding UTF8

Write-Host ""
$txt | ForEach-Object { Write-Host $_ }
Write-Host "Log folder: $retired"
if ($result -ne 'OK') { exit 2 }
exit 0
