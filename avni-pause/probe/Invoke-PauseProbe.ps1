#Requires -Version 5.1
<#
.SYNOPSIS
  AVNI PAUSE research probe (READ-ONLY). Request REQ-PAUSE-03-12-2026-01, phase P1.
  Written 03-12-2026 by Claude (cloud session).

.DESCRIPTION
  Looks at the current working environment and writes ONE JSON file describing what AVNI PAUSE
  could capture: windows and their positions, virtual desktops, File Explorer folders (and whether
  Windows 11 tabs are listed one by one), open Office files and their sheet/cell/cursor, browser
  profiles and session files, AI agent session stores, terminal settings, and storage.
  It turns the "proposed" classes in DESIGN.md into measured facts for this PC.

  READ-ONLY. It does not open, close, save, move, delete or change anything, except writing its own
  JSON file into -OutDir. It never reads cookies, passwords, tokens, chat contents or document contents.
  Command lines are shown with token/password-like values replaced by <redacted>.
  The JSON stays on this PC. It contains window titles and file paths, so do not upload it anywhere.

  Run it in Windows PowerShell 5.1 (powershell.exe), NOT pwsh 7: the Office part needs 5.1.
  No administrator rights needed (and better without them).

  Best test: before running, open File Explorer with two tabs in one window, an Excel file with an
  unsaved change, a Word file, Chrome with a tab group, and a terminal. Then run:
     powershell -NoProfile -ExecutionPolicy Bypass -File .\Invoke-PauseProbe.ps1

.NOTES
  Status when written: WRITTEN - NOT RUN. Could not be run or syntax-checked in the cloud session.
  If Excel is editing a cell or shows a dialog, the Excel part reports "busy" instead of data.
#>
[CmdletBinding()]
param(
    [string]$OutDir = 'C:\AVNI-LANES\_tools\avni-pause\research\probe',
    [switch]$ConsoleOnly
)

$ErrorActionPreference = 'Continue'
$RequestId = 'REQ-PAUSE-03-12-2026-01'
$total = [Diagnostics.Stopwatch]::StartNew()
$timing = [ordered]@{}
$warnings = New-Object System.Collections.ArrayList

function Note([string]$w) { [void]$warnings.Add($w) }
function Fmt([datetime]$d) { $d.ToString('dd-MM-yyyy HH:mm:ss') }

function Protect-Text([string]$t) {
    if (-not $t) { return $t }
    $t = [regex]::Replace($t, '(?i)((?:--?|/)?(?:token|password|passwd|pwd|secret|api[-_]?key|access[-_]?key|auth)[=: ]+)("[^"]*"|\S+)', '$1<redacted>')
    $t = [regex]::Replace($t, '(?i)(bearer\s+)\S+', '$1<redacted>')
    return $t
}

function Get-Reg([string]$Path, [string]$Name) {
    try { return (Get-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction Stop).$Name } catch { return $null }
}

function Get-FileMeta($f) {
    return [pscustomobject]@{ Name = $f.Name; Folder = $f.DirectoryName; Bytes = $f.Length; Modified = Fmt $f.LastWriteTime }
}

function Time-Section([string]$name, [scriptblock]$body) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $r = $null
    try { $r = & $body } catch { Note "$name failed: $($_.Exception.Message)" }
    $timing[$name] = $sw.ElapsedMilliseconds
    return $r
}

# ---------- native helpers (C# 5, compiled by Windows PowerShell 5.1) ----------
$cs = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

namespace AvniPauseProbe {
    [ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("a5cd92ff-29be-454c-8d04-d82879fb3f1b")]
    public interface IVirtualDesktopManager {
        [PreserveSig] int IsWindowOnCurrentVirtualDesktop(IntPtr topLevelWindow, out int onCurrentDesktop);
        [PreserveSig] int GetWindowDesktopId(IntPtr topLevelWindow, out Guid desktopId);
        [PreserveSig] int MoveWindowToDesktop(IntPtr topLevelWindow, ref Guid desktopId);
    }

    [ComImport, Guid("aa509086-5ca9-4c25-8f95-589d3c07b48a")]
    public class VirtualDesktopManagerClass { }

    public class WinInfo {
        public long Hwnd; public int Pid; public string Title; public string ClassName;
        public int ShowCmd; public int Left; public int Top; public int Right; public int Bottom;
        public int Cloaked; public string DesktopId; public bool OnCurrentDesktop;
    }

    public static class Native {
        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X; public int Y; }
        [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left; public int Top; public int Right; public int Bottom; }
        [StructLayout(LayoutKind.Sequential)] public struct WINDOWPLACEMENT {
            public int length; public int flags; public int showCmd;
            public POINT ptMinPosition; public POINT ptMaxPosition; public RECT rcNormalPosition;
        }

        [DllImport("user32.dll")] static extern bool EnumWindows(EnumWindowsProc cb, IntPtr lParam);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] static extern int GetWindowTextLength(IntPtr h);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr h, uint cmd);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW")] static extern IntPtr GetWindowLongPtr(IntPtr h, int idx);
        [DllImport("user32.dll")] static extern bool GetWindowPlacement(IntPtr h, ref WINDOWPLACEMENT wp);
        [DllImport("dwmapi.dll")] static extern int DwmGetWindowAttribute(IntPtr h, int attr, out int val, int size);

        public static List<WinInfo> GetTopWindows() {
            List<WinInfo> list = new List<WinInfo>();
            IVirtualDesktopManager vdm = null;
            try { vdm = (IVirtualDesktopManager)new VirtualDesktopManagerClass(); } catch { vdm = null; }
            EnumWindowsProc cb = delegate (IntPtr h, IntPtr l) {
                if (!IsWindowVisible(h)) return true;
                if (GetWindow(h, 4) != IntPtr.Zero) return true;            // owned windows (dialogs)
                long ex = GetWindowLongPtr(h, -20).ToInt64();
                if ((ex & 0x80) != 0) return true;                           // tool windows
                int len = GetWindowTextLength(h);
                if (len == 0) return true;
                StringBuilder sb = new StringBuilder(len + 1); GetWindowText(h, sb, sb.Capacity);
                StringBuilder cn = new StringBuilder(256); GetClassName(h, cn, cn.Capacity);
                uint pid; GetWindowThreadProcessId(h, out pid);
                WINDOWPLACEMENT wp = new WINDOWPLACEMENT(); wp.length = Marshal.SizeOf(typeof(WINDOWPLACEMENT));
                GetWindowPlacement(h, ref wp);
                int cloaked = 0; DwmGetWindowAttribute(h, 14, out cloaked, 4); // DWMWA_CLOAKED
                WinInfo w = new WinInfo();
                w.Hwnd = h.ToInt64(); w.Pid = (int)pid; w.Title = sb.ToString(); w.ClassName = cn.ToString();
                w.ShowCmd = wp.showCmd; w.Left = wp.rcNormalPosition.Left; w.Top = wp.rcNormalPosition.Top;
                w.Right = wp.rcNormalPosition.Right; w.Bottom = wp.rcNormalPosition.Bottom; w.Cloaked = cloaked;
                if (vdm != null) {
                    Guid g; if (vdm.GetWindowDesktopId(h, out g) == 0) w.DesktopId = g.ToString();
                    int on; if (vdm.IsWindowOnCurrentVirtualDesktop(h, out on) == 0) w.OnCurrentDesktop = (on != 0);
                }
                list.Add(w);
                return true;
            };
            EnumWindows(cb, IntPtr.Zero);
            GC.KeepAlive(cb);
            return list;
        }
    }
}
'@
try { Add-Type -TypeDefinition $cs -Language CSharp -ErrorAction Stop } catch { Note "Native helper did not compile: $($_.Exception.Message)" }

# ---------- proposed class per app (from DESIGN.md section 4) ----------
$AppRules = @(
    @{ Match = '^(chrome|msedge)$';           App = 'Chrome/Edge';       Class = 'FULL structure (extension) / PARTIAL page state' },
    @{ Match = '^firefox$';                   App = 'Firefox';           Class = 'PARTIAL (session file)' },
    @{ Match = '^excel$';                     App = 'Excel';             Class = 'FULL files+position; unsaved via SaveCopyAs' },
    @{ Match = '^winword$';                   App = 'Word';              Class = 'FULL saved / PARTIAL unsaved' },
    @{ Match = '^powerpnt$';                  App = 'PowerPoint';        Class = 'FULL files; unsaved via SaveCopyAs' },
    @{ Match = '^explorer$';                  App = 'File Explorer';     Class = 'FULL folders / PARTIAL tabs' },
    @{ Match = '^(windowsterminal|cmd|powershell|pwsh|openconsole|conhost)$'; App = 'Terminal'; Class = 'FULL folder with hook / running command UNSUPPORTED' },
    @{ Match = '^claude$';                    App = 'Claude desktop';    Class = 'FULL conversation (address)' },
    @{ Match = '^antigravity$';               App = 'Antigravity';       Class = 'PARTIAL (not measured)' },
    @{ Match = '^code$';                      App = 'VS Code';           Class = 'FULL workspace (hot exit)' },
    @{ Match = '^chatgpt$';                   App = 'ChatGPT desktop';   Class = 'PARTIAL (not measured)' },
    @{ Match = '^notepad$';                   App = 'Notepad';           Class = 'PARTIAL (Notepad keeps tabs itself)' },
    @{ Match = '^(python|pythonw|py)$';       App = 'Python';            Class = 'UNSUPPORTED unless AVNI checkpoint' },
    @{ Match = '^autohotkey';                 App = 'AutoHotkey (keyboard - never touched)'; Class = 'EXCLUDED' }
)
function Get-ProposedClass([string]$procName) {
    $n = ''
    if ($procName) { $n = $procName.ToLower() -replace '\.exe$', '' }
    foreach ($r in $AppRules) { if ($n -match $r.Match) { return $r } }
    return @{ App = $n; Class = 'NOT YET CLASSIFIED' }
}

# ---------- 1. machine ----------
$machine = Time-Section 'machine' {
    $os = Get-CimInstance Win32_OperatingSystem
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator)
    $mons = @()
    try {
        Add-Type -AssemblyName System.Windows.Forms
        foreach ($s in [System.Windows.Forms.Screen]::AllScreens) {
            $mons += [pscustomobject]@{ Device = $s.DeviceName; Primary = $s.Primary; X = $s.Bounds.X; Y = $s.Bounds.Y; Width = $s.Bounds.Width; Height = $s.Bounds.Height }
        }
    } catch { Note "Monitor list failed: $($_.Exception.Message)" }
    [pscustomobject]@{
        Windows    = $os.Caption; Version = $os.Version; Build = $os.BuildNumber
        PowerShell = $PSVersionTable.PSVersion.ToString(); Edition = $PSVersionTable.PSEdition
        RunAsAdmin = $isAdmin; Monitors = $mons
    }
}
if ($machine -and $machine.Edition -ne 'Desktop') { Note 'Not Windows PowerShell 5.1: the Office part is skipped. Use powershell.exe.' }

# ---------- 2. processes (only the ones that matter) ----------
$procs = Time-Section 'processes' {
    $all = @(Get-CimInstance Win32_Process)
    $byId = @{}
    foreach ($p in $all) { $byId[[int]$p.ProcessId] = $p }
    $byId
}

# ---------- 3. windows ----------
$windows = Time-Section 'windows' {
    $out = @()
    if (-not ('AvniPauseProbe.Native' -as [type])) { return $out }
    foreach ($w in [AvniPauseProbe.Native]::GetTopWindows()) {
        $p = $null; if ($procs) { $p = $procs[[int]$w.Pid] }
        $name = ''; $exe = $null; $cmd = $null
        if ($p) { $name = $p.Name; $exe = $p.ExecutablePath; $cmd = Protect-Text $p.CommandLine }
        $rule = Get-ProposedClass $name
        $out += [pscustomobject]@{
            Process = $name; Pid = $w.Pid; App = $rule.App; ProposedClass = $rule.Class
            Title = $w.Title; Class = $w.ClassName
            State = $(switch ($w.ShowCmd) { 1 { 'normal' } 2 { 'minimised' } 3 { 'maximised' } default { "showCmd $($w.ShowCmd)" } })
            Left = $w.Left; Top = $w.Top; Width = ($w.Right - $w.Left); Height = ($w.Bottom - $w.Top)
            Cloaked = $w.Cloaked; DesktopId = $w.DesktopId; OnCurrentDesktop = $w.OnCurrentDesktop
            ExeHidden = (-not $exe); Exe = $exe; CommandLine = $cmd
        }
    }
    $hidden = @($out | Where-Object { $_.ExeHidden }).Count
    if ($hidden -gt 0) { Note "$hidden window(s) belong to processes this probe cannot read (likely admin-level apps)." }
    $out
}

# ---------- 4. virtual desktops ----------
$vdesk = Time-Section 'virtualDesktops' {
    $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\VirtualDesktops'
    $ids = Get-Reg $key 'VirtualDesktopIDs'
    $count = 1; if ($ids) { $count = [int]($ids.Length / 16) }
    $names = @()
    if (Test-Path -LiteralPath "$key\Desktops") {
        foreach ($k in Get-ChildItem -LiteralPath "$key\Desktops" -ErrorAction SilentlyContinue) {
            $names += [pscustomobject]@{ Id = $k.PSChildName; Name = (Get-Reg $k.PSPath 'Name') }
        }
    }
    $used = @($windows | Where-Object { $_.DesktopId } | Select-Object -ExpandProperty DesktopId -Unique)
    [pscustomobject]@{ Count = $count; Named = $names; DesktopsWithWindows = $used.Count }
}

# ---------- 5. File Explorer ----------
$explorer = Time-Section 'explorer' {
    $items = @()
    $sh = New-Object -ComObject Shell.Application
    foreach ($w in $sh.Windows()) {
        $full = ''; try { $full = [string]$w.FullName } catch { }
        if ($full -notlike '*explorer.exe') { continue }
        $path = ''; try { $path = [string]$w.Document.Folder.Self.Path } catch { }
        $items += [pscustomobject]@{ Hwnd = [int64]$w.HWND; Name = [string]$w.LocationName; Url = [string]$w.LocationURL; Path = $path }
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sh)
    $distinct = @($items | Select-Object -ExpandProperty Hwnd -Unique).Count
    $verdict = 'unknown (open 2 tabs in one Explorer window and run again)'
    if ($items.Count -gt $distinct) { $verdict = 'YES - each tab is listed separately' }
    [pscustomobject]@{ Entries = $items.Count; DistinctWindows = $distinct; TabsListedSeparately = $verdict; Items = $items }
}

# ---------- 6. Office (COM, read-only) ----------
function Get-ActiveCom([string]$progId) {
    try { return [Runtime.InteropServices.Marshal]::GetActiveObject($progId) } catch { return $null }
}
$office = Time-Section 'office' {
    $res = [ordered]@{ Excel = $null; Word = $null; PowerPoint = $null }
    if ($PSVersionTable.PSEdition -ne 'Desktop') { return [pscustomobject]$res }
    $xlCount = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue).Count
    $xl = Get-ActiveCom 'Excel.Application'
    if ($xl) {
        $books = @()
        try {
            foreach ($wb in $xl.Workbooks) {
                $o = [ordered]@{ Name = $wb.Name; FullName = $wb.FullName; EverSaved = [bool]$wb.Path; UnsavedChanges = (-not [bool]$wb.Saved); ReadOnly = [bool]$wb.ReadOnly }
                try {
                    $win = $wb.Windows.Item(1)
                    $o.ActiveSheet = $win.ActiveSheet.Name
                    $o.ActiveCell = $win.ActiveCell.Address($false, $false)
                    $o.ScrollRow = $win.ScrollRow; $o.ScrollColumn = $win.ScrollColumn; $o.Zoom = $win.Zoom
                } catch { $o.WindowDetail = "not readable: $($_.Exception.Message)" }
                $books += [pscustomobject]$o
            }
            $res.Excel = [pscustomobject]@{ Processes = $xlCount; Workbooks = $books }
        } catch { $res.Excel = "busy or blocked: $($_.Exception.Message)"; Note 'Excel did not answer (a cell in edit mode or a dialog open?).' }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        if ($xlCount -gt 1) { Note "Excel has $xlCount processes; this probe sees only the first one." }
    }
    $wd = Get-ActiveCom 'Word.Application'
    if ($wd) {
        $docs = @()
        try {
            foreach ($d in $wd.Documents) {
                $o = [ordered]@{ Name = $d.Name; FullName = $d.FullName; EverSaved = [bool]$d.Path; UnsavedChanges = (-not [bool]$d.Saved); ReadOnly = [bool]$d.ReadOnly }
                try {
                    $win = $d.ActiveWindow
                    $o.CursorStart = $win.Selection.Start; $o.CursorEnd = $win.Selection.End
                    $o.ScrollPercent = $win.ActivePane.VerticalPercentScrolled
                } catch { $o.WindowDetail = "not readable: $($_.Exception.Message)" }
                $docs += [pscustomobject]$o
            }
            $res.Word = [pscustomobject]@{ Documents = $docs }
        } catch { $res.Word = "busy or blocked: $($_.Exception.Message)"; Note 'Word did not answer.' }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wd)
    }
    $pp = Get-ActiveCom 'PowerPoint.Application'
    if ($pp) {
        $pres = @()
        try {
            foreach ($p in $pp.Presentations) {
                $pres += [pscustomobject]@{ Name = $p.Name; FullName = $p.FullName; EverSaved = [bool]$p.Path; UnsavedChanges = ($p.Saved -eq 0) }
            }
            $res.PowerPoint = [pscustomobject]@{ Presentations = $pres }
        } catch { $res.PowerPoint = "busy or blocked: $($_.Exception.Message)" }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
    }
    [pscustomobject]$res
}

# ---------- 7. browsers (metadata only; no cookies, no history, no page content) ----------
$browsers = Time-Section 'browsers' {
    $roots = [ordered]@{
        'Chrome' = Join-Path $env:LOCALAPPDATA 'Google\Chrome\User Data'
        'Edge'   = Join-Path $env:LOCALAPPDATA 'Microsoft\Edge\User Data'
    }
    $out = @()
    foreach ($b in $roots.Keys) {
        $root = $roots[$b]
        if (-not (Test-Path -LiteralPath $root)) { continue }
        $profiles = @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -eq 'Default' -or $_.Name -like 'Profile *' })
        foreach ($p in $profiles) {
            $restore = $null
            $pref = Join-Path $p.FullName 'Preferences'
            if (Test-Path -LiteralPath $pref) {
                $m = [regex]::Match((Get-Content -LiteralPath $pref -Raw), '"restore_on_startup"\s*:\s*(\d+)')
                if ($m.Success) { $restore = [int]$m.Groups[1].Value }
            }
            $sess = @()
            $sd = Join-Path $p.FullName 'Sessions'
            if (Test-Path -LiteralPath $sd) { $sess = @(Get-ChildItem -LiteralPath $sd -File | ForEach-Object { Get-FileMeta $_ }) }
            $out += [pscustomobject]@{
                Browser = $b; ProfileFolder = $p.Name
                RestoreOnStartup = $restore
                RestoreMeaning = $(switch ($restore) { 1 { 'continue where you left off' } 4 { 'specific pages' } 5 { 'new tab page' } default { 'not set / unknown' } })
                SessionFiles = $sess
            }
        }
    }
    $out
}

# ---------- 8. AI agent session stores (file names and dates only; never contents) ----------
$agents = Time-Section 'agents' {
    $home_ = $env:USERPROFILE
    $r = [ordered]@{}
    $cc = Join-Path $home_ '.claude\projects'
    if (Test-Path -LiteralPath $cc) {
        $files = @(Get-ChildItem -LiteralPath $cc -Filter '*.jsonl' -File -Recurse -Depth 2 -ErrorAction SilentlyContinue)
        $r.ClaudeCode = [pscustomobject]@{
            Projects = @(Get-ChildItem -LiteralPath $cc -Directory -ErrorAction SilentlyContinue).Count
            Sessions = $files.Count
            Latest   = @($files | Sort-Object LastWriteTime -Descending | Select-Object -First 10 | ForEach-Object {
                [pscustomobject]@{ Project = $_.Directory.Name; SessionId = $_.BaseName; Bytes = $_.Length; Modified = Fmt $_.LastWriteTime } })
            ResumeCommand = 'claude --resume <SessionId>  (run in the project folder)'
        }
    } else { $r.ClaudeCode = 'not found' }
    $cx = Join-Path $home_ '.codex\sessions'
    if (Test-Path -LiteralPath $cx) {
        $files = @(Get-ChildItem -LiteralPath $cx -Filter '*.jsonl' -File -Recurse -ErrorAction SilentlyContinue)
        $r.Codex = [pscustomobject]@{
            Sessions = $files.Count
            Latest = @($files | Sort-Object LastWriteTime -Descending | Select-Object -First 5 | ForEach-Object { Get-FileMeta $_ })
            ResumeCommand = 'codex resume <id>'
        }
    } else { $r.Codex = 'not found' }
    $ag = @()
    foreach ($d in @('.gemini\antigravity', '.gemini\antigravity-ide')) {
        $p = Join-Path $home_ $d
        if (Test-Path -LiteralPath $p) {
            $conv = Join-Path $p 'conversations'; $brain = Join-Path $p 'brain'
            $ag += [pscustomobject]@{
                Folder = $p
                ConversationFiles = $(if (Test-Path -LiteralPath $conv) { @(Get-ChildItem -LiteralPath $conv -File -ErrorAction SilentlyContinue).Count } else { 0 })
                BrainFolders = $(if (Test-Path -LiteralPath $brain) { @(Get-ChildItem -LiteralPath $brain -Directory -ErrorAction SilentlyContinue).Count } else { 0 })
            }
        }
    }
    $agWs = Join-Path $env:APPDATA 'Antigravity\User\workspaceStorage'
    $r.Antigravity = [pscustomobject]@{
        DataFolders = $ag
        WorkspaceStates = $(if (Test-Path -LiteralPath $agWs) { @(Get-ChildItem -LiteralPath $agWs -Directory -ErrorAction SilentlyContinue).Count } else { 'not found' })
    }
    $r.ClaudeDesktopData = Test-Path -LiteralPath (Join-Path $env:APPDATA 'Claude')
    $vs = Join-Path $env:APPDATA 'Code\User\settings.json'
    if (Test-Path -LiteralPath $vs) {
        $t = Get-Content -LiteralPath $vs -Raw
        $he = [regex]::Match($t, '"files\.hotExit"\s*:\s*"([^"]+)"'); $rw = [regex]::Match($t, '"window\.restoreWindows"\s*:\s*"([^"]+)"')
        $r.VSCode = [pscustomobject]@{
            HotExit = $(if ($he.Success) { $he.Groups[1].Value } else { 'default (onExit)' })
            RestoreWindows = $(if ($rw.Success) { $rw.Groups[1].Value } else { 'default' })
        }
    }
    [pscustomobject]$r
}

# ---------- 9. terminals ----------
$terminals = Time-Section 'terminals' {
    $wt = $null
    foreach ($pkg in @('Microsoft.WindowsTerminal_8wekyb3d8bbwe', 'Microsoft.WindowsTerminalPreview_8wekyb3d8bbwe')) {
        $f = Join-Path $env:LOCALAPPDATA "Packages\$pkg\LocalState\settings.json"
        if (Test-Path -LiteralPath $f) {
            $m = [regex]::Match((Get-Content -LiteralPath $f -Raw), '"firstWindowPreference"\s*:\s*"([^"]+)"')
            $wt = [pscustomobject]@{ Package = $pkg; FirstWindowPreference = $(if ($m.Success) { $m.Groups[1].Value } else { 'defaultProfile (default)' }) }
        }
    }
    $hist = Join-Path $env:APPDATA 'Microsoft\Windows\PowerShell\PSReadLine\ConsoleHost_history.txt'
    $histLines = 0
    if (Test-Path -LiteralPath $hist) { $histLines = (Get-Content -LiteralPath $hist -ErrorAction SilentlyContinue | Measure-Object -Line).Lines }
    $names = @('WindowsTerminal', 'cmd', 'powershell', 'pwsh', 'python', 'pythonw', 'node')
    $counts = [ordered]@{}
    foreach ($n in $names) { $counts[$n] = @(Get-Process -Name $n -ErrorAction SilentlyContinue).Count }
    [pscustomobject]@{
        WindowsTerminal = $wt
        PowerShellHistoryFile = (Test-Path -LiteralPath $hist); PowerShellHistoryLines = $histLines
        RunningCounts = [pscustomobject]$counts
        Note = 'Current folder of other shells is not read by this probe (needs the AVNI prompt hook or a P2 test).'
    }
}

# ---------- 10. Windows settings and storage ----------
$settings = Time-Section 'settingsAndStorage' {
    $c = New-Object System.IO.DriveInfo('C')
    $e = $null
    try { $d = New-Object System.IO.DriveInfo('E'); if ($d.IsReady) { $e = [math]::Round($d.AvailableFreeSpace / 1GB, 1) } } catch { }
    $hib = Get-ChildItem -LiteralPath 'C:\' -Force -Filter 'hiberfil.sys' -ErrorAction SilentlyContinue
    [pscustomobject]@{
        RestartAppsAfterSignIn = Get-Reg 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Winlogon' 'RestartApps'
        RestoreFolderWindowsAtLogon = Get-Reg 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced' 'PersistBrowsers'
        CFreeGB = [math]::Round($c.AvailableFreeSpace / 1GB, 1)
        EFreeGB = $e
        ETempWorkFolderExists = $(if ($e -ne $null) { Test-Path -LiteralPath 'E:\TEMP WORK FOR C' } else { $false })
        HiberfilGB = $(if ($hib) { [math]::Round($hib.Length / 1GB, 1) } else { 0 })
        AutoHotkeyRunning = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -like 'AutoHotkey*' }).Count
    }
}

# ---------- summary ----------
$byClass = @($windows | Group-Object ProposedClass | Sort-Object Count -Descending | ForEach-Object {
    [pscustomobject]@{ ProposedClass = $_.Name; Windows = $_.Count; Apps = (($_.Group | Select-Object -ExpandProperty App -Unique) -join ', ') } })
$total.Stop()

$report = [pscustomobject]@{
    RequestId = $RequestId
    Probe = 'Invoke-PauseProbe.ps1 v0.1 (read-only)'
    TakenAt = Fmt (Get-Date)
    ProbeMilliseconds = $total.ElapsedMilliseconds
    SectionMilliseconds = [pscustomobject]$timing
    Warnings = @($warnings)
    Summary = [pscustomobject]@{
        Windows = @($windows).Count
        ByProposedClass = $byClass
        ExplorerTabsListedSeparately = $(if ($explorer) { $explorer.TabsListedSeparately } else { 'not measured' })
        VirtualDesktops = $(if ($vdesk) { $vdesk.Count } else { 'not measured' })
    }
    Machine = $machine
    Windows = $windows
    VirtualDesktops = $vdesk
    Explorer = $explorer
    Office = $office
    Browsers = $browsers
    Agents = $agents
    Terminals = $terminals
    SettingsAndStorage = $settings
}

Write-Host "AVNI PAUSE probe ($RequestId) - read-only"
Write-Host ("Took {0} ms. Windows found: {1}. Explorer tabs listed separately: {2}" -f $total.ElapsedMilliseconds, @($windows).Count, $report.Summary.ExplorerTabsListedSeparately)
$byClass | Format-Table -AutoSize | Out-String | Write-Host
if ($warnings.Count -gt 0) { Write-Host 'Warnings:'; $warnings | ForEach-Object { Write-Host "  - $_" } }

if (-not $ConsoleOnly) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
    $file = Join-Path $OutDir ("probe-{0}.json" -f (Get-Date).ToString('yyyyMMdd-HHmmss'))
    $report | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $file -Encoding UTF8
    Write-Host "Saved: $file   (keep it on this PC; it holds window titles and file paths)"
}
