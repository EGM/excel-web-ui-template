<#
    Builds the VBA project of WebUITemplate.xlsm from src\.

    The workbook keeps its own copy of every VBA module in xl\vbaProject.bin,
    and that copy goes stale when a file in src\ changes. This script compares
    each source file with the code in the workbook and replaces only what
    differs:

        .bas       standard module     removed and imported again
        .cls       class module        removed and imported again
        .doccls    document module     code text replaced (cannot be removed)
        .frm/.frx  user form           removed and imported again

    Every VBA file in src\ is built. To add a module, add its file to src\.
    To remove a module, delete its file from src\. The script also removes the
    workbook module when its source file was deleted from src\ (found in the
    git history). Workbook modules that have no source file, such as
    ThisWorkbook and the sheets, are never removed.

    Nothing is written to the real workbook until the built copy opens in
    Excel, compiles the whole VBA project and runs a small test macro. Excel
    and the VBA editor are shown briefly for the compile check, so a compile
    error can be read and reported.
    Excel must be closed and the workbook must not be open.

    Excel must also allow access to the VBA project:
        File > Options > Trust Center > Trust Center Settings >
        Macro Settings > Trust access to the VBA project object model.

    Run it from the repo root:
        powershell.exe -NoProfile -ExecutionPolicy Bypass -File build-vba.ps1
        powershell.exe -NoProfile -ExecutionPolicy Bypass -File build-vba.ps1 -DryRun
        powershell.exe -NoProfile -ExecutionPolicy Bypass -File build-vba.ps1 -All

    Options:
        -DryRun          Show what would change. Change no file.
        -All             Replace every source module, even when it looks the same.
        -WorkbookPath    Build into another workbook file.
        -SourceDir       Read VBA source files from another folder.
#>
[CmdletBinding()]
param(
    [string] $WorkbookPath  = '',
    [string] $SourceDir     = '',
    [switch] $DryRun,
    [switch] $All
)

$ErrorActionPreference = 'Stop'

$repoRoot = $PSScriptRoot
if ([string]::IsNullOrEmpty($WorkbookPath))  { $WorkbookPath  = Join-Path $repoRoot 'WebUITemplate.xlsm' }
if ([string]::IsNullOrEmpty($SourceDir))     { $SourceDir     = Join-Path $repoRoot 'src' }

if (-not (Test-Path -LiteralPath $WorkbookPath))  { throw "File not found: $WorkbookPath" }
if (-not (Test-Path -LiteralPath $SourceDir))     { throw "Folder not found: $SourceDir" }

# ---------------------------------------------------------------- workbook state

if (-not $DryRun) {
    $lockPath = Join-Path (Split-Path -Parent $WorkbookPath) ('~$' + (Split-Path -Leaf $WorkbookPath))
    if (Test-Path -LiteralPath $lockPath) {
        throw ('The workbook is open in Excel (lock file: ' + $lockPath + '). Close it and run again.')
    }
}

# ---------------------------------------------------------------- helpers

# The source files are saved in the Windows ANSI code page (older VBIDE files),
# unless they start with a byte order mark. Read them the same way Excel does,
# so characters such as the em dash in a comment compare equal.
function Read-SourceText {
    param([string] $Path)

    $bytes = [System.IO.File]::ReadAllBytes($Path)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    return [System.Text.Encoding]::Default.GetString($bytes)
}

# Lines of code that count for the comparison. The file headers, the form
# control block and the Attribute lines are not part of the code module, and
# Excel trims blank lines at the top and bottom.
function Get-CodeLines {
    param([string] $Text, [string] $Extension)

    $text  = $Text.TrimStart([char]0xFEFF)
    $lines = @($text -split "`r?`n")
    $out   = New-Object System.Collections.Generic.List[string]
    $i     = 0
    $ext   = $Extension.ToLower()

    if ($ext -eq '.cls') {
        if ($i -lt $lines.Count -and $lines[$i] -match '^\s*VERSION\s') {
            while ($i -lt $lines.Count -and $lines[$i] -notmatch '^\s*END\s*$') { $i++ }
            $i++
        }
    }
    elseif ($ext -eq '.frm') {
        if ($i -lt $lines.Count -and $lines[$i] -match '^\s*VERSION\s') { $i++ }
        while ($i -lt $lines.Count -and $lines[$i] -match '^\s*(\r?\n)*\s*$') { $i++ }
        if ($i -lt $lines.Count -and $lines[$i] -match '^\s*Begin\b') {
            $depth = 0
            while ($i -lt $lines.Count) {
                if ($lines[$i] -match '^\s*Begin\b') { $depth++ }
                elseif ($lines[$i] -match '^\s*End\s*$') {
                    $depth--
                    if ($depth -le 0) { $i++; break }
                }
                $i++
            }
        }
    }

    for (; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match '^\s*Attribute\s+') { continue }
        $out.Add($lines[$i])
    }

    while ($out.Count -gt 0 -and $out[0].Trim() -eq '') { $out.RemoveAt(0) }
    while ($out.Count -gt 0 -and $out[$out.Count - 1].Trim() -eq '') { $out.RemoveAt($out.Count - 1) }
    return ,$out
}

# Text to put into a document module. Document modules cannot be removed and
# imported again, so their code text is replaced. Header lines must not go in.
function Get-DocumentModuleCode {
    param([string] $Text)

    $raw   = $Text.TrimStart([char]0xFEFF)
    $lines = @($raw -split "`r?`n" | Where-Object { $_ -notmatch '^\s*Attribute\s+' })
    return (($lines -join "`r`n").Trim("`r", "`n"))
}

# VBA is not case sensitive, and Excel rewrites some names to the case of the
# declaration (Err.description -> Err.Description). Compare without case and
# without trailing spaces, so only a real code change counts.
function Compare-CodeLines {
    param($Left, $Right)

    if ($Left.Count -ne $Right.Count) { return $false }
    for ($i = 0; $i -lt $Left.Count; $i++) {
        if ($Left[$i].TrimEnd() -ine $Right[$i].TrimEnd()) { return $false }
    }
    return $true
}

# Names of source files that were deleted from src\ according to git.
function Get-DeletedModuleNames {
    param([string] $Root)

    $names = New-Object System.Collections.Generic.List[string]
    try {
        $out = & git -C $Root log --diff-filter=D --name-only --format= -- src 2>$null
    }
    catch {
        return ,$names
    }
    foreach ($raw in @($out)) {
        if ([string]::IsNullOrWhiteSpace($raw)) { continue }
        $path = $raw.Trim()
        $ext  = [System.IO.Path]::GetExtension($path).ToLower()
        if ($ext -notin '.bas', '.cls', '.frm') { continue }
        $name = [System.IO.Path]::GetFileNameWithoutExtension($path)
        if (-not $names.Contains($name)) { $names.Add($name) }
    }
    return ,$names
}

# Excel started with Visible=True can stay alive after Quit and COM release.
# Stop the exact process we started (its PID is known), never another one.
function Stop-OwnedExcel {
    param([int] $ExcelProcessId)

    if ($ExcelProcessId -le 0) { return }
    $p = Get-Process -Id $ExcelProcessId -ErrorAction SilentlyContinue
    if ($null -eq $p) { return }
    try { $p.WaitForExit(1000) | Out-Null } catch { }
    $p = Get-Process -Id $ExcelProcessId -ErrorAction SilentlyContinue
    if ($null -ne $p) {
        try { $p.Kill() } catch { }
        try { $p.WaitForExit(5000) | Out-Null } catch { }
    }
}

# ---------------------------------------------------------------- source list

$modules       = New-Object System.Collections.Generic.List[object]
$seen          = @{}
$skipped       = New-Object System.Collections.Generic.List[string]

foreach ($file in (Get-ChildItem -LiteralPath $SourceDir -File | Sort-Object Name)) {
    $ext = $file.Extension.ToLower()
    if ($ext -notin '.bas', '.cls', '.doccls', '.frm') {
        if ($ext -ne '.frx') { $skipped.Add($file.Name) }
        continue
    }
    if ($seen.ContainsKey($file.BaseName)) {
        throw ("Two source files give the module name " + $file.BaseName + ': ' + $seen[$file.BaseName] + ', ' + $file.Name)
    }
    $seen[$file.BaseName] = $file.Name

    if ($ext -eq '.frm') {
        $frx = [System.IO.Path]::ChangeExtension($file.FullName, '.frx')
        if (-not (Test-Path -LiteralPath $frx)) {
            throw ("User form " + $file.Name + ' has no .frx file next to it: ' + $frx)
        }
    }

    $modules.Add([pscustomobject]@{
        Name  = $file.BaseName
        File  = $file.Name
        Path  = $file.FullName
        Ext   = $ext
        Lines = (Get-CodeLines -Text (Read-SourceText -Path $file.FullName) -Extension $ext)
    })
}

$deletedNames = Get-DeletedModuleNames -Root $repoRoot

# ---------------------------------------------------------------- work copy

$tempDir   = Join-Path $env:TEMP ('vba-build-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$backupDir = Join-Path $env:TEMP ('vba-backup-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $tempDir | Out-Null
$copyPath = Join-Path $tempDir (Split-Path -Leaf $WorkbookPath)
Copy-Item -LiteralPath $WorkbookPath -Destination $copyPath

$excel         = $null
$workbook      = $null
$checkExcelPid = 0
$plan          = New-Object System.Collections.Generic.List[object]
$kept          = New-Object System.Collections.Generic.List[string]

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible            = $false
    $excel.DisplayAlerts      = $false
    $excel.EnableEvents       = $false
    $excel.AskToUpdateLinks   = $false
    $excel.ScreenUpdating     = $false
    $excel.AutomationSecurity = 3   # do not run any macro while the file is open

    $workbook = $excel.Workbooks.Open($copyPath, 0, $false)

    try {
        $project = $workbook.VBProject
        $null = $project.Name
    }
    catch {
        throw ('Cannot read the VBA project of the workbook. Turn on ' +
               '"Trust access to the VBA project object model" in Excel Trust ' +
               'Center, then run this script again. Excel said: ' +
               $_.Exception.Message)
    }

    $components = @{}
    foreach ($comp in $project.VBComponents) { $components[$comp.Name] = $comp }

    # ------------------------------------------------------------ plan

    foreach ($m in $modules) {
        $action = ''
        $note   = ''

        if (-not $components.ContainsKey($m.Name)) {
            if ($m.Ext -eq '.doccls') {
                throw ("The workbook has no document module " + $m.Name + ' for ' + $m.File + '.')
            }
            $action = 'add'
            $note   = ($m.Lines.Count.ToString() + ' lines')
        }
        else {
            $comp = $components[$m.Name]
            $cm   = $comp.CodeModule
            $wbText = if ($cm.CountOfLines -gt 0) { $cm.Lines(1, $cm.CountOfLines) } else { '' }
            $wbLines = Get-CodeLines -Text $wbText -Extension $m.Ext
            $same = Compare-CodeLines -Left $wbLines -Right $m.Lines

            if ($All) {
                $action = 'replace'
                $note   = 'forced by -All'
            }
            elseif (-not $same) {
                $action = 'replace'
                $note   = ($wbLines.Count.ToString() + ' -> ' + $m.Lines.Count.ToString() + ' lines')
            }
            else {
                $action = 'same'
            }
        }

        $plan.Add([pscustomobject]@{
            Action = $action
            Kind   = $m.Ext.TrimStart('.')
            Name   = $m.Name
            File   = $m.File
            Path   = $m.Path
            Note   = $note
        })
    }

    foreach ($name in $deletedNames) {
        if ($seen.ContainsKey($name)) { continue }
        if (-not $components.ContainsKey($name)) { continue }
        $comp = $components[$name]
        if ($comp.Type -eq 100) {
            $kept.Add($name + ' (document module; not removed)')
            continue
        }
        $plan.Add([pscustomobject]@{
            Action = 'remove'
            Kind   = 'deleted'
            Name   = $name
            File   = ''
            Path   = ''
            Note   = 'source file was deleted from src'
        })
    }

    foreach ($comp in $project.VBComponents) {
        if ($seen.ContainsKey($comp.Name)) { continue }
        if ($deletedNames.Contains($comp.Name)) { continue }
        $kept.Add($comp.Name)
    }

    # ------------------------------------------------------------ report

    $changes = @($plan | Where-Object { $_.Action -ne 'same' })
    $sames   = @($plan | Where-Object { $_.Action -eq 'same' })

    Write-Host ("Workbook      : " + $WorkbookPath)
    Write-Host ("Source        : " + $SourceDir)
    Write-Host ("Modules       : " + $modules.Count + ' VBA files in src, ' + $components.Count + ' in workbook')
    Write-Host ''

    foreach ($p in $changes) {
        $line = ('{0,-8} {1,-15} {2,-20} {3}' -f $p.Action.ToUpper(), $p.Kind, $p.Name, $p.Note)
        Write-Host $line.TrimEnd()
    }
    foreach ($p in $sames) {
        $line = ('{0,-8} {1,-15} {2,-20} {3}' -f 'SAME', $p.Kind, $p.Name, $p.Note)
        Write-Host $line.TrimEnd()
    }
    if ($kept.Count -gt 0) {
        Write-Host ''
        Write-Host ('Kept (not in src): ' + ($kept -join ', '))
    }
    if ($skipped.Count -gt 0) {
        Write-Host ('Not VBA (skipped): ' + ($skipped -join ', '))
    }

    Write-Host ''
    Write-Host ("To change     : " + $changes.Count + ' module(s)')

    if ($DryRun) {
        Write-Host 'Dry run: no file was changed.'
        return
    }

    if ($changes.Count -eq 0) {
        Write-Host 'The workbook already matches src. Nothing to do.'
        return
    }

    # ------------------------------------------------------------ apply

    foreach ($p in $changes) {
        if ($p.Action -eq 'remove') {
            $project.VBComponents.Remove($project.VBComponents.Item($p.Name))
            continue
        }
        if ($p.Kind -eq 'doccls') {
            $comp = $project.VBComponents.Item($p.Name)
            $cm   = $comp.CodeModule
            $code = Get-DocumentModuleCode -Text (Read-SourceText -Path $p.Path)
            if ($cm.CountOfLines -gt 0) { $cm.DeleteLines(1, $cm.CountOfLines) }
            if ($code -ne '') { $cm.AddFromString($code) }
            continue
        }
        if ($p.Action -eq 'replace') {
            $project.VBComponents.Remove($project.VBComponents.Item($p.Name))
        }
        $null = $project.VBComponents.Import($p.Path)
    }

    $workbook.Save()
    $workbook.Close($false)
    $workbook = $null
    $excel.Quit()
    $excel = $null

    # ------------------------------------------------------------ compile check

    # Open a copy of the built file, compile the whole project, then run a tiny
    # macro. Excel and the VBE must be visible: with a hidden host, VBA turns a
    # compile error into a silent failure. A compile error dialog is detected,
    # read and dismissed by VbaCompileWatch on a second thread, because the
    # compile call blocks until the dialog is closed.
    $checkPath = Join-Path $tempDir ('check-' + (Split-Path -Leaf $WorkbookPath))
    Copy-Item -LiteralPath $copyPath -Destination $checkPath

    if (-not ('VbaCompileWatch' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

public static class VbaCompileWatch
{
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumWindowsProc cb, IntPtr lParam);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc cb, IntPtr lParam);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

    public static volatile bool Stop;
    public static bool Found;
    public static string DialogText;
    public static bool TimedOut;
    static uint excelPid;
    static Thread worker;
    static int timeoutMs;

    public static void Start(uint pid, int timeout)
    {
        excelPid = pid;
        timeoutMs = timeout;
        Found = false;
        TimedOut = false;
        DialogText = null;
        Stop = false;
        worker = new Thread(Poll);
        worker.IsBackground = true;
        worker.Start();
    }

    public static uint PidOfWindow(IntPtr hWnd)
    {
        uint pid;
        GetWindowThreadProcessId(hWnd, out pid);
        return pid;
    }

    public static void Finish()
    {
        Stop = true;
        if (worker != null) { worker.Join(500); worker = null; }
    }

    static string ClassOf(IntPtr h)
    {
        StringBuilder sb = new StringBuilder(256);
        GetClassName(h, sb, sb.Capacity);
        return sb.ToString();
    }

    static string TextOf(IntPtr h)
    {
        StringBuilder sb = new StringBuilder(2048);
        GetWindowText(h, sb, sb.Capacity);
        return sb.ToString();
    }

    static IntPtr FindCompileDialog()
    {
        IntPtr found = IntPtr.Zero;
        EnumWindows(delegate(IntPtr h, IntPtr l)
        {
            if (ClassOf(h) != "#32770") return true;
            uint pid;
            GetWindowThreadProcessId(h, out pid);
            if (pid != excelPid) return true;
            string title = TextOf(h);
            if (title.IndexOf("Visual Basic", StringComparison.OrdinalIgnoreCase) < 0) return true;
            found = h;
            return false;
        }, IntPtr.Zero);
        return found;
    }

    static void Poll()
    {
        Stopwatch sw = Stopwatch.StartNew();
        while (!Stop)
        {
            IntPtr dlg = FindCompileDialog();
            if (dlg != IntPtr.Zero)
            {
                List<string> parts = new List<string>();
                IntPtr ok = IntPtr.Zero;
                string title = TextOf(dlg);
                EnumChildWindows(dlg, delegate(IntPtr c, IntPtr l)
                {
                    string cls = ClassOf(c);
                    string txt = TextOf(c);
                    if (cls == "Button")
                    {
                        if (txt.Replace("&", "").Trim().Equals("OK", StringComparison.OrdinalIgnoreCase)) ok = c;
                    }
                    else if (cls == "Static" && !string.IsNullOrWhiteSpace(txt))
                    {
                        if (!parts.Contains(txt.Trim())) parts.Add(txt.Trim());
                    }
                    return true;
                }, IntPtr.Zero);
                DialogText = title + ": " + string.Join(" | ", parts.ToArray());
                Found = true;
                if (ok != IntPtr.Zero) PostMessage(ok, 0x00F5, IntPtr.Zero, IntPtr.Zero);   // BM_CLICK
                else PostMessage(dlg, 0x0010, IntPtr.Zero, IntPtr.Zero);                   // WM_CLOSE
                return;
            }
            if (sw.ElapsedMilliseconds > timeoutMs)
            {
                TimedOut = true;
                try { Process.GetProcessById((int)excelPid).Kill(); } catch { }
                return;
            }
            Thread.Sleep(50);
        }
    }
}
'@
    }

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible            = $false
    $excel.DisplayAlerts      = $false
    $excel.EnableEvents       = $false
    $excel.AskToUpdateLinks   = $false
    $excel.ScreenUpdating     = $false
    $excel.AutomationSecurity = 1   # macros may run

    $workbook = $excel.Workbooks.Open($checkPath, 0, $false)
    $checkExcelPid = [int][VbaCompileWatch]::PidOfWindow([IntPtr]$excel.Hwnd)

    $checkModule = $workbook.VBProject.VBComponents.Add(1)   # 1 = standard module
    $checkModule.Name = 'BuildCheck'
    $checkModule.CodeModule.AddFromString("Option Explicit`r`n`r`nPublic Sub Ping()`r`nEnd Sub")

    $excel.Visible                = $true
    $excel.VBE.MainWindow.Visible = $true
    $excel.VBE.ActiveVBProject    = $workbook.VBProject

    $compile = $excel.VBE.CommandBars.FindControl(1, 578)   # Compile VBAProject
    if ($null -eq $compile) {
        throw 'Cannot find the Compile command in the VBA editor.'
    }

    $compileProblem = ''
    [VbaCompileWatch]::Start([uint32]$checkExcelPid, 60000)
    try {
        try { $compile.Execute() } catch { }
        $deadline = (Get-Date).AddSeconds(60)
        while (-not [VbaCompileWatch]::Found -and -not [VbaCompileWatch]::TimedOut) {
            $stillEnabled = $true
            try { $stillEnabled = [bool]$compile.Enabled } catch { }
            if (-not $stillEnabled) { break }
            if ((Get-Date) -ge $deadline) { break }
            Start-Sleep -Milliseconds 50
        }
        if ([VbaCompileWatch]::Found) {
            $compileProblem = [VbaCompileWatch]::DialogText
        }
        elseif ([VbaCompileWatch]::TimedOut) {
            $compileProblem = 'The compile check did not finish in 60 seconds.'
        }
        else {
            $stillEnabled = $true
            try { $stillEnabled = [bool]$compile.Enabled } catch { }
            if ($stillEnabled) { $compileProblem = 'The compile check did not finish.' }
        }
    }
    finally {
        [VbaCompileWatch]::Finish()
    }

    if ($compileProblem -ne '') {
        $message = ($compileProblem -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }) -join ' '
        $detail  = 'The VBA project does not compile. The workbook was not changed.' + "`r`n" + 'Excel said: ' + $message
        try {
            $pane = $excel.VBE.ActiveCodePane
            if ($null -ne $pane) {
                $lineNo = 0; $col = 0; $endLine = 0; $endCol = 0
                $pane.GetSelection([ref]$lineNo, [ref]$col, [ref]$endLine, [ref]$endCol)
                $moduleName = $pane.CodeModule.Parent.Name
                $codeLine = ''
                if ($lineNo -ge 1) { $codeLine = $pane.CodeModule.Lines($lineNo, 1).Trim() }
                $detail += ' ' + "`r`n" + 'Module: ' + $moduleName + ', line ' + $lineNo
                if ($codeLine -ne '') { $detail += ': ' + $codeLine }
            }
        }
        catch { }
        throw $detail
    }

    # The compile passed. Now prove that the project can run a macro.
    try {
        $null = $excel.Run('BuildCheck.Ping')
    }
    catch {
        throw ('The built VBA project cannot run a macro. The workbook was not changed. ' +
               'Excel said: ' + $_.Exception.Message)
    }
    $compile = $null
    $checkModule = $null
    $workbook.Close($false)
    $workbook = $null
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    $excel = $null
    Stop-OwnedExcel -ExcelProcessId $checkExcelPid
    $checkExcelPid = 0

    # ------------------------------------------------------------ write back

    New-Item -ItemType Directory -Path $backupDir | Out-Null
    Copy-Item -LiteralPath $WorkbookPath -Destination (Join-Path $backupDir (Split-Path -Leaf $WorkbookPath))
    Copy-Item -LiteralPath $copyPath -Destination $WorkbookPath -Force

    Write-Host ''
    Write-Host ("Compile check : passed")
    Write-Host ("Macro check   : passed")
    Write-Host ("Backup        : " + (Join-Path $backupDir (Split-Path -Leaf $WorkbookPath)))
    Write-Host ("Saved         : " + $WorkbookPath)
}
finally {
    if ($null -ne $workbook) {
        try { $workbook.Close($false) } catch { }
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { }
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch { }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Stop-OwnedExcel -ExcelProcessId $checkExcelPid
    Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
}
