[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$InputFile,

    [ValidateSet('auto', 'wps', 'word')]
    [string]$App = 'auto',

    [ValidateRange(1, 50)]
    [int]$BatchSize = 4,

    [string]$OutputFile,

    [switch]$KeepMathTypeOpen,
    [switch]$OpenOutput,
    [switch]$NoCenterDisplay
)

$ErrorActionPreference = 'Stop'
$script:ToolName = 'MathType 公式批量转换'
$script:ToolVersion = '1.0'
$script:LogPath = Join-Path ([IO.Path]::GetTempPath()) ('MathTypeAuto_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.log')
$script:StartedMathType = $false
$script:MathTypeProcess = $null

try { $Host.UI.RawUI.WindowTitle = 'MathType 公式批量转换' } catch { }
if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne [System.Threading.ApartmentState]::STA) {
    Write-Host '请通过“MathType公式批量转换.bat”运行本工具（需要 STA 模式才能操作剪贴板和公式）。' -ForegroundColor Red
    exit 1
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class MathTypeAutoNative {
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern IntPtr GetLastActivePopup(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);
    [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    [DllImport("user32.dll")] public static extern IntPtr SetFocus(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool SwitchToThisWindow(IntPtr hWnd, bool fAltTab);

    public static bool ActivateWindow(IntPtr hWnd) {
        if (hWnd == IntPtr.Zero) return false;
        ShowWindow(hWnd, 9);
        uint processId;
        uint targetThread = GetWindowThreadProcessId(hWnd, out processId);
        uint currentThread = GetCurrentThreadId();
        bool attached = false;
        if (targetThread != 0 && targetThread != currentThread) {
            attached = AttachThreadInput(currentThread, targetThread, true);
        }
        try {
            BringWindowToTop(hWnd);
            SetForegroundWindow(hWnd);
            SwitchToThisWindow(hWnd, true);
            SetFocus(hWnd);
        } finally {
            if (attached) AttachThreadInput(currentThread, targetThread, false);
        }
        return GetForegroundWindow() == hWnd;
    }
}
'@

function Write-Ui {
    param(
        [string]$Message,
        [string]$Color = 'Gray'
    )
    Write-Host $Message -ForegroundColor $Color
    try {
        $stamp = Get-Date -Format 'HH:mm:ss'
        $line = $stamp + ' ' + $Message + [Environment]::NewLine
        [IO.File]::AppendAllText($script:LogPath, $line, (New-Object System.Text.UTF8Encoding($false)))
    } catch { }
}

function Format-Preview {
    param([string]$Text, [int]$Max = 70)
    $one = ($Text -replace '\s+', ' ').Trim()
    if ($one.Length -le $Max) { return $one }
    return $one.Substring(0, $Max) + '...'
}

function Release-ComObject {
    param($Object)
    if ($null -ne $Object) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Object) } catch { }
    }
}

function Set-WindowForeground {
    param([IntPtr]$WindowHandle)
    if ($WindowHandle -eq [IntPtr]::Zero) { return }
    try { [void][MathTypeAutoNative]::ActivateWindow($WindowHandle) } catch { }
}

function Get-MathTypePopup {
    param($Process)
    $Process.Refresh()
    $main = $Process.MainWindowHandle
    if ($main -eq [IntPtr]::Zero) { return [IntPtr]::Zero }
    $popup = [MathTypeAutoNative]::GetLastActivePopup($main)
    if ($popup -ne [IntPtr]::Zero -and $popup -ne $main -and [MathTypeAutoNative]::IsWindowVisible($popup)) {
        return $popup
    }
    return [IntPtr]::Zero
}

function Dismiss-MathTypePopups {
    param($Process)
    for ($i = 0; $i -lt 4; $i++) {
        $popup = Get-MathTypePopup $Process
        if ($popup -eq [IntPtr]::Zero) { return }
        Set-WindowForeground $popup
        Start-Sleep -Milliseconds 220
        [System.Windows.Forms.SendKeys]::SendWait('{ENTER}')
        Start-Sleep -Milliseconds 350
    }
}

function Get-DefaultDocxKind {
    try {
        $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\.docx\UserChoice'
        $prog = (Get-ItemProperty -LiteralPath $key -ErrorAction Stop).ProgId
        if ($prog -match 'Word') { return 'word' }
        if ($prog -match 'WPS|Kwps|wps') { return 'wps' }
    } catch { }
    return $null
}

function Get-EditorCandidates {
    param([string]$Preference)
    $all = @('wps', 'word')
    if ($Preference -ne 'auto') { return @($Preference) }

    $ordered = @()
    $default = Get-DefaultDocxKind
    if ($default) { $ordered += $default }
    foreach ($kind in $all) {
        if ($ordered -notcontains $kind) { $ordered += $kind }
    }
    return $ordered
}

function Get-EditorApp {
    param([string]$Preference)

    $kinds = Get-EditorCandidates $Preference
    $failures = @()
    foreach ($kind in $kinds) {
        $progId = if ($kind -eq 'wps') { 'KWps.Application' } else { 'Word.Application' }
        if (-not [Type]::GetTypeFromProgID($progId)) {
            $failures += ($kind + ' 未安装')
            continue
        }

        $application = $null
        try {
            $application = New-Object -ComObject $progId
            try { $application.Visible = $false } catch { }
            try { $application.DisplayAlerts = 0 } catch { }
            try { $application.ScreenUpdating = $false } catch { }

            $documentCount = $application.Documents.Count
            if ($documentCount -gt 0) {
                $failures += ($kind + ' 中已有打开的文档')
                Release-ComObject $application
                $application = $null
                continue
            }
            return [pscustomobject]@{
                Kind = $kind
                App  = $application
                Doc  = $null
            }
        }
        catch {
            $failures += ($kind + ' 启动失败：' + $_.Exception.Message)
            if ($application) { Release-ComObject $application }
            $application = $null
        }
    }

    $detail = ($failures -join '；')
    if ($detail) { $detail = '（' + $detail + '）' }
    throw ('无法启动可用的 WPS / Microsoft Word' + $detail + '。请先保存并关闭 WPS 或 Word 中已经打开的文档，再运行本工具。')
}

function Open-EditorDocument {
    param(
        [Parameter(Mandatory = $true)] $Context,
        [Parameter(Mandatory = $true)] [string]$Path
    )
    $doc = $Context.App.Documents.Open($Path)
    $Context.Doc = $doc
    return $doc
}

function Close-EditorContext {
    param(
        [Parameter(Mandatory = $true)] $Context
    )
    if ($null -ne $Context.Doc) {
        try { $Context.Doc.Close(0) } catch { }
        $Context.Doc = $null
    }
    if ($null -ne $Context.App) {
        try { $Context.App.ScreenUpdating = $true } catch { }
        try { $Context.App.Quit() } catch { }
        Release-ComObject $Context.App
        $Context.App = $null
    }
}

function Get-MathTypeExe {
    if ($env:MATHTYPE_EXE -and (Test-Path -LiteralPath $env:MATHTYPE_EXE -PathType Leaf)) {
        return $env:MATHTYPE_EXE
    }
    $candidates = New-Object System.Collections.Generic.List[string]
    $programFiles = [Environment]::GetFolderPath('ProgramFiles')
    $programFilesX86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
    if ($programFiles) { $candidates.Add((Join-Path $programFiles 'MathType\MathType.exe')) }
    if ($programFilesX86) { $candidates.Add((Join-Path $programFilesX86 'MathType\MathType.exe')) }
    $candidates.Add('C:\Program Files\MathType\MathType.exe')
    $candidates.Add('C:\Program Files (x86)\MathType\MathType.exe')

    foreach ($path in $candidates) {
        if ($path -and (Test-Path -LiteralPath $path -PathType Leaf)) { return $path }
    }
    return $null
}

function Start-MathTypeInstance {
    $existing = @(Get-Process -Name 'MathType' -ErrorAction SilentlyContinue)
    if ($existing.Count -gt 0) {
        throw '检测到 MathType 已经在运行。请先保存好你正在编辑的公式并关闭所有 MathType 窗口，然后重新运行本工具。'
    }

    $exe = Get-MathTypeExe
    if (-not $exe) {
        throw '未找到 MathType.exe。请先安装并激活 MathType 7，然后再运行本工具。'
    }
    if (-not [Type]::GetTypeFromProgID('Equation.DSMT4')) {
        throw '系统中没有检测到 MathType 的 OLE 公式组件（Equation.DSMT4）。请确认 MathType 已正确安装并激活。'
    }

    Write-Ui '正在启动 MathType...' 'DarkGray'
    $launcher = Start-Process -FilePath $exe -PassThru
    $process = $null
    $deadline = (Get-Date).AddSeconds(30)
    do {
        Start-Sleep -Milliseconds 400
        $process = Get-Process -Name 'MathType' -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1
    } while (-not $process -and (Get-Date) -lt $deadline)

    if (-not $process) {
        try {
            $all = @(Get-Process -Name 'MathType' -ErrorAction SilentlyContinue)
            foreach ($item in $all) { try { Stop-Process -Id $item.Id -Force } catch { } }
        } catch { }
        if ($launcher -and -not $launcher.HasExited) { try { Stop-Process -Id $launcher.Id -Force } catch { } }
        throw 'MathType 启动超时。请手动打开 MathType，确认没有授权弹窗或错误提示后再重试。'
    }

    $script:MathTypeProcess = $process
    $script:StartedMathType = $true
    try { [void]$process.WaitForInputIdle(5000) } catch { }
    Start-Sleep -Milliseconds 1400
    Set-WindowForeground $process.MainWindowHandle
    return $process
}

function Stop-MathTypeInstance {
    if (-not $script:StartedMathType) { return }
    if ($KeepMathTypeOpen) { return }
    if ($script:MathTypeProcess) {
        try {
            $script:MathTypeProcess.Refresh()
            if (-not $script:MathTypeProcess.HasExited) {
                Stop-Process -Id $script:MathTypeProcess.Id -Force -ErrorAction SilentlyContinue
            }
        } catch { }
    }
}

function Convert-TeXToClipboardObject {
    param([string]$TeX)

    $mtProcess = $script:MathTypeProcess
    if (-not $mtProcess) { throw 'MathType 没有启动。' }
    $mtProcess.Refresh()
    if ($mtProcess.HasExited) { throw 'MathType 异常退出。' }
    $hwnd = $mtProcess.MainWindowHandle
    if ($hwnd -eq [IntPtr]::Zero) { throw '找不到 MathType 主窗口。' }

    $lastProblem = ''
    for ($attempt = 1; $attempt -le 5; $attempt++) {
        # MathType can show an instructional note, an error box, or a tip after some
        # operations. Such a modal child becomes the active popup; activate that popup
        # (not the main frame) and dismiss it before trying again.
        Dismiss-MathTypePopups $mtProcess
        $mtProcess.Refresh()
        $hwnd = $mtProcess.MainWindowHandle
        if ($hwnd -eq [IntPtr]::Zero) { throw '找不到 MathType 主窗口。' }

        try {
            [System.Windows.Forms.Clipboard]::SetText($TeX)
        } catch {
            $lastProblem = '剪贴板被占用：' + $_.Exception.Message
            Start-Sleep -Milliseconds 500
            continue
        }

        Set-WindowForeground $hwnd
        Start-Sleep -Milliseconds 300
        $foreground = [MathTypeAutoNative]::GetForegroundWindow()
        if ($foreground -ne $hwnd) {
            # A popup may have appeared immediately after activation. Try to clear it
            # and make one more foreground attempt before using SendKeys.
            Dismiss-MathTypePopups $mtProcess
            Set-WindowForeground $hwnd
            Start-Sleep -Milliseconds 250
            $foreground = [MathTypeAutoNative]::GetForegroundWindow()
            if ($foreground -ne $hwnd) {
                $lastProblem = '未能将 MathType 窗口切换到前台（前台句柄 ' + $foreground + '）'
                Start-Sleep -Milliseconds 500
                continue
            }
        }

        [System.Windows.Forms.SendKeys]::SendWait('^a')
        [System.Windows.Forms.SendKeys]::SendWait('{DEL}')
        Start-Sleep -Milliseconds 150
        [System.Windows.Forms.SendKeys]::SendWait('^v')
        Start-Sleep -Milliseconds 900
        [System.Windows.Forms.SendKeys]::SendWait('^a')
        [System.Windows.Forms.SendKeys]::SendWait('^c')
        Start-Sleep -Milliseconds 800

        $data = [System.Windows.Forms.Clipboard]::GetDataObject()
        $formats = @()
        if ($data) { $formats = @($data.GetFormats()) }
        if ($formats | Where-Object { $_ -match 'MathType' }) {
            return
        }

        $lastProblem = 'MathType 返回的格式不是公式对象'
        try {
            $line = Get-Date -Format 'HH:mm:ss'
            $detail = $line + ' [diagnostic] clipboard formats=' + ($formats -join ', ') + ' foreground=' + $foreground + ' mathType=' + $hwnd + [Environment]::NewLine
            [IO.File]::AppendAllText($script:LogPath, $detail, (New-Object System.Text.UTF8Encoding($false)))
        } catch { }
        Dismiss-MathTypePopups $mtProcess
        Start-Sleep -Milliseconds 400
    }

    throw ('MathType 未能把这段 TeX 转换成公式对象。' + $lastProblem)
}

$script:FormulaRegex = [regex]'(?<!\\)\$\$[\s\S]*?(?<!\\)\$\$|(?<!\\)\\\[[\s\S]*?(?<!\\)\\\]|(?<!\\)\\\([\s\S]*?(?<!\\)\\\)|(?<!\\)\$(?!\$)(?:\\.|[^$\r\n])+?(?<!\\)\$'

function Get-MarkerDetails {
    param([string]$Full)
    $isDisplay = $false
    $tex = ''
    if ($Full.StartsWith('$$')) {
        $isDisplay = $true
        $tex = $Full.Substring(2, $Full.Length - 4)
    }
    elseif ($Full.StartsWith('\[') -or $Full.StartsWith('\(')) {
        $isDisplay = $Full.StartsWith('\[')
        $tex = $Full.Substring(2, $Full.Length - 4)
    }
    else {
        $tex = $Full.Substring(1, $Full.Length - 2)
    }
    return [pscustomobject]@{
        TeX = $tex.Trim()
        IsDisplay = $isDisplay
    }
}

function Count-FormulaMarkers {
    param([Parameter(Mandatory = $true)] $Document)
    $count = 0
    foreach ($paragraph in $Document.Paragraphs) {
        $text = [string]$paragraph.Range.Text
        if ($text.Length -gt 0) {
            $count += $script:FormulaRegex.Matches($text).Count
        }
    }
    return $count
}

function Find-LastFormulaMarker {
    param([Parameter(Mandatory = $true)] $Document)
    # Work from the end of the document backwards. Inserting an OLE object
    # to the right of all remaining markers cannot shift the character
    # offsets of those remaining markers in this/earlier paragraphs.
    $paragraphCount = $Document.Paragraphs.Count
    for ($index = $paragraphCount; $index -ge 1; $index--) {
        $paragraph = $Document.Paragraphs.Item($index)
        $text = [string]$paragraph.Range.Text
        if ($text.Length -eq 0) { continue }
        $matches = $script:FormulaRegex.Matches($text)
        if ($matches.Count -eq 0) { continue }
        $match = $matches[$matches.Count - 1]
        $details = Get-MarkerDetails $match.Value
        return [pscustomobject]@{
            Paragraph = $paragraph
            Index = $match.Index
            Length = $match.Length
            Full = $match.Value
            TeX = $details.TeX
            IsDisplay = $details.IsDisplay
        }
    }
    return $null
}

function Count-MathTypeShapes {
    param([Parameter(Mandatory = $true)] $Document)
    $count = 0
    foreach ($shape in $Document.InlineShapes) {
        try {
            if ($shape.Type -eq 1 -and $shape.OLEFormat.ClassType -eq 'Equation.DSMT4') {
                $count++
            }
        } catch { }
    }
    return $count
}

function Get-UniqueOutputPath {
    param([string]$DesiredPath)
    if (-not (Test-Path -LiteralPath $DesiredPath)) { return $DesiredPath }
    $directory = Split-Path -Parent $DesiredPath
    $base = [IO.Path]::GetFileNameWithoutExtension($DesiredPath)
    $extension = [IO.Path]::GetExtension($DesiredPath)
    for ($i = 2; $i -lt 1000; $i++) {
        $candidate = Join-Path $directory ($base + '_' + $i + $extension)
        if (-not (Test-Path -LiteralPath $candidate)) { return $candidate }
    }
    throw '输出文件名重复过多。'
}

function Close-BatchContext {
    param([Parameter(Mandatory = $true)] $Context)
    if ($null -ne $Context.Doc) {
        try { $Context.Doc.Save() } catch { }
        try { $Context.Doc.Close(0) } catch { }
        $Context.Doc = $null
    }
    if ($null -ne $Context.App) {
        try { $Context.App.ScreenUpdating = $true } catch { }
        try { $Context.App.Quit() } catch { }
        Release-ComObject $Context.App
        $Context.App = $null
    }
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
$exitCode = 0
$failureMessage = $null
$success = $false
$outputPathResolved = $null
$appContext = $null

try {
    $script:MathTypeProcess = $null

    Write-Ui ('=' * 64) 'Cyan'
    Write-Ui ('  ' + $script:ToolName + '  v' + $script:ToolVersion) 'Cyan'
    Write-Ui ('=' * 64) 'Cyan'

    if (-not $InputFile) {
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Title = '选择需要转换公式的 Word/WPS 文档'
        $dialog.Filter = 'Word 文档 (*.docx)|*.docx'
        $dialog.Multiselect = $false
        if ($dialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
            Write-Ui '已取消。' 'Yellow'
            exit 0
        }
        $InputFile = $dialog.FileName
    }

    $inputItem = Get-Item -LiteralPath $InputFile -ErrorAction Stop
    if ($inputItem.Extension -ine '.docx') {
        throw '目前只支持 .docx 文档。如果是 .doc 或 .wps，请先用 WPS 另存为 .docx 后再运行。'
    }
    $inputPath = $inputItem.FullName

    if (Get-Process -Name 'MathType' -ErrorAction SilentlyContinue) {
        throw '检测到 MathType 已经在运行。请先保存好正在编辑的公式，关闭所有 MathType 窗口后再重新运行本工具。'
    }

    if ($OutputFile) {
        $outputPath = [IO.Path]::GetFullPath($OutputFile)
        if ([IO.Path]::GetExtension($outputPath) -ine '.docx') {
            throw '输出文件必须以 .docx 结尾。'
        }
        if (Test-Path -LiteralPath $outputPath) {
            throw ('输出文件已经存在：' + $outputPath)
        }
    }
    else {
        $directory = Split-Path -Parent $inputPath
        $baseName = [IO.Path]::GetFileNameWithoutExtension($inputPath)
        $outputPath = Join-Path $directory ($baseName + '_MathType.docx')
    }
    $outputPathResolved = Get-UniqueOutputPath $outputPath

    Write-Ui ('输入：' + $inputPath) 'White'
    Write-Ui ('输出：' + $outputPathResolved) 'White'

    Copy-Item -LiteralPath $inputPath -Destination $outputPathResolved -Force

    $appContext = Get-EditorApp $App
    Write-Ui ('使用编辑器：' + $(if ($appContext.Kind -eq 'wps') { 'WPS 文字' } else { 'Microsoft Word' })) 'DarkGray'

    $document = Open-EditorDocument -Context $appContext -Path $outputPathResolved

    $total = Count-FormulaMarkers $document
    if ($total -eq 0) {
        try { $document.Close(0) } catch { }
        try { $appContext.App.Quit() } catch { }
        Release-ComObject $appContext.App
        $appContext = $null
        Remove-Item -LiteralPath $outputPathResolved -Force -ErrorAction SilentlyContinue
        Write-Ui '没有发现公式标记。请在文档中把公式写成 $...$（行内）或 \[...\]（独立显示），保存后再运行。' 'Yellow'
        $success = $true
        exit 0
    }

    $initialMathTypeCount = Count-MathTypeShapes $document
    Write-Ui ('发现 ' + $total + ' 个公式标记，开始转换...') 'Green'

    Start-MathTypeInstance | Out-Null
    $batchAppPreference = $appContext.Kind

    $completed = 0
    while ($completed -lt $total) {
        $marker = Find-LastFormulaMarker $document
        if (-not $marker) { break }

        $preview = Format-Preview $marker.TeX
        Write-Host -NoNewline ('[' + ($completed + 1) + '/' + $total + '] ')
        Write-Ui ('$ ' + $preview) 'DarkGray'

        $centerStandaloneDisplay = $false
        if (-not $NoCenterDisplay -and $marker.IsDisplay) {
            $paragraphText = ([string]$marker.Paragraph.Range.Text).Trim()
            if ($paragraphText -eq $marker.Full.Trim()) {
                $centerStandaloneDisplay = $true
            }
        }

        Convert-TeXToClipboardObject $marker.TeX

        $start = $marker.Paragraph.Range.Start + $marker.Index
        $end = $start + $marker.Length
        try {
            $formulaRange = $document.Range($start, $end)
            [void]$formulaRange.Select()
            [void]$appContext.App.Selection.Delete()
            [void]$appContext.App.Selection.Paste()
            if ($centerStandaloneDisplay) {
                try { $marker.Paragraph.Alignment = 1 } catch { }
                try { $marker.Paragraph.Format.FirstLineIndent = 0 } catch { }
            }
        }
        catch {
            # If pasting failed after the marker was deleted, restore the original marker
            # so that the partial output can be resumed safely.
            try {
                $restore = $document.Range($start, $start + $marker.Length)
                $restore.Text = $marker.Full
                $document.Save()
            } catch { }
            throw
        }

        Start-Sleep -Milliseconds 600
        $document.Save()
        $completed++

        if ($completed -lt $total -and ($completed % $BatchSize) -eq 0) {
            Write-Ui '  -> 已到批次边界，保存并重启编辑器以释放内存...' 'DarkGray'
            Close-BatchContext $appContext
            Start-Sleep -Milliseconds 1200
            $appContext = Get-EditorApp $batchAppPreference
            $document = Open-EditorDocument -Context $appContext -Path $outputPathResolved
        }
    }

    if ($completed -ne $total) {
        throw ('只完成了 ' + $completed + ' / ' + $total + ' 个公式，输出文件保留在：' + $outputPathResolved)
    }

    $remaining = Count-FormulaMarkers $document
    if ($remaining -gt 0) {
        throw ('转换后仍检测到 ' + $remaining + ' 个公式标记，输出文件保留在：' + $outputPathResolved)
    }

    $finalMathTypeCount = Count-MathTypeShapes $document
    $newMathTypeCount = $finalMathTypeCount - $initialMathTypeCount
    if ($newMathTypeCount -ne $total) {
        Write-Ui ('提示：检测到新增 MathType 对象 ' + $newMathTypeCount + ' 个，但标记数为 ' + $total + '。请打开文档确认公式是否都已成为 MathType 对象。') 'Yellow'
    }

    try { $document.Save() } catch { }
    try { $document.Close(0) } catch { }
    $appContext.Doc = $null
    try { $appContext.App.Quit() } catch { }
    Release-ComObject $appContext.App
    $appContext = $null

    Write-Ui ('完成：成功转换 ' + $total + ' 个公式。') 'Green'
    Write-Ui ('输出文件：' + $outputPathResolved) 'Green'
    $success = $true

    if ($OpenOutput) {
        Start-Process -FilePath $outputPathResolved | Out-Null
    }
}
catch {
    $failureMessage = $_.Exception.Message
    $exitCode = 1
    Write-Ui ('错误：' + $failureMessage) 'Red'
    Write-Ui '提示：如果文档里还有其他 MathType 窗口、WPS/Word 提示框或未保存内容，请先关闭它们后再重试。' 'Yellow'
    if ($outputPathResolved) {
        Write-Ui ('中间结果：' + $outputPathResolved) 'Yellow'
    }
    Write-Ui ('日志：' + $script:LogPath) 'DarkGray'
}
finally {
    if ($appContext) {
        if ($appContext.Doc) {
            try { $appContext.Doc.Save() } catch { }
            try { $appContext.Doc.Close(0) } catch { }
            $appContext.Doc = $null
        }
        if ($appContext.App) {
            try { $appContext.App.ScreenUpdating = $true } catch { }
            try { $appContext.App.Quit() } catch { }
            Release-ComObject $appContext.App
            $appContext.App = $null
        }
    }
    Stop-MathTypeInstance
}

if ($success) { exit 0 }
exit 1
