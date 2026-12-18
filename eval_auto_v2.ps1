#requires -Version 5.1
<#
.SYNOPSIS
    教材评价自动评价 v2.2（Windows / Edge / Chrome / UI Automation）。

.DESCRIPTION
    依据《附件四：教材评价流程》区分学生、教师两种评价表：
      Student：6 道满意度单选题（非常满意 / 满意 / 不满意），默认全部选择「非常满意」。
      Teacher：按文档顺序填写 5 个得分（编写理念、教学内容、体系结构、呈现形式、附加分）。

    脚本只复用浏览器中已经登录的会话，不读取账号、密码或 Cookie，也不直接调用网站接口。

.EXAMPLE
    .\eval_auto_v2.ps1 -Role Student -DryRun

.EXAMPLE
    .\eval_auto_v2.ps1 -Role Student -MaxBooks 1

.EXAMPLE
    .\eval_auto_v2.ps1 -Role Teacher -ScoreFile .\teacher_scores.csv -DryRun
#>
[CmdletBinding()]
param(
    [ValidateSet('Student', 'Teacher')]
    [string]$Role = 'Student',

    [ValidateSet('非常满意', '满意', '不满意')]
    [string]$Answer = '非常满意',

    [string]$TeacherScores = '',

    [string]$ScoreFile = '',

    [string]$TargetUrl = 'https://www.jslyjc.net/index/eva/shu_list',

    [ValidateRange(1, 500)]
    [int]$MaxPages = 200,

    [ValidateRange(0, 100000)]
    [int]$MaxBooks = 0,

    [switch]$DryRun,

    [switch]$Diagnose
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes

# 控制台统一为 UTF-8，避免从 macOS 传到 Windows 后中文提示显示为乱码。
try {
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [Console]::InputEncoding = $utf8NoBom
    [Console]::OutputEncoding = $utf8NoBom
    $OutputEncoding = $utf8NoBom
} catch { }

$script:Version = '2.2'
$script:ScriptTitle = '教材评价自动评价'
$script:ScoreCategories = @(
    @{ Name = '编写理念'; Max = 20 },
    @{ Name = '教学内容'; Max = 40 },
    @{ Name = '体系结构'; Max = 25 },
    @{ Name = '呈现形式'; Max = 15 },
    @{ Name = '附加分';   Max = 10 }
)
$script:SubmitNames = @('确认提交评价', '提交评价', '确认提交')
$script:NextNames = @('»', '›', '下一页', '下页', '>>')
$script:OkButtonNames = @('确定', '确认', '好的', '知道了')
$script:SuccessPattern = '评价成功|提交成功|评价已完成|提交完成|保存成功'

# ---------- 日志 ----------
$script:LogDir = Join-Path $PSScriptRoot 'logs'
if (-not (Test-Path -LiteralPath $script:LogDir)) {
    New-Item -ItemType Directory -Path $script:LogDir -Force | Out-Null
}
$script:LogPath = Join-Path $script:LogDir ("eval_v2_{0}_{1}.log" -f (Get-Date -Format 'yyyyMMdd_HHmmss'), $PID)

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][string]$Message,
        [ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'STEP')][string]$Level = 'INFO'
    )
    $line = "[{0}][{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    try {
        Add-Content -LiteralPath $script:LogPath -Value $line -Encoding UTF8 -ErrorAction Stop
    } catch {
        # 日志写入失败时仍然保留控制台输出。
    }
    switch ($Level) {
        'OK'    { Write-Host "  [OK]   $Message" -ForegroundColor Green }
        'WARN'  { Write-Host "  [WARN] $Message" -ForegroundColor Yellow }
        'ERROR' { Write-Host "  [ERR]  $Message" -ForegroundColor Red }
        'STEP'  { Write-Host "  [>>]   $Message" -ForegroundColor Cyan }
        default { Write-Host "  [i]    $Message" -ForegroundColor Gray }
    }
}

function Write-Banner {
    param([string]$ModeText, [string]$Subtitle)
    try { $Host.UI.RawUI.WindowTitle = "$script:ScriptTitle v$script:Version [$ModeText]" } catch { }
    Clear-Host
    Write-Host ''
    Write-Host '  ============================================================' -ForegroundColor DarkCyan
    Write-Host "          $script:ScriptTitle  v$script:Version  [$ModeText]" -ForegroundColor Cyan
    Write-Host "          $Subtitle" -ForegroundColor DarkGray
    Write-Host '  ============================================================' -ForegroundColor DarkCyan
    Write-Host ''
    Write-Host '  提示：运行期间保持浏览器窗口可见，不要手动点击或切换标签页。' -ForegroundColor Gray
    Write-Host ''
}

function Write-Section {
    param([string]$Text)
    Write-Host ''
    Write-Host '  ------------------------------------------------------------' -ForegroundColor DarkCyan
    Write-Host "   $Text" -ForegroundColor Cyan
    Write-Host '  ------------------------------------------------------------' -ForegroundColor DarkCyan
}

function Show-Summary {
    param(
        [int]$Pages,
        [int]$Submits,
        [TimeSpan]$Elapsed,
        [string]$StopReason,
        [bool]$IsDryRun
    )
    $title = if ($IsDryRun) { '预 演 结 束（未 提 交）' } else { '处 理 完 成' }
    Write-Host ''
    Write-Host '  ============================================================' -ForegroundColor DarkGreen
    Write-Host "                     $title" -ForegroundColor Green
    Write-Host '  ============================================================' -ForegroundColor DarkGreen
    Write-Host ("    处理页数 : {0}" -f $Pages) -ForegroundColor Gray
    Write-Host ("    提交项目 : {0}" -f $Submits) -ForegroundColor Gray
    Write-Host ("    运行用时 : {0:hh\:mm\:ss}" -f $Elapsed) -ForegroundColor Gray
    if ($StopReason) { Write-Host ("    结束原因 : {0}" -f $StopReason) -ForegroundColor Yellow }
    Write-Host ("    日志文件 : {0}" -f $script:LogPath) -ForegroundColor DarkGray
    Write-Host '  ============================================================' -ForegroundColor DarkGreen
    Write-Host ''
}

# ---------- UI Automation 基础 ----------
function Get-BrowserProcess {
    $procs = @(Get-Process -Name msedge, chrome -ErrorAction SilentlyContinue |
        Where-Object { $_.MainWindowHandle -ne 0 -and -not [string]::IsNullOrWhiteSpace($_.MainWindowTitle) })
    if ($procs.Count -eq 0) { return $null }
    $hits = @($procs | Where-Object { $_.MainWindowTitle -match '教材评价|教材管理信息系统' })
    if ($hits.Count -eq 0) { return $null }
    return ($hits | Sort-Object StartTime -Descending | Select-Object -First 1)
}

function Get-BrowserRoot {
    $p = Get-BrowserProcess
    if (-not $p) { return $null }
    try {
        return [System.Windows.Automation.AutomationElement]::FromHandle($p.MainWindowHandle)
    } catch {
        return $null
    }
}

function Find-BrowserExecutable {
    $candidates = @()
    $pf86 = ${env:ProgramFiles(x86)}
    $pf = $env:ProgramFiles
    $localApp = $env:LOCALAPPDATA
    if ($pf86) { $candidates += (Join-Path $pf86 'Microsoft\Edge\Application\msedge.exe') }
    if ($pf)   { $candidates += (Join-Path $pf 'Microsoft\Edge\Application\msedge.exe') }
    if ($localApp) { $candidates += (Join-Path $localApp 'Google\Chrome\Application\chrome.exe') }
    if ($pf)   { $candidates += (Join-Path $pf 'Google\Chrome\Application\chrome.exe') }
    if ($pf86) { $candidates += (Join-Path $pf86 'Google\Chrome\Application\chrome.exe') }
    foreach ($p in $candidates) {
        if (Test-Path -LiteralPath $p -PathType Leaf) { return $p }
    }
    return $null
}

function Open-EvaluationBrowser {
    if (Get-BrowserProcess) { return }
    $exe = Find-BrowserExecutable
    if ($exe) {
        Write-Log "未检测到教材评价窗口，启动浏览器：$exe" STEP
        Start-Process -FilePath $exe -ArgumentList @($TargetUrl) | Out-Null
    } else {
        Write-Log '未找到标准的 Edge/Chrome 安装路径，尝试用系统默认程序打开目标地址。' WARN
        Start-Process -FilePath $TargetUrl | Out-Null
    }
    $deadline = (Get-Date).AddSeconds(25)
    while ((Get-Date) -lt $deadline) {
        if (Get-BrowserProcess) { return }
        Start-Sleep -Milliseconds 500
    }
    throw '已尝试打开教材评价页面，但 25 秒内未检测到标题含「教材评价」的 Edge/Chrome 窗口。请手动打开并登录后重试。'
}

function Expand-BrowserWindow {
    param($Root)
    try {
        $wp = $Root.GetCurrentPattern([System.Windows.Automation.WindowPattern]::Pattern)
        if ($wp.Current.WindowVisualState -eq [System.Windows.Automation.WindowVisualState]::Minimized) {
            $wp.SetWindowVisualState([System.Windows.Automation.WindowVisualState]::Normal)
            Start-Sleep -Milliseconds 500
        }
    } catch { }
}

function Get-ViewportRect {
    param($Root)
    try {
        $r = $Root.Current.BoundingRectangle
        if ([double]::IsNaN($r.Width) -or [double]::IsNaN($r.Height) -or
            [double]::IsInfinity($r.Width) -or [double]::IsInfinity($r.Height)) {
            return [System.Windows.Rect]::Empty
        }
        return $r
    } catch {
        return [System.Windows.Rect]::Empty
    }
}

function Get-UiName {
    param($Element)
    try {
        $name = $Element.Current.Name
        if ($null -eq $name) { return '' }
        return ([string]$name).Trim()
    } catch {
        return ''
    }
}

function Get-ControlTypeName {
    param($Element)
    try {
        return (([string]$Element.Current.ControlType.ProgrammaticName) -replace '^ControlType\.', '')
    } catch {
        return ''
    }
}

function Test-ElementVisible {
    param($Element, [System.Windows.Rect]$ClipRect)
    try {
        if ($ClipRect.Width -le 0 -or $ClipRect.Height -le 0) { return $false }
        if ($Element.Current.IsOffscreen) { return $false }
        $b = $Element.Current.BoundingRectangle
        if ([double]::IsNaN($b.X) -or [double]::IsNaN($b.Y) -or
            [double]::IsNaN($b.Width) -or [double]::IsNaN($b.Height) -or
            [double]::IsInfinity($b.Width) -or [double]::IsInfinity($b.Height)) { return $false }
        if ($b.Width -le 1 -or $b.Height -le 1) { return $false }
        $right = $b.X + $b.Width
        $bottom = $b.Y + $b.Height
        if ($right -le $ClipRect.X -or $bottom -le $ClipRect.Y -or
            $b.X -ge ($ClipRect.X + $ClipRect.Width) -or $b.Y -ge ($ClipRect.Y + $ClipRect.Height)) { return $false }
        return $true
    } catch {
        return $false
    }
}

function Test-ElementEnabled {
    param($Element)
    try { return [bool]$Element.Current.IsEnabled } catch { return $false }
}

function Get-VisibleDescendants {
    param($Root, [System.Windows.Rect]$ClipRect)
    $list = New-Object System.Collections.ArrayList
    if (-not $Root -or $ClipRect.Width -le 0 -or $ClipRect.Height -le 0) { return $list.ToArray() }
    try {
        $condition = [System.Windows.Automation.Condition]::TrueCondition
        $found = $Root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $condition)
        foreach ($e in $found) {
            if (Test-ElementVisible -Element $e -ClipRect $ClipRect) { [void]$list.Add($e) }
        }
    } catch { }
    return $list.ToArray()
}

function Find-AllByType {
    param($Root, $ControlType)
    $list = New-Object System.Collections.ArrayList
    if (-not $Root) { return $list.ToArray() }
    try {
        $condition = New-Object System.Windows.Automation.PropertyCondition(
            [System.Windows.Automation.AutomationElement]::ControlTypeProperty, $ControlType)
        $found = $Root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $condition)
        foreach ($e in $found) { [void]$list.Add($e) }
    } catch { }
    return $list.ToArray()
}

function Get-VisibleByName {
    param(
        $Root,
        [string[]]$Names,
        [string[]]$AllowedTypes = $null,
        [System.Windows.Rect]$ClipRect
    )
    $list = New-Object System.Collections.ArrayList
    $all = @(Get-VisibleDescendants -Root $Root -ClipRect $ClipRect)
    foreach ($e in $all) {
        $n = Get-UiName $e
        if (-not ($Names -contains $n)) { continue }
        if ($AllowedTypes) {
            $t = Get-ControlTypeName $e
            if (-not ($AllowedTypes -contains $t)) { continue }
        }
        [void]$list.Add($e)
    }
    return $list.ToArray()
}

function Get-VisibleByType {
    param($Root, $ControlType, [System.Windows.Rect]$ClipRect)
    $list = New-Object System.Collections.ArrayList
    $all = @(Get-VisibleDescendants -Root $Root -ClipRect $ClipRect)
    $want = (([string]$ControlType.ProgrammaticName) -replace '^ControlType\.', '')
    foreach ($e in $all) {
        if ((Get-ControlTypeName $e) -eq $want) { [void]$list.Add($e) }
    }
    return $list.ToArray()
}

function Get-VisibleInputElements {
    param($Root, [System.Windows.Rect]$ClipRect)
    $list = New-Object System.Collections.ArrayList
    $all = @(Get-VisibleDescendants -Root $Root -ClipRect $ClipRect)
    foreach ($e in $all) {
        $t = Get-ControlTypeName $e
        if ($t -eq 'Edit' -or $t -eq 'Spinner') { [void]$list.Add($e) }
    }
    return $list.ToArray()
}

function Get-InputHint {
    param($Element)
    $parts = @()
    try { if ($Element.Current.Name) { $parts += [string]$Element.Current.Name } } catch { }
    try { if ($Element.Current.HelpText) { $parts += [string]$Element.Current.HelpText } } catch { }
    try { if ($Element.Current.AutomationId) { $parts += [string]$Element.Current.AutomationId } } catch { }
    return (($parts -join ' ').Trim())
}

function Invoke-UiElement {
    param($Element, [string]$Description)
    try {
        $pattern = $Element.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern)
        $pattern.Invoke()
    } catch {
        throw "触发${Description}失败：$($_.Exception.Message)"
    }
}

function Get-Address {
    param($Root)
    try {
        $edits = @(Find-AllByType -Root $Root -ControlType ([System.Windows.Automation.ControlType]::Edit))
        foreach ($e in $edits) {
            try {
                $name = Get-UiName $e
                $aid = ''
                try { $aid = [string]$e.Current.AutomationId } catch { }
                if ($aid -eq 'addressEditBox' -or $aid -eq 'omnibox' -or
                    $name -match '地址和搜索栏|地址与搜索栏|地址栏|搜索或输入网址|Address and search bar|Address bar|Search or type URL') {
                    $vp = $e.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern)
                    return [string]$vp.Current.Value
                }
            } catch { }
        }
    } catch { }
    return ''
}

function Test-OnEvalListPage {
    param($Root)
    if (-not $Root) { return $false }
    $url = Get-Address $Root
    if ($url) { return ([bool]($url -match '/index/eva/shu_list')) }
    # 地址栏名称随浏览器语言变化；读不到地址时，用列表页特征兜底。
    $clip = Get-ViewportRect $Root
    if ($clip.Width -le 0) { return $false }
    $items = @(Get-VisibleByName -Root $Root -Names @('未评价', '已评价') -AllowedTypes @('Hyperlink', 'Button') -ClipRect $clip)
    return ($items.Count -gt 0)
}

function Wait-ForListPage {
    while ($true) {
        $root = Get-BrowserRoot
        if ($root -and (Test-OnEvalListPage $root)) { return $root }
        Write-Host ''
        Write-Host '  请在浏览器中完成第二步：' -ForegroundColor Yellow
        Write-Host '    学生 → 选择所在城市和学校 → 先填学号、再填姓名 → 开始评价' -ForegroundColor Yellow
        Write-Host '    教师 → 选择所在城市和学校 → 填姓名和手机号 → 开始评价' -ForegroundColor Yellow
        Write-Host '  看到教材评价列表后，回到本窗口按回车继续...' -ForegroundColor Yellow
        Write-Host ''
        [void](Read-Host)
    }
}

function Get-PageSignature {
    param($Root, [System.Windows.Rect]$ClipRect)
    try {
        $visible = @(Get-VisibleDescendants -Root $Root -ClipRect $ClipRect)
        $parts = New-Object System.Collections.ArrayList
        $wanted = @('Text', 'Hyperlink', 'Button', 'RadioButton', 'CheckBox', 'Edit', 'ListItem', 'DataItem', 'TabItem', 'MenuItem')
        foreach ($e in $visible) {
            $t = Get-ControlTypeName $e
            if (-not ($wanted -contains $t)) { continue }
            $n = Get-UiName $e
            if ($n) { [void]$parts.Add("$t`:$n") }
        }
        $joined = ($parts -join "`n")
        $sha = [System.Security.Cryptography.SHA256]::Create()
        try {
            $bytes = [System.Text.Encoding]::UTF8.GetBytes($joined)
            return [System.BitConverter]::ToString($sha.ComputeHash($bytes))
        } finally {
            $sha.Dispose()
        }
    } catch {
        return ''
    }
}

function Get-BookInfo {
    param($Root)
    $info = [pscustomobject]@{ Title = ''; Isbn = '' }
    try {
        $clip = Get-ViewportRect $Root
        $texts = @(Get-VisibleByType -Root $Root -ControlType ([System.Windows.Automation.ControlType]::Text) -ClipRect $clip)
        foreach ($t in $texts) {
            $n = Get-UiName $t
            if (-not $n) { continue }
            if (-not $info.Isbn -and $n -match '书\s*号\s*[:：]\s*([0-9Xx][0-9Xx\-\s]*)') {
                $cand = ConvertTo-IsbnKey $Matches[1]
                if ($cand.Length -ge 8) { $info.Isbn = $cand }
            }
            if (-not $info.Title -and $n -match '书\s*名\s*[:：]\s*(.+?)\s*$') {
                $title = $Matches[1].Trim()
                if ($title) { $info.Title = $title }
            }
        }
    } catch { }
    return $info
}

function Export-UiSnapshot {
    param($Root, [string]$Label)
    if (-not $Root) { return '' }
    try {
        $clip = Get-ViewportRect $Root
        $condition = [System.Windows.Automation.Condition]::TrueCondition
        $all = $Root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $condition)
        $lines = New-Object System.Collections.ArrayList
        [void]$lines.Add("# UI snapshot [$Label] $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
        [void]$lines.Add("# role=$Role dryRun=$DryRun window=$($clip.X),$($clip.Y),$($clip.Width),$($clip.Height)")
        $i = 0
        foreach ($e in $all) {
            $i++
            if ($i -gt 6000) { [void]$lines.Add('... truncated at 6000 elements'); break }
            try {
                $c = $e.Current
                $r = $c.BoundingRectangle
                $name = ([string]$c.Name) -replace '\r?\n', ' / '
                if ($name.Length -gt 180) { $name = $name.Substring(0, 180) + '...' }
                $t = (([string]$c.ControlType.ProgrammaticName) -replace '^ControlType\.', '')
                $extra = ''
                if ($t -eq 'RadioButton') {
                    try {
                        $sp = $e.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern)
                        $extra = ' Selected=' + $sp.Current.IsSelected
                    } catch { }
                }
                $line = "{0,4} {1,-12} Name='{2}' Id='{3}' Class='{4}' Enabled={5} Offscreen={6} Rect={7},{8},{9},{10}{11}" -f `
                    $i, $t, $name, $c.AutomationId, $c.ClassName, $c.IsEnabled, $c.IsOffscreen, [int]$r.X, [int]$r.Y, [int]$r.Width, [int]$r.Height, $extra
                [void]$lines.Add($line)
            } catch {
                [void]$lines.Add("$i <stale element>")
            }
        }
        $fileName = "ui_{0}_{1}.txt" -f $Label, (Get-Date -Format 'yyyyMMdd_HHmmss')
        $path = Join-Path $script:LogDir $fileName
        $lines | Set-Content -LiteralPath $path -Encoding UTF8
        if (Test-Path -LiteralPath $path) { return $path }
    } catch { }
    return ''
}

# ---------- 页面滚动 ----------
function Get-VerticalScroller {
    param($Root)
    if (-not $Root) { return $null }
    $clip = Get-ViewportRect $Root
    if ($clip.Width -le 0 -or $clip.Height -le 0) { return $null }
    $candidates = New-Object System.Collections.ArrayList

    try {
        $cond = New-Object System.Windows.Automation.PropertyCondition(
            [System.Windows.Automation.AutomationElement]::IsScrollPatternAvailableProperty, $true)
        $found = $Root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $cond)
        foreach ($e in $found) {
            try {
                $p = $e.GetCurrentPattern([System.Windows.Automation.ScrollPattern]::Pattern)
                if (-not $p.Current.VerticallyScrollable) { continue }
                $r = $e.Current.BoundingRectangle
                if ($r.Width -le 0 -or $r.Height -le 0) { continue }
                if (($r.X + $r.Width) -le $clip.X -or ($r.Y + $r.Height) -le $clip.Y -or
                    $r.X -ge ($clip.X + $clip.Width) -or $r.Y -ge ($clip.Y + $clip.Height)) { continue }
                $area = [double]$r.Width * [double]$r.Height
                [void]$candidates.Add([pscustomobject]@{ Element = $e; Pattern = $p; Area = $area; Rect = $r })
            } catch { }
        }
    } catch { }

    if ($candidates.Count -eq 0) {
        # 少数 Chromium 版本把滚动模式挂在窗口根元素上；仅在页面内没找到滚动容器时使用。
        try {
            $rp = $Root.GetCurrentPattern([System.Windows.Automation.ScrollPattern]::Pattern)
            if ($rp.Current.VerticallyScrollable) {
                return [pscustomobject]@{ Element = $Root; Pattern = $rp; Area = ([double]$clip.Width * [double]$clip.Height); Rect = $clip }
            }
        } catch { }
        return $null
    }
    return (@($candidates | Sort-Object -Property Area -Descending)[0])
}

function Initialize-NativeWheel {
    if (-not ('EvalAutoNativeWheel' -as [type])) {
        $code = @'
using System;
using System.Runtime.InteropServices;
public static class EvalAutoNativeWheel {
    [StructLayout(LayoutKind.Sequential)]
    public struct POINT { public int X; public int Y; }
    [DllImport("user32.dll")] public static extern bool GetCursorPos(out POINT lpPoint);
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int X, int Y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint dwFlags, int dx, int dy, int dwData, UIntPtr dwExtraInfo);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
}
'@
        Add-Type -TypeDefinition $code -Language CSharp | Out-Null
    }
}

function Move-PageByWheel {
    param([ValidateSet('Down', 'Up')][string]$Direction)
    $failedResult = [pscustomobject]@{ Moved = $false; AtBottom = $false; Failed = $true; Method = 'Wheel' }
    try {
        Initialize-NativeWheel
        $proc = Get-BrowserProcess
        if (-not $proc) { return $failedResult }
        [void][EvalAutoNativeWheel]::SetForegroundWindow($proc.MainWindowHandle)
        Start-Sleep -Milliseconds 300
        if ([EvalAutoNativeWheel]::GetForegroundWindow() -ne $proc.MainWindowHandle) {
            try {
                $shell = New-Object -ComObject WScript.Shell
                [void]$shell.AppActivate([int]$proc.Id)
            } catch { }
            Start-Sleep -Milliseconds 350
        }
        if ([EvalAutoNativeWheel]::GetForegroundWindow() -ne $proc.MainWindowHandle) {
            Write-Log '无法把浏览器切到前台，鼠标滚轮兜底不可用。' WARN
            return $failedResult
        }
        $root = Get-BrowserRoot
        if (-not $root) { return $failedResult }
        $clip = Get-ViewportRect $root
        $sigBefore = Get-PageSignature -Root $root -ClipRect $clip
        $pt = New-Object 'EvalAutoNativeWheel+POINT'
        [void][EvalAutoNativeWheel]::GetCursorPos([ref]$pt)
        $cx = [int]($clip.X + ($clip.Width / 2))
        $cy = [int]($clip.Y + ($clip.Height * 0.65))
        [void][EvalAutoNativeWheel]::SetCursorPos($cx, $cy)
        Start-Sleep -Milliseconds 120
        $delta = -480
        if ($Direction -eq 'Up') { $delta = 480 }
        [void][EvalAutoNativeWheel]::mouse_event(0x0800, 0, 0, $delta, [UIntPtr]::Zero)
        Start-Sleep -Milliseconds 500
        [void][EvalAutoNativeWheel]::SetCursorPos($pt.X, $pt.Y)
        $root2 = Get-BrowserRoot
        if (-not $root2) { return $failedResult }
        $sigAfter = Get-PageSignature -Root $root2 -ClipRect (Get-ViewportRect $root2)
        $moved = ($sigAfter -ne $sigBefore)
        return [pscustomobject]@{ Moved = $moved; AtBottom = (-not $moved); Failed = $false; Method = 'Wheel' }
    } catch {
        Write-Log "鼠标滚轮备用方案失败：$($_.Exception.Message)" WARN
        return $failedResult
    }
}

function Move-PageDown {
    param($Root)
    $failedResult = [pscustomobject]@{ Moved = $false; AtBottom = $false; Failed = $true; Method = 'None' }
    if (-not $Root) { return $failedResult }
    $clip = Get-ViewportRect $Root
    if ($clip.Width -le 0 -or $clip.Height -le 0) { return $failedResult }
    $scroller = Get-VerticalScroller -Root $Root
    if ($null -ne $scroller) {
        try {
            $beforePct = [double]$scroller.Pattern.Current.VerticalScrollPercent
            $sigBefore = Get-PageSignature -Root $Root -ClipRect $clip
            $scroller.Pattern.Scroll(
                [System.Windows.Automation.ScrollAmount]::NoAmount,
                [System.Windows.Automation.ScrollAmount]::LargeIncrement)
            Start-Sleep -Milliseconds 500
            $root2 = Get-BrowserRoot
            if (-not $root2) { return $failedResult }
            $clip2 = Get-ViewportRect $root2
            $sigAfter = Get-PageSignature -Root $root2 -ClipRect $clip2
            if ($sigAfter -ne $sigBefore) {
                return [pscustomobject]@{ Moved = $true; AtBottom = $false; Failed = $false; Method = 'ScrollPattern' }
            }
            $afterPct = -1.0
            $scroller2 = Get-VerticalScroller -Root $root2
            if ($null -ne $scroller2) {
                $afterPct = [double]$scroller2.Pattern.Current.VerticalScrollPercent
                if ($afterPct -gt ($beforePct + 0.05)) {
                    return [pscustomobject]@{ Moved = $true; AtBottom = $false; Failed = $false; Method = 'ScrollPattern' }
                }
            }
            if ($afterPct -ge 0 -and $afterPct -ge 99.5) {
                return [pscustomobject]@{ Moved = $false; AtBottom = $true; Failed = $false; Method = 'ScrollPattern' }
            }
            # ScrollPattern 没有产生任何位移：用滚轮在当前内容区再验证一次，避免选错滚动容器导致漏页。
            return (Move-PageByWheel -Direction 'Down')
        } catch {
            Write-Log "UIA ScrollPattern 滚动失败，尝试鼠标滚轮：$($_.Exception.Message)" WARN
        }
    }
    return (Move-PageByWheel -Direction 'Down')
}

function Reset-PageScroll {
    param($Root)
    if (-not $Root) { return }
    $scroller = Get-VerticalScroller -Root $Root
    if ($null -ne $scroller) {
        try {
            $pct = [double]$scroller.Pattern.Current.VerticalScrollPercent
            if ($pct -ge 0 -and $pct -le 0.5) { return }
            $scroller.Pattern.SetScrollPercent([System.Windows.Automation.ScrollPattern]::NoScroll, 0)
            Start-Sleep -Milliseconds 500
            $root2 = Get-BrowserRoot
            if ($root2) {
                $scroller2 = Get-VerticalScroller -Root $root2
                if ($null -ne $scroller2) {
                    $pct2 = [double]$scroller2.Pattern.Current.VerticalScrollPercent
                    if ($pct2 -ge 0 -and $pct2 -le 0.5) { return }
                }
            }
            Write-Log 'UIA 回到顶部后滚动条未到页首，改用鼠标滚轮回到顶部。' WARN
        } catch {
            Write-Log "UIA ScrollPattern 回到顶部失败，尝试鼠标滚轮：$($_.Exception.Message)" WARN
        }
    }
    # 某些页面不暴露 ScrollPattern；用滚轮向上多次，直到画面不再变化或到达上限。
    for ($i = 0; $i -lt 15; $i++) {
        $res = Move-PageByWheel -Direction 'Up'
        if (-not $res.Moved) { break }
        Start-Sleep -Milliseconds 250
    }
}

# ---------- 评价流程 ----------
function Wait-SubmitButton {
    param([int]$TimeoutMs = 12000)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    while ($sw.ElapsedMilliseconds -lt $TimeoutMs) {
        $root = Get-BrowserRoot
        if ($root) {
            $clip = Get-ViewportRect $root
            $buttons = @(Get-VisibleByName -Root $root -Names $script:SubmitNames -AllowedTypes @('Button', 'Hyperlink') -ClipRect $clip)
            if ($buttons.Count -gt 0) { return $buttons[0] }
        }
        Start-Sleep -Milliseconds 200
    }
    return $null
}

function Wait-SubmitGone {
    param([int]$TimeoutMs = 10000)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    while ($sw.ElapsedMilliseconds -lt $TimeoutMs) {
        $root = Get-BrowserRoot
        if (-not $root) { return $true }
        $clip = Get-ViewportRect $root
        $buttons = @(Get-VisibleByName -Root $root -Names $script:SubmitNames -AllowedTypes @('Button', 'Hyperlink') -ClipRect $clip)
        if ($buttons.Count -eq 0) { return $true }
        Start-Sleep -Milliseconds 200
    }
    return $false
}

function Get-VisibleSuccessDialog {
    param($Root, [System.Windows.Rect]$ClipRect)
    $visible = @(Get-VisibleDescendants -Root $Root -ClipRect $ClipRect)
    $messages = @()
    $buttons = @()
    foreach ($e in $visible) {
        $n = Get-UiName $e
        if (-not $n) { continue }
        if ($n -match $script:SuccessPattern) { $messages += $e; continue }
        if ($script:OkButtonNames -contains $n) {
            $t = Get-ControlTypeName $e
            if ($t -eq 'Button' -or $t -eq 'Hyperlink') { $buttons += $e }
        }
    }
    if ($messages.Count -eq 0 -or $buttons.Count -eq 0) { return $null }
    $msg = $messages[0]
    try {
        $mr = $msg.Current.BoundingRectangle
        $mx = $mr.X + ($mr.Width / 2)
        $my = $mr.Y + ($mr.Height / 2)
        $best = $buttons[0]
        $bestDist = [double]::MaxValue
        foreach ($b in $buttons) {
            try {
                $r = $b.Current.BoundingRectangle
                $dx = ($r.X + ($r.Width / 2)) - $mx
                $dy = ($r.Y + ($r.Height / 2)) - $my
                $dist = ($dx * $dx) + ($dy * $dy)
                if ($dist -lt $bestDist) { $bestDist = $dist; $best = $b }
            } catch { }
        }
        $text = (Get-UiName $msg) -replace '\s+', ' '
        if ($text.Length -gt 80) { $text = $text.Substring(0, 80) }
        return [pscustomobject]@{ Button = $best; Text = $text }
    } catch {
        return $null
    }
}

function Confirm-SuccessDialog {
    param([int]$TimeoutMs = 12000)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    while ($sw.ElapsedMilliseconds -lt $TimeoutMs) {
        $root = Get-BrowserRoot
        if ($root) {
            $clip = Get-ViewportRect $root
            $dialog = Get-VisibleSuccessDialog -Root $root -ClipRect $clip
            if ($dialog) {
                try {
                    Invoke-UiElement -Element $dialog.Button -Description '成功提示的「确定」按钮'
                    return $dialog.Text
                } catch {
                    Write-Log "成功提示的「确定」暂未触发，继续重试：$($_.Exception.Message)" WARN
                }
            }
        }
        Start-Sleep -Milliseconds 180
    }
    return ''
}

function Wait-AfterSuccess {
    param([int]$BeforeUnreviewed, [int]$TimeoutMs = 12000)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $hits = 0
    while ($sw.ElapsedMilliseconds -lt $TimeoutMs) {
        $root = Get-BrowserRoot
        if ($root) {
            $clip = Get-ViewportRect $root
            $clickable = @(Get-VisibleByName -Root $root -Names @('未评价') -AllowedTypes @('Hyperlink', 'Button') -ClipRect $clip)
            $statuses = @(Get-VisibleByName -Root $root -Names @('未评价', '已评价') -ClipRect $clip)
            if ($clickable.Count -lt $BeforeUnreviewed -and $statuses.Count -gt 0) {
                $hits++
                if ($hits -ge 2) { return $clickable.Count }
            } else {
                $hits = 0
            }
        }
        Start-Sleep -Milliseconds 300
    }
    return -1
}

function Select-StudentAnswers {
    param($Root, [string]$Choice)
    $clip = Get-ViewportRect $Root
    $radios = @(Get-VisibleByType -Root $Root -ControlType ([System.Windows.Automation.ControlType]::RadioButton) -ClipRect $clip)
    $labels = @('非常满意', '满意', '不满意')
    $optionIndex = [array]::IndexOf($labels, $Choice)
    if ($optionIndex -lt 0) { throw "未知的学生选项：$Choice" }

    $counts = @{}
    foreach ($label in $labels) { $counts[$label] = 0 }
    $unknownNames = @()
    foreach ($r in $radios) {
        $rawName = Get-UiName $r
        $normName = ($rawName -replace '[\s\u200B\uFEFF]+', '')
        if ($labels -contains $normName) {
            $counts[$normName]++
        } else {
            $unknownNames += ("「$rawName」")
        }
    }
    $parts = @()
    foreach ($label in $labels) { $parts += ("{0}={1}" -f $label, $counts[$label]) }
    $summary = $parts -join '，'

    if ($radios.Count -ne 18) {
        throw "学生评价表识别不符合预期：期望 6 题 × 3 选项共 18 个可见单选框，实际 $($radios.Count) 个（$summary）。请确认当前为学生评价弹窗并已完全加载，并确保浏览器窗口没有被其他弹窗遮挡；可先运行 -DryRun 或 -Diagnose。"
    }

    $nameBased = ($counts['非常满意'] -eq 6 -and $counts['满意'] -eq 6 -and $counts['不满意'] -eq 6 -and $unknownNames.Count -eq 0)
    $recognized = $counts['非常满意'] + $counts['满意'] + $counts['不满意']
    $targets = @()
    $layoutNote = ''

    if ($nameBased) {
        foreach ($r in $radios) {
            $normName = ((Get-UiName $r) -replace '[\s\u200B\uFEFF]+', '')
            if ($normName -eq $Choice) { $targets += $r }
        }
        $layoutNote = '按单选框名称精确匹配'
    } elseif ($recognized -eq 0) {
        # 实际页面里 Chromium 暴露了 18 个 RadioButton，但 Name 全为空/不含选项文字，
        # 这是 v2.0 报「非常满意=0，满意=0，不满意=0」的原因。此时按文档顺序做有几何约束的回退。
        $rectItems = @()
        foreach ($r in $radios) {
            try {
                $b = $r.Current.BoundingRectangle
                $rectItems += [pscustomobject]@{
                    Element = $r
                    X = [double]$b.X
                    Y = [double]$b.Y
                    W = [double]$b.Width
                    H = [double]$b.Height
                }
            } catch { }
        }
        if ($rectItems.Count -ne 18) {
            throw "学生评价表识别失败：18 个单选框里有 $($rectItems.Count - 18) 个无法读取屏幕位置。未提交。"
        }

        # 形状 A：桌面端常见排法——每题一行，三个单选框横向排列。
        # 文档顺序：非常满意、满意、不满意 → 同一行按 X 从左到右。
        $rows = New-Object System.Collections.ArrayList
        foreach ($it in @($rectItems | Sort-Object -Property Y, X)) {
            $hitRow = $null
            foreach ($row in $rows) {
                if ([math]::Abs([double]$row[0].Y - [double]$it.Y) -le 10) { $hitRow = $row; break }
            }
            if ($null -ne $hitRow) {
                [void]$hitRow.Add($it)
            } else {
                $newRow = New-Object System.Collections.ArrayList
                [void]$newRow.Add($it)
                [void]$rows.Add($newRow)
            }
        }

        $rowShapeOk = ($rows.Count -eq 6)
        $rowRecords = @()
        if ($rowShapeOk) {
            foreach ($row in $rows) {
                if ($row.Count -ne 3) { $rowShapeOk = $false; break }
                $sortedRow = @($row | Sort-Object -Property X)
                $meanY = 0.0
                foreach ($cell in $sortedRow) { $meanY += [double]$cell.Y }
                $meanY = $meanY / $sortedRow.Count
                $rowRecords += [pscustomobject]@{ Y = $meanY; Items = $sortedRow }
            }
        }
        if ($rowShapeOk) {
            foreach ($rec in @($rowRecords | Sort-Object -Property Y)) {
                $targets += $rec.Items[$optionIndex].Element
            }
            $layoutNote = '选项无文字名称，按界面布局回退：6 行 × 3 列，每行从左到右对应「非常满意 / 满意 / 不满意」'
        }

        # 形状 B：选项在每题内竖排，或 UIA 树按 DOM 顺序每组三个连续出现。
        # 仅当每个三元组确实按横排从左到右或竖排从上到下严格有序时才接受。
        if ($targets.Count -ne 6) {
            $targets = @()
            $tripleOk = $true
            for ($g = 0; $g -lt 6; $g++) {
                $t0 = $rectItems[(3 * $g)]
                $t1 = $rectItems[(3 * $g) + 1]
                $t2 = $rectItems[(3 * $g) + 2]
                $minX = [math]::Min($t0.X, [math]::Min($t1.X, $t2.X))
                $maxX = [math]::Max($t0.X, [math]::Max($t1.X, $t2.X))
                $minY = [math]::Min($t0.Y, [math]::Min($t1.Y, $t2.Y))
                $maxY = [math]::Max($t0.Y, [math]::Max($t1.Y, $t2.Y))
                $horizontal = (($maxY - $minY) -le 10 -and $t0.X -lt $t1.X -and $t1.X -lt $t2.X)
                $vertical = (($maxX - $minX) -le 10 -and $t0.Y -lt $t1.Y -and $t1.Y -lt $t2.Y)
                if (-not ($horizontal -or $vertical)) { $tripleOk = $false; break }
                $triple = @($t0, $t1, $t2)
                $targets += $triple[$optionIndex].Element
            }
            if ($tripleOk) {
                $layoutNote = '选项无文字名称，按界面布局回退：按页面顺序每 3 个为一题，组内依次对应「非常满意 / 满意 / 不满意」'
            }
        }

        if ($targets.Count -ne 6) {
            $detail = @()
            for ($i = 0; $i -lt $rectItems.Count; $i++) {
                $it = $rectItems[$i]
                $detail += ("#{0} X={1:N0} Y={2:N0} W={3:N0} H={4:N0}" -f ($i + 1), $it.X, $it.Y, $it.W, $it.H)
            }
            Write-Log ("单选框布局明细（页面顺序）：" + ($detail -join ' | ')) WARN
            throw '页面有 18 个可见单选框，但它们的 Name 不包含选项文字，且界面位置也无法安全分成 6 题×3 项。未提交。请把 logs 目录中的 ui_error_*.txt 发给维护者继续适配。'
        }
        Write-Log '当前网站的单选框没有可用的文字名称；已启用按文档顺序的布局回退识别。' WARN
    } else {
        $unknownText = (@($unknownNames | Select-Object -First 6) -join '、')
        if ($unknownNames.Count -gt 6) { $unknownText += ' 等' }
        throw "单选框名称无法唯一对应三个选项：实际 $summary；未识别名称示例：$unknownText。未提交，请用 -Diagnose 检查页面。"
    }

    if ($targets.Count -ne 6) { throw "应识别到 6 个「$Choice」选项，实际 $($targets.Count) 个。未提交。" }

    $targetPositions = @()
    foreach ($t in $targets) {
        try {
            $b = $t.Current.BoundingRectangle
            $targetPositions += ("{0}:{1}" -f [int][math]::Round($b.X + ($b.Width / 2)), [int][math]::Round($b.Y + ($b.Height / 2)))
        } catch {
            throw '读取目标单选框的屏幕位置失败，未提交。'
        }
    }
    Write-Log "学生评价表：18 个单选框、6 组结构校验通过。识别方式：$layoutNote" INFO

    $failed = 0
    foreach ($r in $targets) {
        try {
            $pattern = $r.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern)
            $pattern.Select()
        } catch {
            $failed++
            Write-Log "勾选「$Choice」失败：$($_.Exception.Message)" WARN
        }
    }
    if ($failed -gt 0) { throw "有 $failed 个「$Choice」选项勾选失败，未提交。" }

    Start-Sleep -Milliseconds 300
    $root2 = Get-BrowserRoot
    $radios2 = @(Get-VisibleByType -Root $root2 -ControlType ([System.Windows.Automation.ControlType]::RadioButton) -ClipRect (Get-ViewportRect $root2))
    $selectedPositions = @()
    foreach ($r in $radios2) {
        try {
            $pattern = $r.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern)
            if ($pattern.Current.IsSelected) {
                $b = $r.Current.BoundingRectangle
                $selectedPositions += ("{0}:{1}" -f [int][math]::Round($b.X + ($b.Width / 2)), [int][math]::Round($b.Y + ($b.Height / 2)))
            }
        } catch { }
    }
    if ($selectedPositions.Count -ne 6) {
        throw "回读勾选状态异常：页面应有 6 个单选框被选中，实际 $($selectedPositions.Count) 个。未提交。"
    }
    foreach ($pos in $selectedPositions) {
        if (-not ($targetPositions -contains $pos)) {
            throw "回读勾选状态异常：发现了不属于目标 6 项的已选单选框（屏幕中心 $pos）。未提交。"
        }
    }
    Write-Log "学生评价表：6 题均已选中「$Choice」，回读选中位置与目标完全一致" OK
}

function Get-TeacherScoreFields {
    param($Root, $SubmitElement, [System.Windows.Rect]$ClipRect)
    # 优先从提交按钮向上找最近的可访问性容器，避免把列表页背后的搜索框当成得分框。
    $scope = $SubmitElement
    for ($level = 0; $level -lt 20; $level++) {
        try { $scope = [System.Windows.Automation.TreeWalker]::ControlViewWalker.GetParent($scope) } catch { $scope = $null }
        if (-not $scope) { break }
        $inputs = @(Get-VisibleInputElements -Root $scope -ClipRect $ClipRect)
        if ($inputs.Count -eq 5) { return $inputs }
        if ($inputs.Count -gt 5) {
            $scored = @()
            foreach ($inp in $inputs) {
                if ((Get-InputHint $inp) -match '请填写得分|填写得分|得分|分数') { $scored += $inp }
            }
            if ($scored.Count -eq 5) { return $scored }
        }
    }

    $allInputs = @(Get-VisibleInputElements -Root $Root -ClipRect $ClipRect)
    if ($allInputs.Count -eq 5) { return $allInputs }
    $matched = @()
    foreach ($inp in $allInputs) {
        if ((Get-InputHint $inp) -match '请填写得分|填写得分') { $matched += $inp }
    }
    if ($matched.Count -eq 5) { return $matched }

    $described = @()
    foreach ($inp in $allInputs) {
        $hint = Get-InputHint $inp
        if (-not $hint) { $hint = '(无名称)' }
        $described += ("{0}[{1}]" -f (Get-ControlTypeName $inp), $hint)
    }
    throw "教师评分表识别失败：未能唯一定位 5 个得分输入框。当前窗口可见输入框 $($allInputs.Count) 个：$($described -join ' | ')。请确认是教师账号打开的评分弹窗，并用 -Diagnose 导出 UI 结构。"
}

function Set-TeacherScores {
    param($Root, $SubmitElement, [int[]]$Scores)
    if ($Scores.Count -ne 5) { throw '内部错误：教师分数必须有 5 项。' }
    $clip = Get-ViewportRect $Root
    $fields = @(Get-TeacherScoreFields -Root $Root -SubmitElement $SubmitElement -ClipRect $clip)
    if ($fields.Count -ne 5) { throw "应有 5 个得分输入框，实际 $($fields.Count) 个。" }

    for ($i = 0; $i -lt 5; $i++) {
        $label = $script:ScoreCategories[$i].Name
        $value = [string]$Scores[$i]
        try {
            $vp = $fields[$i].GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern)
            if ($vp.Current.IsReadOnly) { throw '输入框为只读' }
            $vp.SetValue($value)
        } catch {
            throw "填写「$label」得分失败：$($_.Exception.Message)。未提交。"
        }
    }
    Start-Sleep -Milliseconds 250
    for ($i = 0; $i -lt 5; $i++) {
        $label = $script:ScoreCategories[$i].Name
        $value = [string]$Scores[$i]
        try {
            $vp = $fields[$i].GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern)
            $actual = ([string]$vp.Current.Value).Trim()
        } catch {
            throw "回读「$label」得分失败：$($_.Exception.Message)。未提交。"
        }
        if ($actual -ne $value) {
            throw "回读「$label」得分不一致：期望 $value，实际「$actual」。请确认页面是 5 个依次排列的数字得分框；未提交。"
        }
    }
    $parts = @()
    for ($i = 0; $i -lt 5; $i++) {
        $parts += ("{0}={1}/{2}" -f $script:ScoreCategories[$i].Name, $Scores[$i], $script:ScoreCategories[$i].Max)
    }
    Write-Log ("教师评分表：5 个输入框回读一致，得分 → " + ($parts -join '，')) OK
}

function Go-ToFirstPage {
    param([string]$BrowserUrl)
    $root = Get-BrowserRoot
    if (-not $root) { return }
    $clip = Get-ViewportRect $root
    $pageNo = 0
    if ($BrowserUrl -match '[?&]page=(\d+)') { $pageNo = [int]$Matches[1] }
    if ($pageNo -eq 1) {
        Write-Log '地址栏显示已在第 1 页' INFO
        return
    }
    $oneLinks = @(Get-VisibleByName -Root $root -Names @('1') -AllowedTypes @('Hyperlink', 'Button') -ClipRect $clip)
    if ($oneLinks.Count -eq 0) {
        if ($pageNo -gt 1) { Write-Log "地址栏显示在第 $pageNo 页，但页面上找不到可点击的第 1 页链接；从当前页开始处理，之前的页面可能被跳过。" WARN }
        return
    }
    $sig = Get-PageSignature -Root $root -ClipRect $clip
    try {
        Invoke-UiElement -Element $oneLinks[0] -Description '分页链接「1」'
    } catch {
        Write-Log "无法点击分页链接「1」，从当前页开始：$($_.Exception.Message)" WARN
        return
    }
    $changed = $false
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $waitMs = 8000
    if ($pageNo -eq 0) { $waitMs = 2500 }
    while ($sw.ElapsedMilliseconds -lt $waitMs) {
        Start-Sleep -Milliseconds 300
        $r = Get-BrowserRoot
        if (-not $r) { continue }
        $c = Get-ViewportRect $r
        if ((Get-PageSignature -Root $r -ClipRect $c) -ne $sig) { $changed = $true; break }
    }
    if ($changed) {
        Start-Sleep -Milliseconds 700
        Write-Log '已切回第 1 页' INFO
    } elseif ($pageNo -gt 1) {
        Write-Log '点击第 1 页链接后页面未变化；当前页可能不是第 1 页，之前的页面可能被跳过。' WARN
    } else {
        Write-Log '点击「1」后页面未变化，按已在第 1 页处理' INFO
    }
}

function Invoke-EvaluationRun {
    param($FixedScores, $ScoreMap)

    $runStart = Get-Date
    $root = Get-BrowserRoot
    $url = Get-Address $root
    Go-ToFirstPage -BrowserUrl $url

    $totalDone = 0
    $pagesVisited = 0
    $stopReason = ''
    $previewed = $false

    while ($true) {
        if ($pagesVisited -ge $MaxPages) {
            throw "已达到最大页数限制（MaxPages=$MaxPages），页面可能尚未处理完。请确认分页是否正常。"
        }
        $pagesVisited++
        $itemOnPage = 0
        $pageRoot = Get-BrowserRoot
        if ($pageRoot) { Reset-PageScroll -Root $pageRoot }
        Write-Section ("第 {0} 个翻页位置" -f $pagesVisited)

        while ($true) {
            if ($MaxBooks -gt 0 -and $totalDone -ge $MaxBooks) {
                $stopReason = "达到 MaxBooks=$MaxBooks 上限"
                break
            }
            $root = Get-BrowserRoot
            if (-not $root) { throw '浏览器窗口消失或评价页面被关闭。' }
            $clip = Get-ViewportRect $root
            if ($clip.Width -le 0 -or $clip.Height -le 0) { throw '浏览器窗口不可见或处于最小化状态，请恢复窗口后重试。' }
            $links = @(Get-VisibleByName -Root $root -Names @('未评价') -AllowedTypes @('Hyperlink', 'Button') -ClipRect $clip)
            if ($links.Count -eq 0) {
                # 当前视口里的未评价教材已经处理完，但长列表下面还有内容：
                # 向下滚动一屏继续找，直到真正到页面底部才结束本页。
                $scroll = Move-PageDown -Root $root
                if ($scroll.Failed) {
                    throw '当前可见区域已没有「未评价」，但自动滚动页面失败，无法确认下面是否还有教材。为防止漏评后误报完成，已停止。请保持浏览器窗口可见，并可先运行 -MaxBooks 1 / -DryRun 检查日志。'
                }
                if ($scroll.Moved) {
                    Write-Log ("当前可见区域已无「未评价」，向下滚动继续查找（{0}）" -f $scroll.Method) INFO
                    continue
                }
                Write-Log '已到达当前页底部，检查下一页。' INFO
                break
            }

            $before = $links.Count
            $itemOnPage++
            Write-Log ("第 {0} 个翻页位置 · 第 {1} 项 · 打开未评价教材" -f $pagesVisited, $itemOnPage) STEP
            $targetLink = $links[0]
            if (-not (Test-ElementEnabled $targetLink)) { throw '「未评价」链接当前不可用，未继续操作。' }
            Invoke-UiElement -Element $targetLink -Description '「未评价」链接'

            $submit = Wait-SubmitButton -TimeoutMs 12000
            if (-not $submit) {
                throw "点击「未评价」后未找到可见的提交按钮（$($script:SubmitNames -join ' / ')）。弹窗结构可能已变化或加载超时。"
            }
            Start-Sleep -Milliseconds 300
            $root = Get-BrowserRoot
            if (-not $root) { throw '打开评价弹窗后浏览器窗口消失。' }

            $book = Get-BookInfo -Root $root
            $titleText = $book.Title
            if (-not $titleText) { $titleText = '(未识别书名)' }
            $isbnText = $book.Isbn
            if (-not $isbnText) { $isbnText = '(未识别书号)' }
            $bookDesc = "$titleText / $isbnText"
            if ($book.Title -or $book.Isbn) {
                Write-Log "教材：书名=$titleText | 书号=$isbnText" INFO
            } else {
                Write-Log '未能从弹窗读取书名/书号，仅按界面结构继续。' WARN
            }

            if ($Role -eq 'Student') {
                Select-StudentAnswers -Root $root -Choice $Answer
            } else {
                $scores = @()
                if ($null -ne $ScoreMap) {
                    $key = ConvertTo-IsbnKey $book.Isbn
                    if (-not $key) {
                        throw "评分表按书号匹配，但未从弹窗读到书号（教材：$bookDesc）。未提交，请用 -Diagnose 检查弹窗文本。"
                    }
                    if (-not $ScoreMap.ContainsKey($key)) {
                        throw "评分表中没有书号 $key（教材：$bookDesc）的记录。为避免误打分数，本次运行已停止，这一项尚未提交。"
                    }
                    $scores = @($ScoreMap[$key])
                } else {
                    $scores = @($FixedScores)
                }
                Set-TeacherScores -Root $root -SubmitElement $submit -Scores ([int[]]$scores)
            }

            if ($DryRun) {
                Write-Log "预演模式：已识别并填入/勾选，但不会点击提交。教材=$bookDesc" WARN
                $stopReason = '预演模式完成（未提交）'
                $previewed = $true
                break 2
            }

            $submit = Wait-SubmitButton -TimeoutMs 3000
            if (-not $submit) { throw '提交前确认按钮消失，未提交。' }
            if (-not (Test-ElementEnabled $submit)) { throw '提交按钮当前不可用（可能仍有必填项未满足），未提交。' }
            Invoke-UiElement -Element $submit -Description '提交评价按钮'

            $successText = Confirm-SuccessDialog -TimeoutMs 12000
            if (-not $successText) {
                throw "点击提交后未识别到包含「评价成功/提交成功」的提示框及其确定按钮；本次未记为成功。教材：$bookDesc。"
            }
            if (-not (Wait-SubmitGone -TimeoutMs 10000)) {
                throw "已点击成功提示的确定按钮，但评价弹窗在 10 秒内仍未关闭。教材：$bookDesc。"
            }

            $remaining = Wait-AfterSuccess -BeforeUnreviewed $before -TimeoutMs 12000
            if ($remaining -lt 0) {
                throw "已出现成功提示，但列表中可点击的「未评价」数量没有减少（提交前 $before 个）。为防止重复提交已停止；请在浏览器确认该项是否已变为「已评价」，刷新后再运行。教材：$bookDesc。"
            }
            $totalDone++
            Write-Log "提交成功：$bookDesc（提示：$successText；本页剩余未评价 $remaining 个）" OK
        }

        # 预演若在本页没有找到未评价项，可以继续翻页找第一条；预演完成或达到上限时 $stopReason 才非空。
        if ($stopReason) { break }

        $root = Get-BrowserRoot
        if (-not $root) { break }
        $clip = Get-ViewportRect $root
        $next = $null
        foreach ($nm in $script:NextNames) {
            $candidates = @(Get-VisibleByName -Root $root -Names @($nm) -AllowedTypes @('Hyperlink', 'Button') -ClipRect $clip)
            foreach ($cand in $candidates) {
                if (Test-ElementEnabled $cand) { $next = $cand; break }
            }
            if ($next) { break }
        }
        if (-not $next) { break }

        $sigBefore = Get-PageSignature -Root $root -ClipRect $clip
        Write-Log '翻到下一页...' STEP
        try {
            Invoke-UiElement -Element $next -Description '「下一页」按钮'
        } catch {
            Write-Log "下一页按钮触发失败，按已到末页处理：$($_.Exception.Message)" WARN
            break
        }
        $changed = $false
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        while ($sw.ElapsedMilliseconds -lt 15000) {
            Start-Sleep -Milliseconds 300
            $r = Get-BrowserRoot
            if (-not $r) { continue }
            $c = Get-ViewportRect $r
            if ((Get-PageSignature -Root $r -ClipRect $c) -ne $sigBefore) { $changed = $true; break }
        }
        if (-not $changed) {
            Write-Log '点击下一页后页面在 15 秒内没有变化，按已到最后一页处理' WARN
            break
        }
        Start-Sleep -Milliseconds 700
        Write-Log '已翻到下一页' INFO
    }

    if ($stopReason) { Write-Log "提前结束：$stopReason" WARN }
    return [pscustomobject]@{
        Pages      = $pagesVisited
        Submits    = $totalDone
        Elapsed    = ((Get-Date) - $runStart)
        StopReason = $stopReason
        Previewed  = $previewed
    }
}

# ---------- 参数与分数输入 ----------
function ConvertTo-IsbnKey {
    param([string]$Text)
    if (-not $Text) { return '' }
    return (($Text -replace '[^0-9Xx]', '').ToUpperInvariant())
}

function ConvertTo-ValidatedScores {
    param([string[]]$Values, [string]$Context = '教师评分')
    if ($Values.Count -ne 5) {
        throw "$Context 需要 5 个分数，实际 $($Values.Count) 个。顺序：编写理念(0-20)、教学内容(0-40)、体系结构(0-25)、呈现形式(0-15)、附加分(0-10)。"
    }
    $result = @()
    for ($i = 0; $i -lt 5; $i++) {
        $raw = ([string]$Values[$i]).Trim()
        $cat = $script:ScoreCategories[$i]
        if ($raw -notmatch '^\d+$') {
            throw "$Context：「$($cat.Name)」得分必须是非负整数（0-$($cat.Max)），实际为「$raw」。"
        }
        $n = 0
        if (-not [int]::TryParse($raw, [ref]$n)) {
            throw "$Context：「$($cat.Name)」得分无法解析为整数（$raw）。"
        }
        if ($n -lt 0 -or $n -gt $cat.Max) {
            throw "$Context：「$($cat.Name)」得分 $n 超出范围 0-$($cat.Max)。"
        }
        $result += $n
    }
    return $result
}

function ConvertFrom-ScoreText {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) {
        throw '教师分数不能为空。需要 5 个分数，例如：20,40,25,15,0'
    }
    $parts = @($Text -split '[,，;；\s]+' | Where-Object { $_ -ne '' })
    return (ConvertTo-ValidatedScores -Values $parts -Context '教师评分')
}

function Read-InteractiveScores {
    $hints = @()
    foreach ($cat in $script:ScoreCategories) { $hints += ("{0}(0-{1})" -f $cat.Name, $cat.Max) }
    while ($true) {
        Write-Host ''
        Write-Host '  教师模式需要 5 个得分。未指定 -ScoreFile 时，这组分数会统一用于本次处理的所有教材。' -ForegroundColor Yellow
        $line = Read-Host ("  请依次输入：{0}，用逗号分隔" -f ($hints -join '、'))
        try {
            return (ConvertFrom-ScoreText -Text $line)
        } catch {
            Write-Host "  输入有误：$($_.Exception.Message)" -ForegroundColor Red
        }
    }
}

function Read-ScoreTable {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "找不到评分表文件：$Path" }
    $rows = @(Import-Csv -LiteralPath $Path -Encoding UTF8)
    if ($rows.Count -eq 0) { throw "评分表没有数据行：$Path" }
    $columns = @('书号', '编写理念', '教学内容', '体系结构', '呈现形式', '附加分')
    $headers = @($rows[0].PSObject.Properties.Name)
    foreach ($col in $columns) {
        if ($headers -notcontains $col) {
            throw "评分表缺少列「$col」。需要表头：$($columns -join ',')。当前表头：$($headers -join ',')"
        }
    }
    $map = @{}
    for ($r = 0; $r -lt $rows.Count; $r++) {
        $row = $rows[$r]
        $lineNo = $r + 2
        $key = ConvertTo-IsbnKey ([string]$row.PSObject.Properties['书号'].Value)
        if (-not $key) { throw "评分表第 $lineNo 行的书号为空。" }
        if ($map.ContainsKey($key)) { throw "评分表中书号重复：$key（第 $lineNo 行）。" }
        $vals = @()
        for ($i = 1; $i -le 5; $i++) {
            $col = $columns[$i]
            $vals += [string]$row.PSObject.Properties[$col].Value
        }
        $map[$key] = @(ConvertTo-ValidatedScores -Values $vals -Context "评分表第 $lineNo 行（书号 $key）")
    }
    return $map
}

# ---------- 主入口 ----------
$modeText = '学生模式'
$subtitle = "批量处理未评价教材 · 6 项统一选择：$Answer"
if ($Role -eq 'Teacher') {
    $modeText = '教师模式'
    $subtitle = '批量处理未评价教材 · 按评分表填写 5 项得分'
}

$totalStart = Get-Date
$exitCode = 0

try {
    Write-Banner -ModeText $modeText -Subtitle $subtitle
    Write-Host "  日志文件：$($script:LogPath)" -ForegroundColor DarkGray
    Write-Log "启动 $script:ScriptTitle v$script:Version [$modeText]" STEP
    Write-Log "目标地址：$TargetUrl；DryRun=$DryRun；MaxPages=$MaxPages；MaxBooks=$MaxBooks" INFO

    $fixedScores = $null
    $scoreMap = $null

    if ($Role -eq 'Teacher' -and -not $Diagnose) {
        if ($ScoreFile -and $TeacherScores) {
            throw '不能同时指定 -ScoreFile 和 -TeacherScores，请保留其中一种评分来源。'
        }
        if ($ScoreFile) {
            $resolvedScoreFile = $ScoreFile
            if (-not [System.IO.Path]::IsPathRooted($resolvedScoreFile)) {
                $resolvedScoreFile = Join-Path $PSScriptRoot $resolvedScoreFile
            }
            $scoreMap = Read-ScoreTable -Path $resolvedScoreFile
            Write-Log "已加载教师评分表：$resolvedScoreFile（$($scoreMap.Count) 条书号记录，按书号匹配）" INFO
        } elseif ($TeacherScores) {
            $fixedScores = @(ConvertFrom-ScoreText -Text $TeacherScores)
            Write-Log ("未指定评分表：本次全部教材统一使用分数 " + ($fixedScores -join ',')) WARN
        } else {
            $defaultScoreFile = Join-Path $PSScriptRoot 'teacher_scores.csv'
            if (Test-Path -LiteralPath $defaultScoreFile -PathType Leaf) {
                $scoreMap = Read-ScoreTable -Path $defaultScoreFile
                Write-Log "已自动加载教师评分表：$defaultScoreFile（$($scoreMap.Count) 条书号记录，按书号匹配）" INFO
            } else {
                $fixedScores = @(Read-InteractiveScores)
                Write-Log ("未找到 teacher_scores.csv，交互输入分数：本次全部教材统一使用 " + ($fixedScores -join ',')) WARN
            }
        }
    } elseif (-not $Diagnose) {
        Write-Log "学生模式：每题选择「$Answer」；综合评价在文档中是单选题，一并按该选项处理。" INFO
    }

    $root = Get-BrowserRoot
    if (-not $root) { Open-EvaluationBrowser }
    $root = Get-BrowserRoot
    if (-not $root) { throw '没有找到教材评价浏览器窗口。请用 Edge 或 Chrome 打开教材评价页面后重试。' }
    Expand-BrowserWindow -Root $root
    $root = Wait-ForListPage
    Write-Log '已进入教材评价列表' OK

    if ($Diagnose) {
        $snapshot = Export-UiSnapshot -Root $root -Label 'diagnose'
        if (-not $snapshot) { throw '生成 UI 诊断快照失败。' }
        Write-Host ''
        Write-Host "  UI 诊断快照已保存：$snapshot" -ForegroundColor Cyan
        Write-Log "UI 诊断快照：$snapshot" OK
    } else {
        $summary = Invoke-EvaluationRun -FixedScores $fixedScores -ScoreMap $scoreMap
        if ($DryRun) {
            if ($summary.Previewed) {
                Write-Log '预演完成：已打开首条教材并填入/勾选，未点击提交。' INFO
            } else {
                Write-Log '预演完成：列表中没有可处理的「未评价」教材，未打开任何评价弹窗。' INFO
            }
        } else {
            Write-Log "本次运行完成：$($summary.Pages) 个翻页位置，提交 $($summary.Submits) 项" OK
        }
        Show-Summary -Pages $summary.Pages -Submits $summary.Submits -Elapsed ((Get-Date) - $totalStart) -StopReason $summary.StopReason -IsDryRun ([bool]$DryRun)
    }
} catch {
    $exitCode = 1
    $message = $_.Exception.Message
    $elapsed = (Get-Date) - $totalStart
    Write-Host ''
    Write-Host '  ============================================================' -ForegroundColor DarkRed
    Write-Host '                    处 理 中 止' -ForegroundColor Red
    Write-Host '  ============================================================' -ForegroundColor DarkRed
    Write-Host ("    原因 : {0}" -f $message) -ForegroundColor Red
    Write-Host ("    用时 : {0:hh\:mm\:ss}" -f $elapsed) -ForegroundColor Gray
    Write-Host ("    日志 : {0}" -f $script:LogPath) -ForegroundColor DarkGray
    Write-Host '  ============================================================' -ForegroundColor DarkRed
    Write-Host ''
    Write-Log "运行失败：$message" ERROR
    try {
        $errRoot = Get-BrowserRoot
        if ($errRoot) {
            $snap = Export-UiSnapshot -Root $errRoot -Label 'error'
            if ($snap) { Write-Log "失败时 UI 快照：$snap" INFO }
        }
    } catch { }
}

exit $exitCode
