param([switch]$NoPause)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes

$Version = '1.0'
$ScriptName = '教材评价自动评价'
$TargetUrl = 'https://www.jslyjc.net/index/eva/shu_list'
$StartTime = Get-Date

# ---------- 日志 ----------
$LogDir = Join-Path $PSScriptRoot 'logs'
if (-not (Test-Path -LiteralPath $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }
$LogPath = Join-Path $LogDir ("eval_{0}.log" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))

function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $ts = Get-Date -Format 'HH:mm:ss'
    $line = "[$ts][$Level] $Message"
    Add-Content -LiteralPath $LogPath -Value $line -Encoding UTF8
    switch ($Level) {
        'OK'    { Write-Host "  [OK]   $Message" -ForegroundColor Green }
        'WARN'  { Write-Host "  [WARN] $Message" -ForegroundColor Yellow }
        'ERROR' { Write-Host "  [ERR]  $Message" -ForegroundColor Red }
        'STEP'  { Write-Host "  [>>]   $Message" -ForegroundColor Cyan }
        default { Write-Host "  [i]    $Message" -ForegroundColor Gray }
    }
}

function Show-Banner {
    try { $Host.UI.RawUI.WindowTitle = "$ScriptName v$Version" } catch { }
    Clear-Host
    Write-Host ''
    Write-Host '  ============================================================' -ForegroundColor DarkCyan
    Write-Host "               $ScriptName  v$Version" -ForegroundColor Cyan
    Write-Host '             全页未评价教材 · 全项非常满意 · 自动提交' -ForegroundColor DarkGray
    Write-Host '  ============================================================' -ForegroundColor DarkCyan
    Write-Host ''
    Write-Host '  运行步骤' -ForegroundColor Yellow
    Write-Host '    1. 确认已登录教材评价网站' -ForegroundColor Gray
    Write-Host '    2. 脚本自动翻页并处理所有“未评价”教材' -ForegroundColor Gray
    Write-Host '    3. 每项 6 个评价项目全部选择“非常满意”并提交' -ForegroundColor Gray
    Write-Host '    4. 日志自动保存到 logs 目录' -ForegroundColor Gray
    Write-Host ''
}

function Write-Section([string]$Text) {
    Write-Host ''
    Write-Host "  ------------------------------------------------------------" -ForegroundColor DarkCyan
    Write-Host "   $Text" -ForegroundColor Cyan
    Write-Host "  ------------------------------------------------------------" -ForegroundColor DarkCyan
}

function Write-Summary([int]$Pages, [int]$Items, [TimeSpan]$Elapsed) {
    Write-Host ''
    Write-Host '  ============================================================' -ForegroundColor DarkGreen
    Write-Host '                    处 理 完 成' -ForegroundColor Green
    Write-Host '  ============================================================' -ForegroundColor DarkGreen
    Write-Host ("    处理页数 : {0}" -f $Pages) -ForegroundColor Gray
    Write-Host ("    提交项目 : {0}" -f $Items) -ForegroundColor Gray
    Write-Host ("    运行用时 : {0:hh\:mm\:ss}" -f $Elapsed) -ForegroundColor Gray
    Write-Host ("    日志文件 : {0}" -f $LogPath) -ForegroundColor DarkGray
    Write-Host '  ============================================================' -ForegroundColor DarkGreen
    Write-Host ''
}

# ---------- 浏览器元素 ----------
function Get-BrowserProcess {
    $procs = Get-Process msedge,chrome -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 -and $_.MainWindowTitle }
    $hit = $procs | Where-Object { $_.MainWindowTitle -match '教材评价' } | Select-Object -First 1
    if ($hit) { return $hit }
    return $procs | Sort-Object StartTime -Descending | Select-Object -First 1
}

function Get-EdgeRoot {
    $p = Get-Process msedge,chrome -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 -and $_.MainWindowTitle -match '教材评价' } | Select-Object -First 1
    if (-not $p) {
        $p = Get-Process msedge,chrome -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 -and $_.MainWindowTitle } | Sort-Object StartTime -Descending | Select-Object -First 1
    }
    if (-not $p) { return $null }
    return [System.Windows.Automation.AutomationElement]::FromHandle($p.MainWindowHandle)
}

function Find-ByName($root, $name, $type) {
    if (-not $root) { return $null }
    $c1 = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $name)
    $els = $root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $c1)
    foreach ($e in $els) {
        if (-not $type -or $e.Current.ControlType -eq $type) { return $e }
    }
    return $null
}

function Find-VisibleLink($root, $name) {
    $e = Find-ByName $root $name ([System.Windows.Automation.ControlType]::Hyperlink)
    if ($e -and $e.Current.BoundingRectangle.Y -gt 0) { return $e }
    return $null
}

function Find-AllByType($root, $type) {
    if (-not $root) { return @() }
    $c = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, $type)
    return $root.FindAll([System.Windows.Automation.TreeScope]::Descendants, $c)
}

function Invoke-Element($el) { $el.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke() }

function Get-Address($root) {
    $e = Find-ByName $root '地址和搜索栏' ([System.Windows.Automation.ControlType]::Edit)
    if (-not $e) { return '' }
    try { return $e.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value } catch { return '' }
}

function Get-PageNo($root) {
    $u = Get-Address $root
    if ($u -match '[?&]page=(\d+)') { return [int]$Matches[1] }
    return 1
}

function Wait-List($root) {
    for ($i = 0; $i -lt 40; $i++) {
        if ((Get-Address $root) -match '/index/eva/shu_list') { return $true }
        Start-Sleep -Milliseconds 250
        $root = Get-EdgeRoot
    }
    return $false
}

function Wait-Modal($root) {
    for ($i = 0; $i -lt 50; $i++) {
        $submit = Find-ByName $root '确认提交评价' ([System.Windows.Automation.ControlType]::Hyperlink)
        if ($submit -and $submit.Current.BoundingRectangle.Y -gt 0) { return $true }
        Start-Sleep -Milliseconds 200
        $root = Get-EdgeRoot
    }
    return $false
}

function Wait-ModalGone($root) {
    for ($i = 0; $i -lt 50; $i++) {
        $submit = Find-ByName $root '确认提交评价' ([System.Windows.Automation.ControlType]::Hyperlink)
        if (-not $submit -or $submit.Current.BoundingRectangle.Y -lt 0) { return $true }
        Start-Sleep -Milliseconds 200
        $root = Get-EdgeRoot
    }
    return $false
}

function Get-ModalBookInfo($root) {
    $parts = @()
    foreach ($t in (Find-AllByType $root ([System.Windows.Automation.ControlType]::Text))) {
        $b = $t.Current.BoundingRectangle
        if ($b.Y -lt 0 -or $b.Width -le 0) { continue }
        $n = $t.Current.Name
        if ($n -match '^(书名|书号)：') { $parts += $n }
    }
    if ($parts.Count -eq 0) { return '未知教材' }
    return ($parts -join ' | ')
}

function Select-VerySatisfied($root) {
    $radios = @()
    foreach ($r in (Find-AllByType $root ([System.Windows.Automation.ControlType]::RadioButton))) {
        $b = $r.Current.BoundingRectangle
        if ($b.Y -gt 0 -and $b.Width -gt 0) { $radios += $r }
    }
    $ys = @()
    foreach ($r in $radios) {
        $y = $r.Current.BoundingRectangle.Y
        $near = $false
        foreach ($yy in $ys) { if ([math]::Abs($yy - $y) -lt 10) { $near = $true; break } }
        if (-not $near) { $ys += $y }
    }
    $chosen = 0
    foreach ($y in $ys) {
        $row = @()
        foreach ($r in $radios) { if ([math]::Abs($r.Current.BoundingRectangle.Y - $y) -lt 10) { $row += $r } }
        $first = $row | Sort-Object { $_.Current.BoundingRectangle.X } | Select-Object -First 1
        if ($first) {
            try {
                $first.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
                $chosen++
            } catch {
                Write-Log "选择非常满意失败: $($_.Exception.Message)" WARN
            }
        }
    }
    return $chosen
}

function Click-SuccessOk($root) {
    for ($i = 0; $i -lt 50; $i++) {
        $ok = Find-ByName $root '确定' ([System.Windows.Automation.ControlType]::Button)
        if ($ok -and $ok.Current.BoundingRectangle.Y -gt 0) {
            try { Invoke-Element $ok; return $true } catch { Write-Log "确定点击失败: $($_.Exception.Message)" WARN }
        }
        Start-Sleep -Milliseconds 200
        $root = Get-EdgeRoot
    }
    return $false
}

# ---------- 主流程 ----------
Show-Banner
Write-Host "  日志文件：$LogPath" -ForegroundColor DarkGray
Write-Log "启动 $ScriptName v$Version" STEP
Write-Log "页面地址: $TargetUrl" INFO

try {
    # 1. 准备浏览器
    $browser = Get-BrowserProcess
    if (-not $browser) {
        Write-Host ''
        Write-Host '  正在打开教材评价页面...' -ForegroundColor Yellow
        Start-Process 'msedge.exe' $TargetUrl
        Start-Sleep -Seconds 5
    } else {
        Write-Log "检测到浏览器窗口: $($browser.ProcessName)「$($browser.MainWindowTitle)」" INFO
    }
    $root = Get-EdgeRoot
    if (-not $root) { throw '没有找到浏览器窗口，请先手动打开教材评价页面' }

    # 2. 等待登录
    while ($true) {
        $root = Get-EdgeRoot
        $url = Get-Address $root
        if ($url -match '/index/eva/shu_list') { break }
        Write-Host ''
        Write-Host '  请在浏览器窗口中登录，直到看到教材评价列表。' -ForegroundColor Yellow
        Write-Host '  登录完成后回到本窗口按回车继续...' -ForegroundColor Yellow
        Write-Host ''
        [void](Read-Host)
        Start-Sleep -Seconds 1
    }
    Write-Log "已进入教材评价列表" OK

    # 3. 回到第 1 页
    $root = Get-EdgeRoot
    $p = Get-PageNo $root
    if ($p -ne 1) {
        $one = Find-VisibleLink $root '1'
        if ($one) {
            Invoke-Element $one
            Start-Sleep -Seconds 2
            Write-Log "已切回第 1 页" INFO
        }
    }

    $totalDone = 0
    $page = 1
    $pageCount = 0
    $lastTitle = ''

    while ($true) {
        $pageDone = 0
        Write-Section "第 $page 页"
        while ($true) {
            $root = Get-EdgeRoot
            if (-not $root) { throw '浏览器窗口消失' }
            $link = Find-VisibleLink $root '未评价'
            if (-not $link) { break }

            $pageDone++
            Write-Log "第 $page 页 · 第 $pageDone 项 · 打开未评价" STEP
            Invoke-Element $link
            if (-not (Wait-Modal $root)) { throw "第 $page 页打开评价弹窗超时" }
            Start-Sleep -Milliseconds 400
            $root = Get-EdgeRoot

            $book = Get-ModalBookInfo $root
            Write-Log "教材: $book" INFO
            $lastTitle = $book

            $n = Select-VerySatisfied $root
            if ($n -lt 6) { throw "第 $page 页评价项不足 6 项（实际 $n 项）" }
            Write-Log "已选择非常满意 $n 项" INFO
            Start-Sleep -Milliseconds 250

            $submit = Find-ByName $root '确认提交评价' ([System.Windows.Automation.ControlType]::Hyperlink)
            if (-not $submit -or $submit.Current.BoundingRectangle.Y -lt 0) { throw '找不到确认提交评价按钮' }
            Invoke-Element $submit
            if (-not (Click-SuccessOk $root)) { throw '没有出现“评价成功”的确定按钮' }
            if (-not (Wait-ModalGone $root)) { throw '评价成功后弹窗未关闭' }
            Start-Sleep -Milliseconds 700

            $totalDone++
            Write-Log "第 $page 页 · 第 $pageDone 项 · 提交成功" OK
        }
        $pageCount++
        if ($pageDone -eq 0) {
            Write-Log "第 $page 页无未评价项" INFO
        } else {
            Write-Log "第 $page 页处理完成，本页 $pageDone 项" OK
        }

        $root = Get-EdgeRoot
        $next = Find-VisibleLink $root '»'
        if (-not $next) { break }
        $before = Get-PageNo $root
        Invoke-Element $next
        $changed = $false
        for ($i = 0; $i -lt 40; $i++) {
            Start-Sleep -Milliseconds 300
            $root = Get-EdgeRoot
            $after = Get-PageNo $root
            if ($after -ne $before) { $changed = $true; break }
        }
        if (-not $changed) { break }
        $page = $after
        Write-Log "翻到第 $page 页" INFO
        Start-Sleep -Milliseconds 800
    }

    $elapsed = (Get-Date) - $StartTime
    Write-Log "全部处理完成：$pageCount 页，本次提交 $totalDone 项" OK
    Write-Log "日志已保存: $LogPath" INFO
    Write-Summary $pageCount $totalDone $elapsed
} catch {
    $elapsed = (Get-Date) - $StartTime
    Write-Host ''
    Write-Host '  ============================================================' -ForegroundColor DarkRed
    Write-Host '                    处 理 中 止' -ForegroundColor Red
    Write-Host '  ============================================================' -ForegroundColor DarkRed
    Write-Host ("    原因 : {0}" -f $_.Exception.Message) -ForegroundColor Red
    Write-Host ("    用时 : {0:hh\:mm\:ss}" -f $elapsed) -ForegroundColor Gray
    Write-Host ("    日志 : {0}" -f $LogPath) -ForegroundColor DarkGray
    Write-Host '  ============================================================' -ForegroundColor DarkRed
    Write-Host ''
    Write-Log "运行失败: $($_.Exception.Message)" ERROR
    exit 1
}
