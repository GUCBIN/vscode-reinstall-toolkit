# ============================================================================
#  VSCode 开发环境 重装助手 (setup.ps1)
#  配合《重装系统操作手册.md》使用：备份 -> 恢复 -> 自动改配置 -> 验证
#
#  常用参数：
#    -Mode menu      默认，显示菜单（双击 一键运行.bat 就是这个）
#    -Mode backup    只做备份（重装前）
#    -Mode restore   从备份恢复（重装后）
#    -Mode apply     自动探测软件位置并修改配置、环境变量
#    -Mode verify    只检查不修改
#    -DryRun         配合 apply/restore：只预览要改什么，不真正写入
#    -Yes            全程不询问，自动确认（无人值守）
#    -BackupRoot DIR 备份存放目录（默认脚本目录下 backups）
#    -From DIR       配合 restore：指定备份目录（默认自动找最新的）
#    -UserDir DIR    指定 VSCode 用户数据目录（默认 %APPDATA%\Code\User，测试用）
#    -SkipEnv        只改文件，不动环境变量
# ============================================================================
[CmdletBinding()]
param(
    [ValidateSet('menu', 'backup', 'restore', 'apply', 'verify')]
    [string]$Mode = 'menu',
    [switch]$DryRun,
    [switch]$Yes,
    [string]$BackupRoot = '',
    [string]$From = '',
    [string]$UserDir = '',
    [switch]$SkipEnv
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# 全局状态
# ---------------------------------------------------------------------------
$script:ToolDir = $PSScriptRoot
if (-not $script:ToolDir) { $script:ToolDir = Split-Path -Parent $MyInvocation.MyCommand.Path }

# 自动识别“项目根目录”：
# - 脚本放在重装工具子文件夹里（…\AAVSCODE\重装工具\setup.ps1）→ 项目根 = 上一级（…\AAVSCODE）
# - 脚本直接和项目文件夹放同一级（…\AAVSCODE\setup.ps1，旁边就是 c_project、JAVAcode 等）→ 项目根 = 脚本所在目录本身
$looksLikeRoot = $false
foreach ($name in @('JAVAcode', 'c_project', 'cpp_project', 'VsCodeP', 'html')) {
    if (Test-Path -LiteralPath (Join-Path $script:ToolDir $name)) { $looksLikeRoot = $true; break }
}
if (-not $looksLikeRoot) {
    foreach ($d in (Get-ChildItem -LiteralPath $script:ToolDir -Directory -ErrorAction SilentlyContinue)) {
        if (Test-Path -LiteralPath (Join-Path $d.FullName '.vscode')) { $looksLikeRoot = $true; break }
    }
}
if ($looksLikeRoot) {
    $script:ProjectRoot = $script:ToolDir
} else {
    $script:ProjectRoot = Split-Path -Parent $script:ToolDir
}

if ($UserDir) {
    $script:UserDir = $UserDir
} else {
    $script:UserDir = Join-Path $env:APPDATA 'Code\User'
}
$script:UserSettings = Join-Path $script:UserDir 'settings.json'

if ($BackupRoot) {
    $script:BackupRoot = $BackupRoot
} else {
    $script:BackupRoot = Join-Path $script:ToolDir 'backups'
}

$script:Yes = [bool]$Yes
$script:DryRun = [bool]$DryRun
$script:SkipEnv = [bool]$SkipEnv
$script:EnvChanged = $false
$script:Changed = New-Object System.Collections.ArrayList
$script:Skipped = New-Object System.Collections.ArrayList
$script:Failed = New-Object System.Collections.ArrayList
$script:CheckedPaths = @{}

# ---------------------------------------------------------------------------
# 输出与记录
# ---------------------------------------------------------------------------
function Reset-State {
    $script:Changed.Clear()
    $script:Skipped.Clear()
    $script:Failed.Clear()
    $script:EnvChanged = $false
    $script:CheckedPaths = @{}
}

function Write-Section([string]$t) {
    Write-Host ''
    Write-Host ('=' * 64) -ForegroundColor DarkGray
    Write-Host ("  $t") -ForegroundColor Cyan
    Write-Host ('=' * 64) -ForegroundColor DarkGray
}
function Write-Ok([string]$t) { Write-Host "[OK]   $t" -ForegroundColor Green }
function Write-Skip([string]$t) { Write-Host "[跳过] $t" -ForegroundColor DarkGray }
function Write-Note([string]$t) { Write-Host "[注意] $t" -ForegroundColor Yellow }
function Write-Fail([string]$t) { Write-Host "[失败] $t" -ForegroundColor Red }
function Write-Info([string]$t) { Write-Host "       $t" -ForegroundColor Gray }

function Add-Changed([string]$what) { [void]$script:Changed.Add($what) }
function Add-Skipped([string]$what) { [void]$script:Skipped.Add($what) }
function Add-Failed([string]$what) { [void]$script:Failed.Add($what) }

function Print-Summary {
    Write-Section '执行汇总'
    Write-Host ("  已修改 {0} 项，跳过 {1} 项，需要处理 {2} 项" -f $script:Changed.Count, $script:Skipped.Count, $script:Failed.Count)
    if ($script:Changed.Count -gt 0) {
        Write-Host '  已修改：' -ForegroundColor Green
        foreach ($x in $script:Changed) { Write-Host "    + $x" -ForegroundColor Green }
    }
    if ($script:Failed.Count -gt 0) {
        Write-Host '  需要处理：' -ForegroundColor Red
        foreach ($x in $script:Failed) { Write-Host "    ! $x" -ForegroundColor Red }
        Write-Host ''
        Print-FailureReport
    }
    if ($script:Failed.Count -eq 0 -and $script:Changed.Count -eq 0 -and $script:Skipped.Count -gt 0) {
        Write-Ok '全部项目都已是目标状态，无需改动。'
    }
    elseif ($script:Failed.Count -eq 0 -and $script:Changed.Count -gt 0) {
        Write-Host ''
        Write-Ok '全部需要改的都已改成功，没有遗留问题。'
    }
}

# ---------------------------------------------------------------------------
# 失败项诊断：给每类失败配“原因 + 手动步骤 + 给 AI 的提示词”
# ---------------------------------------------------------------------------
function Get-FailureHint([string]$item) {
    # 返回 @{ Reason=..; Manual=..; AiPrompt=.. }，按关键词归类
    $r = @{ Reason = ''; Manual = ''; AiPrompt = '' }

    if ($item -match '需要管理员|管理员身份|UAC|提权') {
        $r.Reason = '修改系统级变量（KEYTOOL_DIR、系统 PATH）需要管理员权限，当前脚本是普通权限运行。'
        $r.Manual = '右键“一键运行.bat”→ 以管理员身份运行 → 选 3 自动改配置；或按第 4 节手动改。'
        $r.AiPrompt = '我的 VSCode 重装脚本报告“需要管理员权限”才没能改系统环境变量 KEYTOOL_DIR 和系统 PATH，请告诉我以管理员身份重新运行脚本的正确做法，或给出手动修改这两项环境变量的详细步骤。'
    }
    elseif ($item -match '文件不存在') {
        $r.Reason = '某个配置文件找不到了，可能项目文件夹没拷全，或还没打开过 VSCode 生成用户设置。'
        $r.Manual = '确认 D:\AAVSCODE 下的项目文件夹和 .vscode 子文件夹都在；若缺用户 settings.json，先打开一次 VSCode 让它生成，再重跑。'
        $r.AiPrompt = '我的 VSCode 重装脚本提示某个配置文件不存在，具体是：' + $item + '。请告诉我这个文件应该在哪里、为什么可能缺失，以及怎么补齐它。'
    }
    elseif ($item -match '没找到位置|找不到 gcc|找不到.*配置|结构变了') {
        $r.Reason = '目标配置文件里没找到脚本预期的那一项，通常是文件被改过、label/name 变了，或用的是别的模板。'
        $r.Manual = '用文本编辑器打开对应文件，按《重装系统操作手册.md》阶段 5 手动找到那一项并改路径值。'
        $r.AiPrompt = '我的 VSCode 重装脚本在配置文件里没找到要改的项，报告：' + $item + '。请告诉我这个文件正常的结构应该是什么样，怎么定位到需要改路径的那一项。'
    }
    elseif ($item -match '路径不存在') {
        $r.Reason = '配置里指向的路径当前不存在，说明软件没装对位置，或旧路径还没清掉。'
        $r.Manual = '确认 JDK/MinGW 已安装；用 where java / where gcc 查真实位置，把配置里的旧路径改成真实位置。'
        $r.AiPrompt = '我的 VSCode 重装脚本提示某个配置路径不存在：' + $item + '。请告诉我怎么确认 JDK/MinGW 的真实安装位置，并把配置里的路径改对。'
    }
    elseif ($item -match 'PATH 缺少') {
        $r.Reason = '系统或用户 PATH 里缺了某个工具目录，导致命令在终端里找不到。'
        $r.Manual = '打开“编辑系统环境变量”→ 编辑 Path → 新建，加入缺失的目录（脚本已列出），逐层确定，然后完全重开 VSCode 和新 cmd。'
        $r.AiPrompt = '我的 VSCode 重装脚本报告 PATH 里缺少目录：' + $item + '。请告诉我怎么把该目录加进系统 PATH，以及加完要重启哪些程序才生效。'
    }
    elseif ($item -match '命令 ') {
        $r.Reason = '某个命令行工具找不到，通常是它没装，或它的 bin 目录没进 PATH。'
        $r.Manual = '先确认该软件装了没；装了就用 where <命令> 看是否在 PATH 里，不在就把它的 bin 目录加进 PATH。'
        $r.AiPrompt = '我的 VSCode 重装脚本报告找不到命令：' + $item + '。请告诉我这个命令属于哪个软件、怎么装、以及怎么让系统 PATH 识别它。'
    }
    elseif ($item -match 'VSCode 正在运行') {
        $r.Reason = '恢复用户设置前必须先关闭所有 VSCode 窗口，否则 VSCode 退出时会用内存里的旧设置覆盖。'
        $r.Manual = '保存并关闭所有 VSCode 窗口（任务管理器确认没有 Code.exe 残留），再重跑恢复。'
        $r.AiPrompt = '我的 VSCode 重装脚本在恢复时提示 VSCode 正在运行而中止，请告诉我为什么恢复设置前必须关闭 VSCode，以及怎么彻底关闭所有 VSCode 进程。'
    }
    elseif ($item -match 'JAVA_HOME|环境变量\[') {
        $r.Reason = '某个环境变量没设对：要么没设置，要么指向的路径已经不存在。'
        $r.Manual = '打开“编辑系统环境变量”，检查并新建/修改对应的环境变量（脚本里已列出名字和值）；JDK 相关的 JAVA_HOME / JAVA_EXE / KEYTOOL_DIR 要指向 JDK 的真实目录。'
        $r.AiPrompt = '我的 VSCode 重装脚本报告环境变量有问题：' + $item + '。请告诉我这个环境变量应该设成什么值、怎么在 Windows 里设置，以及 JDK 相关变量该指向哪里。'
    }
    elseif ($item -match '读不到') {
        $r.Reason = '某个配置项读不到值，说明它没被配置，或配置项名和脚本预期不一致。'
        $r.Manual = '打开对应的配置文件，确认这一项存在且格式正确（键名、引号、冒号）；缺了就按《重装系统操作手册.md》阶段 5 补上。'
        $r.AiPrompt = '我的 VSCode 重装脚本读不到某个配置项：' + $item + '。请告诉我这一项正确的键名和格式应该是什么，怎么补上。'
    }
    elseif ($item -match '任务|调试配置|配置\b') {
        $r.Reason = '脚本没在配置文件里找到预期的构建任务/调试配置，通常是被改过或用了别的模板。'
        $r.Manual = '用文本编辑器打开对应 tasks.json / launch.json，按《重装系统操作手册.md》阶段 5 找到 gcc 构建任务和调试配置那一项，改里面的路径。'
        $r.AiPrompt = '我的 VSCode 重装脚本在配置文件里没找到预期的构建任务/调试配置：' + $item + '。请告诉我这个文件里 gcc 任务和调试配置正常应该长什么样，怎么定位。'
    }
    elseif ($item -match '处理出错') {
        $r.Reason = '脚本在处理某个配置文件时抛出了异常，可能是文件编码不对、内容损坏，或结构不完整。'
        $r.Manual = '用文本编辑器打开该文件检查是否完整、引号和逗号是否配对；改坏的话把同目录的 .bak 改名覆盖回来，再重跑。'
        $r.AiPrompt = '我的 VSCode 重装脚本在处理配置文件时出错了：' + $item + '。请告诉我这个文件可能的错误（编码、语法、结构）以及怎么修复。'
    }
    elseif ($item -match '备份|恢复') {
        $r.Reason = '备份或恢复过程中出错了，可能是磁盘空间不足、路径被占用，或备份文件不完整。'
        $r.Manual = '检查目标盘空间和读写权限，确认备份文件夹完整（AAVSCODE、CodeUser 都在），再重试。'
        $r.AiPrompt = '我的 VSCode 重装脚本在备份/恢复时出错了：' + $item + '。请告诉我可能的原因和排查步骤。'
    }
    else {
        $r.Reason = '未归类的问题。'
        $r.Manual = '对照《重装系统操作手册.md》阶段 7 排错表处理。'
        $r.AiPrompt = '我的 VSCode 重装脚本报告了这个问题：' + $item + '。请帮我判断原因并给出解决办法。'
    }
    return $r
}

function Print-FailureReport {
    Write-Section '未成功项目的处理建议'
    Write-Host '  下面按“为什么失败 → 怎么自己改 → 怎么让 AI 帮你改”逐条给出。' -ForegroundColor Yellow
    Write-Host ''

    $aiParts = New-Object System.Collections.ArrayList
    $manualParts = New-Object System.Collections.ArrayList
    $seen = @{}
    $idx = 0
    foreach ($item in $script:Failed) {
        $idx++
        $h = Get-FailureHint $item
        Write-Host ("  {0}. {1}" -f $idx, $item) -ForegroundColor Red
        Write-Host ("     原因：{0}" -f $h.Reason) -ForegroundColor Gray
        Write-Host ''
        [void]$manualParts.Add(("    {0}. {1}" -f $idx, $item))
        [void]$manualParts.Add(("       手动处理：{0}" -f $h.Manual))
        if (-not $seen.ContainsKey($h.AiPrompt)) {
            $seen[$h.AiPrompt] = $true
            [void]$aiParts.Add(("- " + $h.AiPrompt))
        }
    }

    Write-Host '  ── 建议 A：让 AI 继续帮你弄 ──' -ForegroundColor Cyan
    Write-Host '  把下面整段复制，发给 AI（WorkBuddy 或任意 AI 助手）即可：' -ForegroundColor DarkGray
    Write-Host ''
    Write-Host '  ─────────────────────────────────────────────────────────────' -ForegroundColor DarkGray
    Write-Host '  我正在用“VSCode 开发环境重装助手”脚本恢复开发环境，执行后有以下几项没成功：' -ForegroundColor White
    foreach ($x in $script:Failed) { Write-Host ("  - " + $x) -ForegroundColor White }
    Write-Host ''
    Write-Host '  请你：' -ForegroundColor White
    foreach ($p in $aiParts) { Write-Host ("  " + $p) -ForegroundColor White }
    Write-Host '  相关文件都在 D:\AAVSCODE 下（项目 .vscode 配置）和 %APPDATA%\Code\User 下（用户设置）。' -ForegroundColor White
    Write-Host '  ─────────────────────────────────────────────────────────────' -ForegroundColor DarkGray
    Write-Host ''

    Write-Host '  ── 建议 B：自己动手改（详细步骤）──' -ForegroundColor Cyan
    foreach ($m in $manualParts) { Write-Host $m }
    Write-Host ''
    Write-Host '  手动改完后，重新双击“一键运行.bat”选 4 验证，全部 [OK] 即成功。' -ForegroundColor DarkGray

    # 写日志文件
    try {
        $logDir = Join-Path $script:ToolDir 'logs'
        if (-not (Test-Path -LiteralPath $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
        $logFile = Join-Path $logDir ('failed_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.txt')
        $lines = New-Object System.Collections.ArrayList
        [void]$lines.Add('VSCode 开发环境重装助手 —— 未成功项目报告')
        [void]$lines.Add('时间：' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))
        [void]$lines.Add('模式：' + $Mode)
        [void]$lines.Add('')
        [void]$lines.Add('【失败的项】')
        foreach ($x in $script:Failed) { [void]$lines.Add('  - ' + $x) }
        [void]$lines.Add('')
        [void]$lines.Add('【逐条处理建议】')
        foreach ($m in $manualParts) { [void]$lines.Add($m) }
        [void]$lines.Add('')
        [void]$lines.Add('【发给 AI 的提示词（整段复制即可）】')
        [void]$lines.Add('我正在用“VSCode 开发环境重装助手”脚本恢复开发环境，执行后有以下几项没成功：')
        foreach ($x in $script:Failed) { [void]$lines.Add('  - ' + $x) }
        [void]$lines.Add('请你：')
        foreach ($p in $aiParts) { [void]$lines.Add($p) }
        [void]$lines.Add('相关文件都在 D:\AAVSCODE 下（项目 .vscode 配置）和 %APPDATA%\Code\User 下（用户设置）。')
        [IO.File]::WriteAllText($logFile, ($lines -join "`r`n") + "`r`n", (New-Object Text.UTF8Encoding($true)))
        Write-Host ''
        Write-Note ('这份报告已保存到日志文件：' + $logFile)
        Write-Note '  把这个文件里的“发给 AI 的提示词”整段发给 AI，或直接照着“手动处理”改。'
    } catch {
        Write-Note '写日志文件失败（不影响上面的提示）：' + $_.Exception.Message
    }
}

function Test-Admin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch { return $false }
}

function Start-Elevated([string]$mode) {
    $argLine = '-NoProfile -ExecutionPolicy Bypass -File "' + $PSCommandPath + '" -Mode ' + $mode
    if ($script:Yes) { $argLine += ' -Yes' }
    if ($script:DryRun) { $argLine += ' -DryRun' }
    if ($script:SkipEnv) { $argLine += ' -SkipEnv' }
    if ($UserDir) { $argLine += ' -UserDir "' + $UserDir + '"' }
    if ($BackupRoot) { $argLine += ' -BackupRoot "' + $BackupRoot + '"' }
    Write-Note '正在请求管理员权限，会弹出“用户账户控制”窗口，请点“是”...'
    try {
        Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList $argLine -Wait
    } catch {
        Write-Fail "提权失败或已取消：$($_.Exception.Message)"
        Add-Failed '以管理员身份重新运行（被取消或失败）'
    }
}

# ---------------------------------------------------------------------------
# JSONC（带注释的 JSON）文本处理：只改值，保留注释和格式
# ---------------------------------------------------------------------------
function ConvertTo-JsoncValue([string]$v) {
    return $v.Replace('\', '\\').Replace('"', '\"')
}

# 读取某个键当前的字符串值（去掉 JSON 转义），找不到返回 $null
function Get-JsoncStringKey([string]$text, [string]$key) {
    $m = [regex]::Match($text, '"' + [regex]::Escape($key) + '"\s*:\s*"((?:[^"\\]|\\.)*)"')
    if ($m.Success) { return ($m.Groups[1].Value -replace '\\\\', '\') }
    return $null
}

# 把某个键的值设为新字符串；键不存在则在末尾 } 前插入
function Set-JsoncStringKey([string]$text, [string]$key, [string]$newValue) {
    $jsonVal = (ConvertTo-JsoncValue $newValue).Replace('$', '$$')
    $rx = New-Object System.Text.RegularExpressions.Regex('("' + [regex]::Escape($key) + '"\s*:\s*)"(?:[^"\\]|\\.)*"')
    if ($rx.IsMatch($text)) {
        return $rx.Replace($text, '${1}"' + $jsonVal + '"', 1)
    }
    $idx = $text.LastIndexOf('}')
    if ($idx -lt 0) { return $null }
    $before = $text.Substring(0, $idx).TrimEnd()
    $sep = ''
    if ($before.Length -gt 0) {
        $lastCh = $before[$before.Length - 1]
        if ($lastCh -ne '{' -and $lastCh -ne ',') { $sep = ',' }
    }
    $nl = "`r`n"
    if ($text -notmatch "`r`n") { $nl = "`n" }
    $insert = $sep + $nl + '    "' + $key + '": "' + $jsonVal + '"' + $nl
    return $before + $insert + $text.Substring($idx)
}

# 在 JSONC 文本中找到包含指定属性值的那个 { ... } 对象块
function Find-JsoncObjectContaining([string]$text, [string]$prop, [string]$value) {
    $pattern = '"' + [regex]::Escape($prop) + '"\s*:\s*"' + [regex]::Escape($value) + '"'
    $m = [regex]::Match($text, $pattern)
    if (-not $m.Success) { return $null }
    $pos = $m.Index

    # 向前找所属对象的 {
    $depth = 0
    $start = -1
    for ($i = $pos - 1; $i -ge 0; $i--) {
        $ch = $text[$i]
        if ($ch -eq '}') { $depth++ }
        elseif ($ch -eq '{') {
            if ($depth -eq 0) { $start = $i; break }
            $depth--
        }
    }
    if ($start -lt 0) { return $null }

    # 向后配平 }
    $depth = 0
    $end = -1
    $inStr = $false
    for ($i = $start; $i -lt $text.Length; $i++) {
        $ch = $text[$i]
        if ($inStr) {
            if ($ch -eq '\') { $i++ }
            elseif ($ch -eq '"') { $inStr = $false }
            continue
        }
        if ($ch -eq '"') { $inStr = $true }
        elseif ($ch -eq '{') { $depth++ }
        elseif ($ch -eq '}') {
            $depth--
            if ($depth -eq 0) { $end = $i; break }
        }
    }
    if ($end -lt 0) { return $null }
    return @{ Start = $start; Length = ($end - $start + 1); Text = $text.Substring($start, $end - $start + 1) }
}

function Get-ObjectStringProp([string]$block, [string]$prop) {
    $m = [regex]::Match($block, '"' + [regex]::Escape($prop) + '"\s*:\s*"((?:[^"\\]|\\.)*)"')
    if ($m.Success) { return ($m.Groups[1].Value -replace '\\\\', '\') }
    return $null
}

# 在“包含 matchProp=matchValue 的对象”里，把 setProp 的值改成 newValue
function Set-ObjectStringProp([string]$text, [string]$matchProp, [string]$matchValue, [string]$setProp, [string]$newValue) {
    $obj = Find-JsoncObjectContaining $text $matchProp $matchValue
    if (-not $obj) { return $null }
    $block = $obj.Text
    $rx = New-Object System.Text.RegularExpressions.Regex('("' + [regex]::Escape($setProp) + '"\s*:\s*)"(?:[^"\\]|\\.)*"')
    if (-not $rx.IsMatch($block)) { return $null }
    $jsonVal = (ConvertTo-JsoncValue $newValue).Replace('$', '$$')
    $newBlock = $rx.Replace($block, '${1}"' + $jsonVal + '"', 1)
    return $text.Substring(0, $obj.Start) + $newBlock + $text.Substring($obj.Start + $obj.Length)
}

# ---------------------------------------------------------------------------
# 文件读写与“只做必要修改”的包装
# ---------------------------------------------------------------------------
function Read-TextFile([string]$path) {
    return [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8)
}

function Write-TextFile([string]$path, [string]$text) {
    # 原来有 BOM 就保留 BOM，没有就不加
    $hasBom = $false
    if (Test-Path -LiteralPath $path) {
        $fs = [IO.File]::OpenRead($path)
        try {
            $buf = New-Object byte[] 3
            $n = $fs.Read($buf, 0, 3)
            if ($n -eq 3 -and $buf[0] -eq 0xEF -and $buf[1] -eq 0xBB -and $buf[2] -eq 0xBF) { $hasBom = $true }
        } finally { $fs.Close() }
    }
    [IO.File]::WriteAllText($path, $text, (New-Object Text.UTF8Encoding($hasBom)))
}

function Show-TextDiff([string]$oldText, [string]$newText) {
    $a = $oldText -split "`r?`n"
    $b = $newText -split "`r?`n"
    $max = [Math]::Max($a.Count, $b.Count)
    for ($i = 0; $i -lt $max; $i++) {
        $x = ''
        $y = ''
        if ($i -lt $a.Count) { $x = $a[$i] }
        if ($i -lt $b.Count) { $y = $b[$i] }
        if ($x -cne $y) {
            if ($x.Trim()) { Write-Host "    - $($x.Trim())" -ForegroundColor DarkRed }
            if ($y.Trim()) { Write-Host "    + $($y.Trim())" -ForegroundColor DarkGreen }
        }
    }
}

# 对文件执行 $transform（入参旧文本，返回新文本；返回 $null 表示没找到要改的位置）
function Update-TextFile([string]$path, [string]$label, [scriptblock]$transform) {
    if (-not (Test-Path -LiteralPath $path)) {
        Write-Note "找不到文件：$label（$path）"
        Add-Failed "$label（文件不存在）"
        return
    }
    $text = Read-TextFile $path
    try {
        $new = & $transform $text
    } catch {
        Write-Fail "$label 处理出错：$($_.Exception.Message)"
        Add-Failed "$label（处理出错）"
        return
    }
    if ($null -eq $new) {
        Write-Fail "$label 没找到要改的位置（文件结构可能变了）"
        Add-Failed "$label（没找到位置）"
        return
    }
    if ($new -ceq $text) {
        Write-Skip "$label 已是目标值"
        Add-Skipped $label
        return
    }
    Write-Host "  $label 需要修改：" -ForegroundColor Yellow
    Show-TextDiff $text $new
    if ($script:DryRun) {
        Write-Host '    [预览] 未真正写入' -ForegroundColor DarkYellow
        return
    }
    if (-not (Test-Path -LiteralPath ($path + '.bak'))) {
        Copy-Item -LiteralPath $path -Destination ($path + '.bak')
        Write-Info "原文件已备份：$($path).bak"
    }
    Write-TextFile $path $new
    Write-Ok "$label 已修改"
    Add-Changed $label
    return
}

# ---------------------------------------------------------------------------
# 软件位置探测
# ---------------------------------------------------------------------------
function Get-SettingValue([string]$key) {
    if (-not (Test-Path -LiteralPath $script:UserSettings)) { return $null }
    try { return (Get-JsoncStringKey (Read-TextFile $script:UserSettings) $key) } catch { return $null }
}

# 返回本机所有可访问的盘符（形如 "C:\"、"D:\"），用于全盘扫描工具位置
function Get-LocalDrives {
    $drives = @()
    foreach ($d in [System.IO.DriveInfo]::GetDrives()) {
        if ($d.IsReady) { $drives += $d.Name }
    }
    return $drives
}

# 对候选路径去重 + 去尾反斜杠 + 过滤空值
function Get-UniqueTrimmed([System.Collections.ArrayList]$list) {
    $res = New-Object System.Collections.ArrayList
    $seen = @{}
    foreach ($p in $list) {
        if (-not $p) { continue }
        $p = $p.Trim().Trim('"').TrimEnd('\')
        if (-not $p) { continue }
        $k = $p.ToLower()
        if ($seen.ContainsKey($k)) { continue }
        $seen[$k] = $true
        [void]$res.Add($p)
    }
    return @($res)
}

function Find-JdkPaths {
    $roots = New-Object System.Collections.ArrayList
    $addRoot = {
        param($r)
        if ($r) {
            $r = $r.Trim().Trim('"').TrimEnd('\')
            if ($r -and (Test-Path -LiteralPath ($r + '\bin\javac.exe'))) { [void]$roots.Add($r) }
        }
    }

    # --- 快路径（秒级）：旧配置 / 环境变量 / 命令 / 固定位置 / 一层两层 / 关键词目录 ---
    & $addRoot (Get-SettingValue 'java.jdt.ls.java.home')
    & $addRoot $env:JAVA_HOME
    $jc = Get-Command 'javac.exe' -ErrorAction SilentlyContinue
    if ($jc) { & $addRoot (Split-Path -Parent (Split-Path -Parent $jc.Source)) }

    foreach ($drv in (Get-LocalDrives)) {
        foreach ($pat in @("$($drv)*\bin\javac.exe", "$($drv)*\*\bin\javac.exe")) {
            Get-ChildItem -Path $pat -File -ErrorAction SilentlyContinue | ForEach-Object {
                & $addRoot (Split-Path -Parent (Split-Path -Parent $_.FullName))
            }
        }
    }
    foreach ($drv in (Get-LocalDrives)) {
        foreach ($kw in @('*jdk*', '*jbr*', '*zulu*', '*temurin*', '*corretto*', '*openjdk*', '*adoptium*', '*graalvm*', '*semeru*')) {
            Get-ChildItem -Path ($drv + $kw) -Directory -ErrorAction SilentlyContinue | ForEach-Object { & $addRoot $_.FullName }
        }
    }

    $res = @(Get-UniqueTrimmed $roots)
    if ($res.Count -gt 0) { return $res }

    # --- 慢路径：三层目录深度扫描（只有快路径没找到才做）---
    Write-Note '未在常见位置找到 JDK，正在深度扫描所有盘符（可能需要几秒）...'
    foreach ($drv in (Get-LocalDrives)) {
        Get-ChildItem -Path "$($drv)*\*\*\bin\javac.exe" -File -ErrorAction SilentlyContinue | ForEach-Object {
            & $addRoot (Split-Path -Parent (Split-Path -Parent $_.FullName))
        }
    }
    return @(Get-UniqueTrimmed $roots)
}

function Find-MingwPaths {
    $roots = New-Object System.Collections.ArrayList
    $addRoot = {
        param($r)
        if ($r) {
            $r = $r.Trim().Trim('"').TrimEnd('\')
            if ($r -and (Test-Path -LiteralPath ($r + '\bin\gcc.exe'))) { [void]$roots.Add($r) }
        }
    }
    # --- 快路径 ---
    foreach ($f in @('D:\MinGW64', 'D:\mingw64', 'D:\MinGW', 'C:\mingw64', 'C:\MinGW', 'C:\msys64\mingw64', 'D:\msys64\mingw64', 'C:\TDM-GCC-64', 'D:\TDM-GCC-64', 'C:\Program Files\mingw64', 'D:\Program Files\mingw64')) {
        & $addRoot $f
    }
    foreach ($entry in ($env:Path -split ';')) {
        if ($entry -and $entry -match '(?i)mingw|msys|tdm-gcc|gcc') {
            & $addRoot (Split-Path -Parent $entry.TrimEnd('\'))
        }
    }
    $gc = Get-Command 'gcc.exe' -ErrorAction SilentlyContinue
    if ($gc) { & $addRoot (Split-Path -Parent (Split-Path -Parent $gc.Source)) }

    foreach ($drv in (Get-LocalDrives)) {
        foreach ($pat in @("$($drv)*\bin\gcc.exe", "$($drv)*\*\bin\gcc.exe")) {
            Get-ChildItem -Path $pat -File -ErrorAction SilentlyContinue | ForEach-Object {
                & $addRoot (Split-Path -Parent (Split-Path -Parent $_.FullName))
            }
        }
    }
    foreach ($drv in (Get-LocalDrives)) {
        foreach ($kw in @('*mingw*', '*msys*', '*tdm*', '*gcc*', '*w64devkit*')) {
            Get-ChildItem -Path ($drv + $kw) -Directory -ErrorAction SilentlyContinue | ForEach-Object { & $addRoot $_.FullName }
        }
    }

    $res = @(Get-UniqueTrimmed $roots)
    if ($res.Count -gt 0) { return $res }

    # --- 慢路径：三层目录深度扫描 ---
    Write-Note '未在常见位置找到 MinGW，正在深度扫描所有盘符（可能需要几秒）...'
    foreach ($drv in (Get-LocalDrives)) {
        Get-ChildItem -Path "$($drv)*\*\*\bin\gcc.exe" -File -ErrorAction SilentlyContinue | ForEach-Object {
            & $addRoot (Split-Path -Parent (Split-Path -Parent $_.FullName))
        }
    }
    return @(Get-UniqueTrimmed $roots)
}

function Choose-Path([string]$title, [string[]]$found) {
    $list = @($found | Where-Object { $_ } | Select-Object -Unique)
    if ($list.Count -eq 0) { return $null }
    if ($list.Count -eq 1) { return $list[0] }
    if ($script:Yes) {
        Write-Host ("  {0} 找到多个，自动选第一个：{1}" -f $title, $list[0]) -ForegroundColor Yellow
        return $list[0]
    }
    Write-Host ("  {0} 找到多个候选：" -f $title) -ForegroundColor Yellow
    for ($i = 0; $i -lt $list.Count; $i++) { Write-Host ("    [{0}] {1}" -f ($i + 1), $list[$i]) }
    while ($true) {
        $ans = Read-Host '    输入编号选择（直接回车 = 第 1 个）'
        if ($ans -eq '') { return $list[0] }
        if ($ans.Trim() -match '^\d+$') {
            $n = [int]$ans.Trim()
            if ($n -ge 1 -and $n -le $list.Count) { return $list[$n - 1] }
        }
        Write-Host '    无效编号，请重新输入' -ForegroundColor Red
    }
}

function Read-ManualPath([string]$name, [string]$mustContain) {
    if ($script:Yes -or $script:DryRun) { return $null }
    $targetFile = Split-Path -Leaf $mustContain   # 如 "javac.exe"
    while ($true) {
        $ans = Read-Host "  没找到 $name。可直接输入路径（留空 = 跳过这一项）"
        if (-not $ans) { return $null }
        $ans = $ans.Trim().Trim('"').TrimEnd('\')
        if (-not $ans) { continue }
        # 情况1：输入的是根目录（如 D:\jdk-25），根目录\bin\javac.exe 存在
        if (Test-Path -LiteralPath ($ans + '\' + $mustContain)) { return $ans }
        # 情况2：输入的是 bin 目录（如 D:\jdk-25\bin），bin\javac.exe 存在
        if (Test-Path -LiteralPath ($ans + '\' + $targetFile)) {
            return (Split-Path -Parent $ans)
        }
        # 情况3：输入的是 javac.exe 完整路径本身
        if ((Split-Path -Leaf $ans) -eq $targetFile -and (Test-Path -LiteralPath $ans)) {
            return (Split-Path -Parent (Split-Path -Parent $ans))
        }
        Write-Host "  在这里找不到 $mustContain。请输“安装根目录”（就是含 bin 文件夹的那一层，例如 D:\jdk-25），或 bin 目录，或 $targetFile 完整路径" -ForegroundColor Red
    }
}

function Show-Found([string]$name, [string]$val) {
    if ($val) { Write-Ok ("{0}：{1}" -f $name, $val) }
    else { Write-Note ("{0}：未找到（相关配置将跳过）" -f $name) }
}

# ---------------------------------------------------------------------------
# 环境变量
# ---------------------------------------------------------------------------
function Set-EnvVar([string]$scope, [string]$name, [string]$value) {
    $cur = [Environment]::GetEnvironmentVariable($name, $scope)
    if ($cur -ceq $value) {
        Write-Skip "环境变量[$scope] $name 已是 $value"
        Add-Skipped "环境变量[$scope] $name"
        return $false
    }
    if ($script:DryRun) {
        Write-Host ("  [预览] 环境变量[{0}] {1}: '{2}'  ->  '{3}'" -f $scope, $name, $cur, $value) -ForegroundColor Yellow
        return $true
    }
    if ($scope -eq 'Machine' -and -not (Test-Admin)) {
        Write-Note "需要管理员权限，未修改系统变量 $name"
        Add-Failed "环境变量[Machine] $name（需要管理员）"
        return $false
    }
    [Environment]::SetEnvironmentVariable($name, $value, $scope)
    Write-Ok "环境变量[$scope] $name = $value"
    Add-Changed "环境变量[$scope] $name"
    $script:EnvChanged = $true
    return $true
}

function Update-PathVar([string]$scope, [string[]]$addDirs) {
    $raw = [Environment]::GetEnvironmentVariable('Path', $scope)
    $entries = New-Object System.Collections.ArrayList
    if ($raw) {
        foreach ($e in ($raw -split ';')) {
            if ($e -and $e.Trim() -ne '') { [void]$entries.Add($e.Trim()) }
        }
    }
    # 去重
    $kept = New-Object System.Collections.ArrayList
    $seen = @{}
    $removedDup = @()
    foreach ($e in $entries) {
        $k = $e.TrimEnd('\').ToLower()
        if ($seen.ContainsKey($k)) { $removedDup += $e; continue }
        $seen[$k] = $true
        [void]$kept.Add($e)
    }
    # 清理已不存在的旧开发工具路径（只动明显是开发工具且不含 % 变量的条目）
    $removedStale = @()
    $final = New-Object System.Collections.ArrayList
    foreach ($e in $kept) {
        if ($e -notmatch '%' -and $e -match '(?i)(jdk|java|mingw|gcc|msys|tdm-gcc|python|nodejs|\\node)') {
            $expanded = [Environment]::ExpandEnvironmentVariables($e)
            if (-not (Test-Path -LiteralPath $expanded)) { $removedStale += $e; continue }
        }
        [void]$final.Add($e)
    }
    # 追加缺失的新目录
    $added = @()
    foreach ($d in $addDirs) {
        if (-not $d) { continue }
        $k = $d.TrimEnd('\').ToLower()
        if ($seen.ContainsKey($k)) { continue }
        if (Test-Path -LiteralPath $d) {
            [void]$final.Add($d)
            $seen[$k] = $true
            $added += $d
        } else {
            Write-Note "目录不存在，未加入 PATH：$d"
        }
    }
    if ($added.Count -eq 0 -and $removedStale.Count -eq 0 -and $removedDup.Count -eq 0) {
        Write-Skip "环境变量[$scope] Path 无需改动"
        Add-Skipped "环境变量[$scope] Path"
        return $false
    }
    foreach ($x in $removedDup) { Write-Host "    - 去掉重复项：$x" -ForegroundColor DarkYellow }
    foreach ($x in $removedStale) { Write-Host "    - 移除已不存在的旧工具路径：$x" -ForegroundColor DarkYellow }
    foreach ($x in $added) { Write-Host "    + 加入：$x" -ForegroundColor Green }
    if ($script:DryRun) {
        Write-Host '    [预览] 未真正写入 PATH' -ForegroundColor DarkYellow
        return $true
    }
    if ($scope -eq 'Machine' -and -not (Test-Admin)) {
        Write-Note '需要管理员权限，未修改系统 PATH'
        Add-Failed '环境变量[Machine] Path（需要管理员）'
        return $false
    }
    [Environment]::SetEnvironmentVariable('Path', ($final -join ';'), $scope)
    Write-Ok "环境变量[$scope] Path 已更新"
    Add-Changed "环境变量[$scope] Path"
    $script:EnvChanged = $true
    return $true
}

function Send-EnvChange {
    try {
        if (-not ('Win32.NativeMethods' -as [type])) {
            Add-Type -Namespace Win32 -Name NativeMethods -MemberDefinition '[DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)] public static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint Msg, UIntPtr wParam, string lParam, uint fuFlags, uint uTimeout, out UIntPtr lpdwResult);'
        }
        $res = [UIntPtr]::Zero
        [void][Win32.NativeMethods]::SendMessageTimeout([IntPtr]0xffff, 0x1A, [UIntPtr]::Zero, 'Environment', 2, 5000, [ref]$res)
    } catch { }
}

# ---------------------------------------------------------------------------
# 通配修正：把各项目 .vscode 里所有指向旧 JDK/MinGW 的路径换成新检测到的路径
# 覆盖范围：c_cpp_properties.json 的 compilerPath / includePath、
#           launch.json 里任意名字的调试配置（miDebuggerPath、environment 里的 PATH 等）、
#           tasks.json 里任意 task 的 command / args 等
# 原理：先从文件里找出"旧的工具根目录"（例如 C:\mingw64），再整体替换成新根目录
# ---------------------------------------------------------------------------
function Update-VscodeToolPaths([string]$jdk, [string]$mingw) {
    if (-not $jdk -and -not $mingw) { return }

    # 收集项目根目录下各项目的 .vscode 目录
    $vscodeDirs = @()
    foreach ($proj in (Get-ChildItem -LiteralPath $script:ProjectRoot -Directory -ErrorAction SilentlyContinue)) {
        $vd = Join-Path $proj.FullName '.vscode'
        if (Test-Path -LiteralPath $vd) { $vscodeDirs += $vd }
    }
    if ($vscodeDirs.Count -eq 0) { return }

    $files = @()
    foreach ($vd in $vscodeDirs) {
        $files += @(Get-ChildItem -LiteralPath $vd -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -eq '.json' -or $_.Extension -eq '.jsonc' })
    }
    if ($files.Count -eq 0) { return }

    # 第一遍：从现有文本里找出旧的工具根目录，建立 旧根 -> 新根 的映射
    $map = @{}
    $texts = @{}
    foreach ($f in $files) {
        $t = Read-TextFile $f.FullName
        $texts[$f.FullName] = $t
        if ($mingw) {
            # 旧的 gcc/g++/gdb 完整路径（如 C:\\mingw64\\bin\\gcc.exe 或 C:/mingw64/bin/gcc.exe）-> 取前面的根目录
            $ms = [regex]::Matches($t, '(?i)([A-Za-z]:\\\\[^"\r\n;]*?)\\\\bin\\\\(?:gcc|g\+\+|gdb)\.exe')
            foreach ($m in $ms) {
                $old = ($m.Groups[1].Value -replace '\\\\', '\').TrimEnd('\')
                if ($old -and $old -ine $mingw) { $map[$old.ToLower()] = $mingw }
            }
            $ms = [regex]::Matches($t, '(?i)([A-Za-z]:[^"\r\n;]*?)/bin/(?:gcc|g\+\+|gdb)\.exe')
            foreach ($m in $ms) {
                $old = ($m.Groups[1].Value -replace '/', '\').TrimEnd('\')
                if ($old -and $old -ine $mingw) { $map[$old.ToLower()] = $mingw }
            }
            # 环境变量 PATH 里指向旧 MinGW 的 bin 目录（目录名含 mingw/gcc/msys/tdm 等）
            $ms2 = [regex]::Matches($t, '(?i)([A-Za-z]:\\\\[^"\r\n;]*?(?:mingw|msys|tdm-gcc|gcc|w64devkit)[^"\r\n;]*?)\\\\bin(?=[;"\\])')
            foreach ($m in $ms2) {
                $old = ($m.Groups[1].Value -replace '\\\\', '\').TrimEnd('\')
                if ($old -and $old -ine $mingw) { $map[$old.ToLower()] = $mingw }
            }
            $ms2 = [regex]::Matches($t, '(?i)([A-Za-z]:[^"\r\n;]*?(?:mingw|msys|tdm-gcc|gcc|w64devkit)[^"\r\n;]*?)/bin(?=[;"\\/])')
            foreach ($m in $ms2) {
                $old = ($m.Groups[1].Value -replace '/', '\').TrimEnd('\')
                if ($old -and $old -ine $mingw) { $map[$old.ToLower()] = $mingw }
            }
        }
        if ($jdk) {
            $ms = [regex]::Matches($t, '(?i)([A-Za-z]:\\\\[^"\r\n;]*?)\\\\bin\\\\(?:java|javac)\.exe')
            foreach ($m in $ms) {
                $old = ($m.Groups[1].Value -replace '\\\\', '\').TrimEnd('\')
                if ($old -and $old -ine $jdk) { $map[$old.ToLower()] = $jdk }
            }
            $ms = [regex]::Matches($t, '(?i)([A-Za-z]:[^"\r\n;]*?)/bin/(?:java|javac)\.exe')
            foreach ($m in $ms) {
                $old = ($m.Groups[1].Value -replace '/', '\').TrimEnd('\')
                if ($old -and $old -ine $jdk) { $map[$old.ToLower()] = $jdk }
            }
            $ms2 = [regex]::Matches($t, '(?i)([A-Za-z]:\\\\[^"\r\n;]*?(?:jdk|jbr|zulu|temurin|corretto|openjdk|adoptium|graalvm|semeru)[^"\r\n;]*?)\\\\bin(?=[;"\\])')
            foreach ($m in $ms2) {
                $old = ($m.Groups[1].Value -replace '\\\\', '\').TrimEnd('\')
                if ($old -and $old -ine $jdk) { $map[$old.ToLower()] = $jdk }
            }
            $ms2 = [regex]::Matches($t, '(?i)([A-Za-z]:[^"\r\n;]*?(?:jdk|jbr|zulu|temurin|corretto|openjdk|adoptium|graalvm|semeru)[^"\r\n;]*?)/bin(?=[;"\\/])')
            foreach ($m in $ms2) {
                $old = ($m.Groups[1].Value -replace '/', '\').TrimEnd('\')
                if ($old -and $old -ine $jdk) { $map[$old.ToLower()] = $jdk }
            }
        }
    }
    if ($map.Count -eq 0 -and -not $jdk) { return }

    # 第二遍：把每个文件里的旧根目录替换成新根目录（兼容反斜杠转义写法和正斜杠写法）
    foreach ($f in $files) {
        $orig = $texts[$f.FullName]
        $new = $orig
        foreach ($oldKey in $map.Keys) {
            $newRoot = $map[$oldKey]
            $oldEsc = $oldKey.Replace('\', '\\')
            $newEsc = $newRoot.Replace('\', '\\')
            $oldFwd = $oldKey.Replace('\', '/')
            $newFwd = $newRoot.Replace('\', '/')
            if ($oldEsc -ieq $newEsc) { continue }
            $new = [regex]::Replace($new, [regex]::Escape($oldEsc), $newEsc.Replace('$', '$$'), 'IgnoreCase')
            $new = [regex]::Replace($new, [regex]::Escape($oldFwd), $newFwd.Replace('$', '$$'), 'IgnoreCase')
        }
        # 任意项目（不管文件夹叫什么名字）的 .vscode/settings.json 里也可能有 java.jdt.ls.java.home
        if ($jdk -and $f.Name -ieq 'settings.json') {
            $javaCur = Get-JsoncStringKey $new 'java.jdt.ls.java.home'
            if ($javaCur -and $javaCur -ine $jdk) {
                $tmpNew = Set-JsoncStringKey $new 'java.jdt.ls.java.home' $jdk
                if ($null -ne $tmpNew) { $new = $tmpNew }
            }
        }
        if ($new -cne $orig) {
            $rel = $f.FullName
            if ($rel.StartsWith($script:ProjectRoot, [StringComparison]::OrdinalIgnoreCase)) {
                $rel = $rel.Substring($script:ProjectRoot.Length).TrimStart('\')
            }
            $targetNew = $new
            Update-TextFile $f.FullName "$rel (自动替换工具路径)" { param($t2) return $targetNew }
        }
    }
}

# ---------------------------------------------------------------------------
# 模式：apply —— 自动改配置
# ---------------------------------------------------------------------------
function Invoke-Apply {
    Write-Section '第 1 步：探测各软件的安装位置'
    Write-Info "项目目录：$($script:ProjectRoot)"
    Write-Info "用户设置：$($script:UserSettings)"
    if ($script:DryRun) { Write-Note '当前是预览模式（-DryRun），只显示要改什么，不会真正写入。' }

    $jdk = Choose-Path 'JDK' @(Find-JdkPaths)
    if (-not $jdk) { $jdk = Read-ManualPath 'JDK 安装目录（含 bin 文件夹的那一层，例如 D:\jdk-25）' 'bin\javac.exe' }
    $mingw = Choose-Path 'MinGW64' @(Find-MingwPaths)
    if (-not $mingw) { $mingw = Read-ManualPath 'MinGW64 安装目录（含 bin 文件夹的那一层，例如 D:\MinGW64）' 'bin\gcc.exe' }

    Write-Host ''
    Show-Found 'JDK' $jdk
    Show-Found 'MinGW64' $mingw

    # -------- 第 2 步：项目 .vscode 里写死的 4 处路径 ----------------------
    Write-Section '第 2 步：修改各项目 .vscode 里的路径'
    if ($jdk) {
        $f = Join-Path $script:ProjectRoot 'JAVAcode\.vscode\settings.json'
        if (Test-Path -LiteralPath $f) {
            Update-TextFile $f 'JAVAcode\.vscode\settings.json (java.jdt.ls.java.home)' {
                param($t)
                $cur = Get-JsoncStringKey $t 'java.jdt.ls.java.home'
                if ($cur -and $cur -ieq $jdk) { return $t }
                return (Set-JsoncStringKey $t 'java.jdt.ls.java.home' $jdk)
            }
        } else {
            Write-Skip '没有 JAVAcode\.vscode\settings.json（项目名不是 JAVAcode 时交给第 2.5 步通配）'
        }
    } else {
        Write-Fail '未找到 JDK（javac.exe），无法改 java.jdt.ls.java.home'
        Add-Failed '命令 javac（JDK 未安装或未装对位置）'
    }

    if ($mingw) {
        $gcc = Join-Path $mingw 'bin\gcc.exe'
        $gdb = Join-Path $mingw 'bin\gdb.exe'

        $f1 = Join-Path $script:ProjectRoot 'c_project\.vscode\tasks.json'
        if (Test-Path -LiteralPath $f1) {
            Update-TextFile $f1 'c_project\.vscode\tasks.json (gcc 任务)' {
                param($t)
                $obj = Find-JsoncObjectContaining $t 'label' 'C/C++: gcc.exe 生成活动文件'
                if (-not $obj) { return $t }   # 没有标准模板配置就跳过，交给第 2.5 步通配替换
                $cur = Get-ObjectStringProp $obj.Text 'command'
                if ($cur -and $cur -ieq $gcc) { return $t }
                return (Set-ObjectStringProp $t 'label' 'C/C++: gcc.exe 生成活动文件' 'command' $gcc)
            }
        } else { Write-Skip '没有 c_project\.vscode\tasks.json（项目名不同则交给第 2.5 步通配）' }

        $f2 = Join-Path $script:ProjectRoot 'cpp_project\.vscode\tasks.json'
        if (Test-Path -LiteralPath $f2) {
            Update-TextFile $f2 'cpp_project\.vscode\tasks.json (gcc 任务)' {
                param($t)
                $obj = Find-JsoncObjectContaining $t 'label' 'C/C++: gcc.exe 生成活动文件'
                if (-not $obj) { return $t }   # 没有标准模板配置就跳过，交给第 2.5 步通配替换
                $cur = Get-ObjectStringProp $obj.Text 'command'
                if ($cur -and $cur -ieq $gcc) { return $t }
                return (Set-ObjectStringProp $t 'label' 'C/C++: gcc.exe 生成活动文件' 'command' $gcc)
            }
        } else { Write-Skip '没有 cpp_project\.vscode\tasks.json（项目名不同则交给第 2.5 步通配）' }

        $f3 = Join-Path $script:ProjectRoot 'c_project\.vscode\launch.json'
        if (Test-Path -LiteralPath $f3) {
            Update-TextFile $f3 'c_project\.vscode\launch.json (调试器 gdb 路径)' {
                param($t)
                $obj = Find-JsoncObjectContaining $t 'name' 'C/C++: gcc.exe 构建和调试活动文件'
                if (-not $obj) { return $t }   # 没有标准模板配置就跳过，交给第 2.5 步通配替换
                $cur = Get-ObjectStringProp $obj.Text 'miDebuggerPath'
                if ($cur -and $cur -ieq $gdb) { return $t }
                return (Set-ObjectStringProp $t 'name' 'C/C++: gcc.exe 构建和调试活动文件' 'miDebuggerPath' $gdb)
            }
        } else { Write-Skip '没有 c_project\.vscode\launch.json（项目名不同则交给第 2.5 步通配）' }
    } else {
        Write-Fail '未找到 MinGW64（gcc.exe），无法改 gcc / gdb 路径'
        Add-Failed '命令 gcc（MinGW 未安装或未装对位置）'
    }

    # -------- 第 2.5 步：通配修正其余 .vscode 配置里的旧工具路径 --------------
    if ($jdk -or $mingw) {
        Write-Section '第 2.5 步：通配检查其它 .vscode 配置里的旧工具路径'
        Update-VscodeToolPaths $jdk $mingw
    }

    # -------- 第 3 步：用户级 settings.json ---------------------------------
    Write-Section '第 3 步：修改用户级 settings.json'
    $wanted = New-Object System.Collections.ArrayList
    if ($jdk) { [void]$wanted.Add(@('java.jdt.ls.java.home', $jdk)) }

    $settingsReady = Test-Path -LiteralPath $script:UserSettings
    if (-not $settingsReady) {
        if ($script:DryRun) {
            Write-Note "用户 settings.json 尚不存在（重装后还没打开过 VSCode）。实际运行时会新建，并写入："
            foreach ($kv in $wanted) { Write-Host ("    {0} = {1}" -f $kv[0], $kv[1]) -ForegroundColor DarkYellow }
        } else {
            $dir = Split-Path -Parent $script:UserSettings
            if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
            Write-TextFile $script:UserSettings "{`r`n}`r`n"
            Write-Note "用户 settings.json 原先不存在，已新建：$($script:UserSettings)"
            $settingsReady = $true
            Add-Changed '新建用户 settings.json'
        }
    }
    if ($settingsReady) {
        Update-TextFile $script:UserSettings '用户 settings.json' {
            param($t)
            $new = $t
            foreach ($kv in $wanted) {
                $cur = Get-JsoncStringKey $new $kv[0]
                if ($cur -and $cur -ieq $kv[1]) { continue }
                $new = Set-JsoncStringKey $new $kv[0] $kv[1]
                if ($null -eq $new) { return $null }
            }
            return $new
        }
    }

    # -------- 第 4 步：环境变量 ---------------------------------------------
    Write-Section '第 4 步：配置环境变量'
    if ($script:SkipEnv) {
        Write-Note '已指定 -SkipEnv，跳过环境变量'
        Add-Skipped '环境变量（-SkipEnv）'
    } else {
        $isAdmin = Test-Admin
        if (-not $script:DryRun -and -not $isAdmin) {
            Write-Note '修改系统级变量（KEYTOOL_DIR、系统 PATH）需要管理员权限。'
            if (-not $script:Yes) {
                $ans = Read-Host '是否以管理员身份重新运行脚本来自动完成（会弹出 UAC 窗口）？(Y/n)'
                if ($ans -eq '' -or $ans -match '^(y|yes|是)$') {
                    Start-Elevated 'apply'
                    return
                }
            }
            Write-Note '继续以普通权限运行：系统级变量会跳过，之后可右键“以管理员身份运行”重试。'
        }

        if ($jdk) {
            [void](Set-EnvVar 'User' 'JAVA_HOME' $jdk)
            [void](Set-EnvVar 'User' 'JAVA_EXE' (Join-Path $jdk 'bin\java.exe'))
            [void](Set-EnvVar 'Machine' 'KEYTOOL_DIR' (Join-Path $jdk 'bin'))
        } else {
            Write-Fail '未找到 JDK，跳过 JAVA_HOME / JAVA_EXE / KEYTOOL_DIR'
            Add-Failed '命令 javac（JDK 未安装或未装对位置）'
        }

        $machineAdd = @()
        if ($jdk) { $machineAdd += (Join-Path $jdk 'bin') }
        if ($mingw) { $machineAdd += (Join-Path $mingw 'bin') }
        [void](Update-PathVar 'Machine' $machineAdd)

        $userAdd = @()
        $vscodeBin = Join-Path $env:LOCALAPPDATA 'Programs\Microsoft VS Code\bin'
        if (Test-Path -LiteralPath $vscodeBin) { $userAdd += $vscodeBin }
        [void](Update-PathVar 'User' $userAdd)

        if ($script:EnvChanged) {
            Send-EnvChange
            Write-Host ''
            Write-Note '环境变量已修改：请完全退出 VSCode（含后台进程）后重新打开；新开的 cmd 窗口才会读到新值。'
        }
    }

    Print-Summary
    if ($script:Changed.Count -gt 0) {
        Write-Host ''
        Write-Note '项目 .vscode 改完后，在 VSCode 里按 Ctrl+Shift+P 执行 “Developer: Reload Window” 重新加载窗口即生效。'
    }
}

# ---------------------------------------------------------------------------
# 模式：verify —— 只检查
# ---------------------------------------------------------------------------
function Test-PathItem([string]$desc, [string]$val, [string]$expected) {
    if (-not $val) {
        Write-Fail "$desc 读不到（未配置）"
        Add-Failed "$desc 读不到（未配置）"
        return
    }
    $script:CheckedPaths[$val.ToLower()] = $true
    if (-not (Test-Path -LiteralPath $val)) {
        Write-Fail "$desc = $val （路径不存在）"
        Add-Failed "$desc（路径不存在）"
        return
    }
    if ($expected -and $val -ine $expected) {
        Write-Note "$desc = $val （存在，但与探测到的 $expected 不一致）"
        Add-Skipped $desc
        return
    }
    Write-Ok "$desc = $val"
}

function Invoke-Verify {
    # 用注册表里真实的“系统 PATH + 用户 PATH”，不依赖当前窗口可能过期的环境变量
    $mPath = [Environment]::GetEnvironmentVariable('Path', 'Machine')
    $uPath = [Environment]::GetEnvironmentVariable('Path', 'User')
    $merged = @($mPath, $uPath) | Where-Object { $_ }
    if ($merged) { $env:Path = ($merged -join ';') }

    $jdkList = @(Find-JdkPaths)
    $jdk = $null
    if ($jdkList.Count -gt 0) { $jdk = $jdkList[0] }
    $mingwList = @(Find-MingwPaths)
    $mingw = $null
    if ($mingwList.Count -gt 0) { $mingw = $mingwList[0] }
    $gcc = $null
    $gdb = $null
    if ($mingw) {
        $gcc = Join-Path $mingw 'bin\gcc.exe'
        $gdb = Join-Path $mingw 'bin\gdb.exe'
    }

    Write-Section '验证 1/3：配置文件里的路径'
    # --- 项目 .vscode ---
    $f = Join-Path $script:ProjectRoot 'JAVAcode\.vscode\settings.json'
    if (Test-Path -LiteralPath $f) {
        $v = Get-JsoncStringKey (Read-TextFile $f) 'java.jdt.ls.java.home'
        Test-PathItem 'JAVAcode\.vscode\settings.json → java.jdt.ls.java.home' $v $jdk
    } else { Write-Skip '没有 JAVAcode\.vscode\settings.json（项目名不同，下面通配检查会覆盖）' }

    foreach ($proj in @('c_project', 'cpp_project')) {
        $f = Join-Path $script:ProjectRoot ($proj + '\.vscode\tasks.json')
        if (Test-Path -LiteralPath $f) {
            $obj = Find-JsoncObjectContaining (Read-TextFile $f) 'label' 'C/C++: gcc.exe 生成活动文件'
            if ($obj) {
                $v = Get-ObjectStringProp $obj.Text 'command'
                Test-PathItem "$proj\.vscode\tasks.json → gcc 任务的 command" $v $gcc
            } else { Write-Skip "$proj tasks.json 里没有标准名字的 gcc 任务（下面通配检查会核对所有路径）" }
        } else { Write-Skip "没有 $proj\.vscode\tasks.json（项目名不同，下面通配检查会覆盖）" }
    }

    $f = Join-Path $script:ProjectRoot 'c_project\.vscode\launch.json'
    if (Test-Path -LiteralPath $f) {
        $obj = Find-JsoncObjectContaining (Read-TextFile $f) 'name' 'C/C++: gcc.exe 构建和调试活动文件'
        if ($obj) {
            $v = Get-ObjectStringProp $obj.Text 'miDebuggerPath'
            Test-PathItem 'c_project\.vscode\launch.json → 调试配置的 miDebuggerPath' $v $gdb
        } else { Write-Skip 'c_project launch.json 里没有标准名字的调试配置（下面通配检查会核对所有路径）' }
    } else { Write-Skip '没有 c_project\.vscode\launch.json（项目名不同，下面通配检查会覆盖）' }

    # --- 用户 settings.json ---
    if (Test-Path -LiteralPath $script:UserSettings) {
        $ut = Read-TextFile $script:UserSettings
        $v = Get-JsoncStringKey $ut 'java.jdt.ls.java.home'
        Test-PathItem '用户 settings.json → java.jdt.ls.java.home' $v $jdk
    } else {
        Write-Fail "找不到用户设置：$($script:UserSettings)"
        Add-Failed '用户 settings.json（文件不存在）'
    }

    # --- 通配检查：其余配置文件（c_cpp_properties.json、任意名字的 launch/tasks 配置）里还有没有旧工具路径 ---
    $seenTool = @{}
    $seenJava = @{}
    foreach ($proj in (Get-ChildItem -LiteralPath $script:ProjectRoot -Directory -ErrorAction SilentlyContinue)) {
        $vd = Join-Path $proj.FullName '.vscode'
        if (-not (Test-Path -LiteralPath $vd)) { continue }
        foreach ($f in (Get-ChildItem -LiteralPath $vd -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -eq '.json' -or $_.Extension -eq '.jsonc' })) {
            $t = Read-TextFile $f.FullName
            # 任意项目 .vscode/settings.json 里的 java.jdt.ls.java.home 也检查
            if ($f.Name -ieq 'settings.json') {
                $jv = Get-JsoncStringKey $t 'java.jdt.ls.java.home'
                if ($jv) {
                    $jk = $jv.ToLower()
                    if (-not $seenJava.ContainsKey($jk)) {
                        $seenJava[$jk] = $true
                        $relJ = $f.FullName
                        if ($relJ.StartsWith($script:ProjectRoot, [StringComparison]::OrdinalIgnoreCase)) { $relJ = $relJ.Substring($script:ProjectRoot.Length).TrimStart('\') }
                        Test-PathItem "$relJ → java.jdt.ls.java.home" $jv $jdk
                    }
                }
            }
            $pairs = @()
            foreach ($m in [regex]::Matches($t, '(?i)"([A-Za-z]:\\\\[^"\r\n;]*?\\\\bin\\\\(?:gcc|g\+\+|gdb|java|javac)\.exe)"')) {
                $pairs += ($m.Groups[1].Value -replace '\\\\', '\')
            }
            foreach ($m in [regex]::Matches($t, '(?i)"([A-Za-z]:[^"\r\n;]*?/bin/(?:gcc|g\+\+|gdb|java|javac)\.exe)"')) {
                $pairs += ($m.Groups[1].Value -replace '/', '\')
            }
            foreach ($val in $pairs) {
                $k = $val.ToLower()
                if ($seenTool.ContainsKey($k)) { continue }
                $seenTool[$k] = $true
                if ($script:CheckedPaths.ContainsKey($k)) { continue }
                if (-not (Test-Path -LiteralPath $val)) {
                    $rel = $f.FullName
                    if ($rel.StartsWith($script:ProjectRoot, [StringComparison]::OrdinalIgnoreCase)) { $rel = $rel.Substring($script:ProjectRoot.Length).TrimStart('\') }
                    Write-Fail "$rel 里引用的路径不存在：$val"
                    Add-Failed "$rel → $val（路径不存在）"
                }
            }
        }
    }

    Write-Section '验证 2/3：环境变量'
    $jh = [Environment]::GetEnvironmentVariable('JAVA_HOME', 'User')
    if (-not $jh) { $jh = [Environment]::GetEnvironmentVariable('JAVA_HOME', 'Machine') }
    if ($jh) {
        if ($jdk -and $jh -ine $jdk) { Write-Note "JAVA_HOME = $jh （与探测到的 $jdk 不一致）"; Add-Skipped 'JAVA_HOME' }
        elseif (Test-Path -LiteralPath $jh) { Write-Ok "JAVA_HOME = $jh" }
        else { Write-Fail "JAVA_HOME = $jh （路径不存在）"; Add-Failed "JAVA_HOME = $jh（路径不存在）" }
    } else { Write-Fail 'JAVA_HOME 未设置'; Add-Failed 'JAVA_HOME 未设置' }

    foreach ($scope in @('User', 'Machine')) {
        foreach ($n in @('JAVA_EXE', 'KEYTOOL_DIR')) {
            $val = [Environment]::GetEnvironmentVariable($n, $scope)
            if ($val -and $val -match ':(\\|/)') {
                if (Test-Path -LiteralPath $val) { Write-Ok "环境变量[$scope] $n = $val" }
                else { Write-Fail "环境变量[$scope] $n = $val （路径不存在）"; Add-Failed "环境变量[$scope] $n = $val（路径不存在）" }
            }
        }
    }

    $allPath = @()
    foreach ($part in (($mPath + ';' + $uPath) -split ';')) { if ($part -and $part.Trim()) { $allPath += $part.Trim().TrimEnd('\') } }
    $pathNeed = @()
    if ($jdk) { $pathNeed += (Join-Path $jdk 'bin') }
    if ($mingw) { $pathNeed += (Join-Path $mingw 'bin') }
    $vscodeBin = Join-Path $env:LOCALAPPDATA 'Programs\Microsoft VS Code\bin'
    if (Test-Path -LiteralPath $vscodeBin) { $pathNeed += $vscodeBin }
    foreach ($d in $pathNeed) {
        $hit = $false
        foreach ($p in $allPath) { if ($p -ieq $d.TrimEnd('\')) { $hit = $true; break } }
        if ($hit) { Write-Ok "PATH 包含：$d" }
        else { Write-Fail "PATH 里缺少：$d"; Add-Failed "PATH 缺少 $d" }
    }

    Write-Section '验证 3/3：命令可用性与版本'
    $cmds = @(
        @('java', '-version', 'java version|openjdk'),
        @('javac', '-version', 'javac'),
        @('gcc', '--version', 'gcc'),
        @('g++', '--version', 'g\+\+'),
        @('gdb', '--version', 'GNU gdb'),
        @('python', '--version', 'Python \d'),
        @('node', '--version', '^v\d')
    )
    $oldEap = $ErrorActionPreference
    foreach ($c in $cmds) {
        $name = $c[0]
        $arg = $c[1]
        $pat = $c[2]
        $gc = Get-Command ($name + '.exe') -ErrorAction SilentlyContinue
        if (-not $gc) { $gc = Get-Command $name -ErrorAction SilentlyContinue }
        if (-not $gc) {
            Write-Fail "找不到命令：$name（PATH 未生效或软件没装）"
            Add-Failed "命令 $name"
            continue
        }
        $ver = ''
        try {
            # 版本信息有时打印在 stderr（java/gdb），且可能夹杂无关输出：取第一条匹配的行
            $ErrorActionPreference = 'Continue'
            $lines = @(& $gc.Source $arg 2>&1 | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
            $ErrorActionPreference = $oldEap
            $pick = @($lines | Where-Object { $_ -match $pat } | Select-Object -First 1)
            if ($pick.Count -gt 0) { $ver = $pick[0] }
            elseif ($lines.Count -gt 0) { $ver = $lines[0] }
        } catch {
            $ErrorActionPreference = $oldEap
        }
        Write-Ok ("{0,-6} -> {1}    [{2}]" -f $name, $gc.Source, $ver)
    }

    Print-Summary
}

# ---------------------------------------------------------------------------
# 模式：backup —— 重装前备份
# ---------------------------------------------------------------------------
function Get-CodeCmd {
    $p = Join-Path $env:LOCALAPPDATA 'Programs\Microsoft VS Code\bin\code.cmd'
    if (Test-Path -LiteralPath $p) { return $p }
    $c = Get-Command 'code.cmd' -ErrorAction SilentlyContinue
    if ($c) { return $c.Source }
    return $null
}

function Invoke-Backup {
    Write-Section '备份项目和 VSCode 用户数据'

    $ts = Get-Date -Format 'yyyyMMdd_HHmmss'
    $root = $script:BackupRoot
    if (-not $script:Yes) {
        $ans = Read-Host "备份保存到：$root   直接回车确认，或输入其他目录（例如 U 盘路径 E:\AAVSCODE_Backup）"
        if ($ans) { $root = $ans.Trim().Trim('"') }
    }
    $dest = Join-Path $root ("backup_" + $ts)
    $destProj = Join-Path $dest 'AAVSCODE'
    $destUser = Join-Path $dest 'CodeUser'

    try {
        New-Item -ItemType Directory -Path $destProj -Force | Out-Null
        New-Item -ItemType Directory -Path $destUser -Force | Out-Null
    } catch {
        Write-Fail "无法创建备份目录：$dest（$($_.Exception.Message)）"
        Add-Failed '创建备份目录'
        return
    }

    # 1) 项目
    $exclude = Join-Path $script:ToolDir 'backups'
    & robocopy $script:ProjectRoot $destProj /E /XD $exclude /NFL /NDL /NJH /NJS /NP | Out-Null
    $rc = $LASTEXITCODE
    if ($rc -lt 8) {
        Write-Ok "项目已备份：$destProj"
        Add-Changed "备份项目 → $destProj"
    } else {
        Write-Fail "项目备份失败（robocopy 返回 $rc）"
        Add-Failed '备份项目'
    }

    # 2) 用户设置与代码片段
    foreach ($name in @('settings.json', 'keybindings.json')) {
        $src = Join-Path $script:UserDir $name
        if (Test-Path -LiteralPath $src) {
            Copy-Item -LiteralPath $src -Destination (Join-Path $destUser $name) -Force
            Write-Ok "已备份 $name"
        } else {
            Write-Skip "$name 不存在，跳过"
        }
    }
    $snip = Join-Path $script:UserDir 'snippets'
    if (Test-Path -LiteralPath $snip) {
        Copy-Item -LiteralPath $snip -Destination (Join-Path $destUser 'snippets') -Recurse -Force
        $n = @(Get-ChildItem -LiteralPath (Join-Path $destUser 'snippets') -File -ErrorAction SilentlyContinue).Count
        Write-Ok "已备份 snippets（$n 个文件）"
    } else {
        Write-Skip 'snippets 文件夹不存在，跳过'
    }

    # 3) 扩展清单
    $codeCmd = Get-CodeCmd
    $extFile = Join-Path $dest 'vscode-extensions.txt'
    $extCount = 0
    if ($codeCmd) {
        try {
            $exts = @(& $codeCmd --list-extensions --show-versions 2>$null | Where-Object { $_ -and $_.Trim() })
            [IO.File]::WriteAllText($extFile, ($exts -join "`r`n") + "`r`n", (New-Object Text.UTF8Encoding($false)))
            $extCount = $exts.Count
            Write-Ok "已导出扩展清单（$extCount 个）→ $extFile"
        } catch {
            Write-Note "导出扩展清单失败：$($_.Exception.Message)"
            Add-Skipped '导出扩展清单'
        }
    } else {
        Write-Note '找不到 code 命令，跳过导出扩展清单'
        Add-Skipped '导出扩展清单'
    }

    # 5) 备份说明
    $info = @(
        'VSCode 开发环境备份',
        ('时间：' + (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')),
        ('项目来源：' + $script:ProjectRoot),
        ('用户数据来源：' + $script:UserDir),
        ('扩展数量：' + $extCount),
        '',
        '恢复方法：重装系统后把整个 backup_* 文件夹放回任意位置，',
        '双击 重装工具\一键运行.bat，选 2 恢复备份，再选 3 自动改配置。',
        '如果 D 盘也要格式化，请把本文件夹复制到 U 盘或网盘。'
    )
    [IO.File]::WriteAllText((Join-Path $dest 'backup-info.txt'), ($info -join "`r`n"), (New-Object Text.UTF8Encoding($false)))

    Write-Host ''
    Write-Ok "备份完成：$dest"
    Write-Note '如果重装会格式化 D 盘，请把上面这个 backup_* 文件夹复制到 U 盘或网盘。'

    Print-Summary
}

# ---------------------------------------------------------------------------
# 模式：restore —— 从备份恢复
# ---------------------------------------------------------------------------
function Invoke-Restore {
    Write-Section '从备份恢复项目和 VSCode 用户数据'

    $src = $From
    if (-not $src) {
        $cands = @()
        if (Test-Path -LiteralPath $script:BackupRoot) {
            $cands = @(Get-ChildItem -LiteralPath $script:BackupRoot -Directory -Filter 'backup_*' -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
        }
        if ($cands.Count -eq 0) {
            Write-Fail "在 $($script:BackupRoot) 下没找到备份（backup_* 文件夹）。"
            Write-Info '可把备份文件夹放到上面目录，或运行：一键运行.bat -Mode restore -From "你的备份目录"'
            Add-Failed '查找备份'
            return
        }
        $src = $cands[0].FullName
        if (-not $script:Yes) {
            $ans = Read-Host "使用最新的备份：$src   直接回车确认，或输入其他备份目录"
            if ($ans) { $src = $ans.Trim().Trim('"') }
        }
    }
    $srcProj = Join-Path $src 'AAVSCODE'
    $srcUser = Join-Path $src 'CodeUser'
    if (-not (Test-Path -LiteralPath $srcProj)) {
        Write-Fail "备份目录里没有 AAVSCODE 文件夹：$src"
        Add-Failed '备份目录不完整'
        return
    }

    # VSCode 必须关闭，否则退出时会把旧设置写回去
    $codeProc = @(Get-Process -Name 'Code' -ErrorAction SilentlyContinue)
    if ($codeProc.Count -gt 0) {
        if ($script:DryRun) {
            Write-Note '检测到 VSCode 正在运行：预览不受影响；实际恢复前需要先关闭所有 VSCode 窗口。'
        } elseif ($script:Yes) {
            Write-Fail '检测到 VSCode 正在运行，恢复前请先关闭所有 VSCode 窗口，否则旧设置会被写回。'
            Add-Failed '恢复（VSCode 正在运行）'
            return
        } else {
            Write-Note '检测到 VSCode 正在运行。恢复 settings.json 前必须先保存并关闭所有 VSCode 窗口，否则旧设置会被写回。'
            while ($true) {
                $a = Read-Host '关闭所有 VSCode 窗口后按回车重试（输入 q 取消）'
                if ($a -eq 'q') { return }
                $codeProc = @(Get-Process -Name 'Code' -ErrorAction SilentlyContinue)
                if ($codeProc.Count -eq 0) { break }
                Write-Note 'VSCode 仍在运行，请全部关闭。'
            }
        }
    }

    # 1) 项目
    if ($script:DryRun) {
        Write-Host "  [预览] 将把 $srcProj 复制回 $($script:ProjectRoot)" -ForegroundColor Yellow
    } else {
        & robocopy $srcProj $script:ProjectRoot /E /NFL /NDL /NJH /NJS /NP | Out-Null
        $rc = $LASTEXITCODE
        if ($rc -lt 8) {
            Write-Ok "项目已恢复到：$($script:ProjectRoot)"
            Add-Changed '恢复项目文件'
        } else {
            Write-Fail "恢复项目失败（robocopy 返回 $rc）"
            Add-Failed '恢复项目文件'
        }
    }

    # 2) 用户数据
    $userFiles = @('settings.json', 'keybindings.json')
    foreach ($name in $userFiles) {
        $s = Join-Path $srcUser $name
        if (-not (Test-Path -LiteralPath $s)) { Write-Skip "备份里没有 $name"; continue }
        $d = Join-Path $script:UserDir $name
        if ($script:DryRun) {
            Write-Host "  [预览] 将复制 $s  ->  $d" -ForegroundColor Yellow
        } else {
            $dd = Split-Path -Parent $d
            if (-not (Test-Path -LiteralPath $dd)) { New-Item -ItemType Directory -Path $dd -Force | Out-Null }
            Copy-Item -LiteralPath $s -Destination $d -Force
            Write-Ok "已恢复 $name"
            Add-Changed "恢复 $name"
        }
    }
    $snipsSrc = Join-Path $srcUser 'snippets'
    if (Test-Path -LiteralPath $snipsSrc) {
        if ($script:DryRun) {
            Write-Host "  [预览] 将复制代码片段目录 $snipsSrc  ->  $(Join-Path $script:UserDir 'snippets')" -ForegroundColor Yellow
        } else {
            $snipsDst = Join-Path $script:UserDir 'snippets'
            if (-not (Test-Path -LiteralPath $snipsDst)) { New-Item -ItemType Directory -Path $snipsDst -Force | Out-Null }
            Copy-Item -Path (Join-Path $snipsSrc '*') -Destination $snipsDst -Recurse -Force
            $n = @(Get-ChildItem -LiteralPath $snipsDst -File -ErrorAction SilentlyContinue).Count
            Write-Ok "已恢复代码片段（$n 个文件）"
            Add-Changed '恢复代码片段'
        }
    } else { Write-Skip '备份里没有 snippets 文件夹' }

    # 3) 安装扩展（可选）
    $extFile = Join-Path $src 'vscode-extensions.txt'
    $exts = @()
    if (Test-Path -LiteralPath $extFile) {
        $exts = @(Get-Content -LiteralPath $extFile -Encoding UTF8 | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }
    if ($exts.Count -gt 0) {
        $doExt = $false
        if ($script:DryRun) {
            Write-Host "  [预览] 将安装备份里的 $($exts.Count) 个扩展" -ForegroundColor Yellow
        } elseif ($script:Yes) {
            $doExt = $true
        } else {
            $a = Read-Host "备份里有 $($exts.Count) 个扩展清单，现在批量安装吗？需要联网，可能要几分钟 (Y/n)"
            if ($a -eq '' -or $a -match '^(y|yes|是)$') { $doExt = $true }
        }
        if ($doExt) {
            $codeCmd = Get-CodeCmd
            if (-not $codeCmd) {
                Write-Note '找不到 code 命令，无法自动安装扩展。可在 VSCode 里手动装，或在 PATH 里加入 VSCode 的 bin 目录后再试。'
                Add-Skipped '批量安装扩展'
            } else {
                $okCount = 0
                foreach ($ex in $exts) {
                    $id = ($ex -split '@')[0].Trim()
                    if (-not $id) { continue }
                    Write-Host "  安装 $id ..." -NoNewline
                    try {
                        & $codeCmd --install-extension $id --force 2>&1 | Out-Null
                        if ($LASTEXITCODE -eq 0) { Write-Host ' 完成' -ForegroundColor Green; $okCount++ }
                        else { Write-Host ' 跳过/已装' -ForegroundColor DarkGray }
                    } catch { Write-Host ' 失败' -ForegroundColor Red }
                }
                Write-Ok "扩展安装完成：$okCount / $($exts.Count)"
                Add-Changed "安装扩展 $okCount 个"
            }
        } elseif (-not $script:DryRun) {
            Write-Skip '未安装扩展（稍后可在扩展面板手动安装）'
        }
    }

    if ($script:DryRun) {
        Print-Summary
        return
    }

    Print-Summary
    Write-Host ''
    $goApply = $true
    if (-not $script:Yes) {
        $a = Read-Host '恢复完成。现在继续探测软件位置并自动改配置吗？(Y/n)'
        if (-not ($a -eq '' -or $a -match '^(y|yes|是)$')) { $goApply = $false }
    }
    if ($goApply) {
        Reset-State
        Invoke-Apply
    } else {
        Write-Info '稍后可再运行 一键运行.bat，选 3 自动改配置。'
    }
}

# ---------------------------------------------------------------------------
# 菜单与入口
# ---------------------------------------------------------------------------
# 开场：环境安装位置 + 环境变量配置提醒清单
function Show-EnvGuide {
    Write-Section '环境安装说明（装到哪都行，脚本会自动检测位置）'
    Write-Host '  JDK 11      随便装在哪（常见 D:\jdk-11.0.10 或 C:\Program Files\Java\jdk-xx）' -ForegroundColor White
    Write-Host '  MinGW-w64   随便装在哪（必须带 gdb；含 gcc.exe / g++.exe / gdb.exe）' -ForegroundColor White
    Write-Host '  Python      随便装在哪（装时勾选 Add to PATH）' -ForegroundColor White
    Write-Host '  Node.js     随便装在哪（默认安装会自动加 PATH）' -ForegroundColor White
    Write-Host '  VSCode      随便装在哪（勾选“添加到 PATH”“通过 Code 打开”）' -ForegroundColor White
    Write-Host '  （选 3 会自动扫描所有盘符找到它们并配好，不要求装到固定位置）' -ForegroundColor DarkGray
    Write-Host ''

    Write-Section '系统环境变量配置参考'
    Write-Host '  [用户变量]  JAVA_HOME  =  <JDK 根目录>' -ForegroundColor White
    Write-Host '  [用户变量]  JAVA_EXE   =  <JDK 根目录>\bin\java.exe' -ForegroundColor White
    Write-Host '  [系统变量]  KEYTOOL_DIR = <JDK 根目录>\bin' -ForegroundColor White
    Write-Host '  [系统变量]  Path  追加  <JDK>\bin  和  <MinGW>\bin' -ForegroundColor White
    Write-Host '  [用户变量]  Path  追加  ...\Microsoft VS Code\bin' -ForegroundColor White
    Write-Host '  （注：这些脚本选 3 会自动按检测到的位置配好，无需手改）' -ForegroundColor DarkGray
    Write-Host ''
}

# 开场：检测哪些环境没装好（只报告，不阻断后续步骤）
function Detect-EnvStatus {
    Write-Section '当前环境检测（没装好也能继续，仅供你参考）'

    # JDK
    $jdk = @(Find-JdkPaths)
    if ($jdk.Count -gt 0) { Write-Ok ("JDK：{0}" -f $jdk[0]) }
    else { Write-Note 'JDK：未检测到（javac.exe 找不到）—— 装好后选 3 会自动配上' }

    # MinGW
    $mingw = @(Find-MingwPaths)
    if ($mingw.Count -gt 0) { Write-Ok ("MinGW64：{0}" -f $mingw[0]) }
    else { Write-Note 'MinGW64：未检测到（gcc.exe 找不到）—— 装好后选 3 会自动配上' }

    # Python
    $pyPath = $null
    $pyFixed = Join-Path $env:LOCALAPPDATA 'Programs\Python\Python314\python.exe'
    if (Test-Path -LiteralPath $pyFixed) { $pyPath = $pyFixed }
    if (-not $pyPath) {
        $pyCmd = Get-Command 'python.exe' -ErrorAction SilentlyContinue
        if ($pyCmd) { $pyPath = $pyCmd.Source }
    }
    if ($pyPath) {
        $ver = ''
        try { $ver = (& $pyPath --version 2>&1 | Select-Object -First 1) } catch { }
        Write-Ok ("Python：{0}   {1}" -f $pyPath, ([string]$ver).Trim())
    } else { Write-Note 'Python：未检测到（可选，做 Python 开发才需要）' }

    # Node（优先系统固定位置，避免被临时 PATH 里的其他 node 干扰）
    $ndPath = $null
    $ndFixed = 'C:\Program Files\nodejs\node.exe'
    if (Test-Path -LiteralPath $ndFixed) { $ndPath = $ndFixed }
    if (-not $ndPath) {
        $ndCmd = Get-Command 'node.exe' -ErrorAction SilentlyContinue
        if ($ndCmd) { $ndPath = $ndCmd.Source }
    }
    if ($ndPath) {
        $nver = ''
        try { $nver = (& $ndPath --version 2>&1 | Select-Object -First 1) } catch { }
        Write-Ok ("Node.js：{0}   {1}" -f $ndPath, ([string]$nver).Trim())
    } else { Write-Note 'Node.js：未检测到（可选，做前端/Node 开发才需要）' }

    # VSCode
    $code = Get-CodeCmd
    if ($code) { Write-Ok ("VSCode：{0}" -f $code) }
    else { Write-Note 'VSCode：未检测到 code 命令（可选，仅影响导出/安装扩展）' }

    Write-Host ''
    Write-Note '以上“未检测到”的项不影响你继续操作；需要时先装好，再回来选对应步骤即可。'
    Write-Host ''
}

function Show-Menu {
    $script:ShowBanner = $true
    while ($true) {
        if ($script:ShowBanner) {
            Show-EnvGuide
            Detect-EnvStatus
            $script:ShowBanner = $false
        }
        Write-Host '============== VSCode 开发环境 重装助手 ==============' -ForegroundColor Cyan
        Write-Host '  1  重装前：备份项目和 VSCode 用户数据'
        Write-Host '  2  重装后：从备份恢复（项目、用户设置、代码片段、扩展）'
        Write-Host '  3  自动改配置（探测位置 → 改 .vscode/用户设置 → 配环境变量）'
        Write-Host '  4  验证（检查配置、环境变量、命令是否都正常）'
        Write-Host '  0  退出'
        Write-Host '======================================================' -ForegroundColor Cyan
        $sel = Read-Host '输入数字后回车'
        $sel = ([string]$sel).Trim()
        Reset-State
        switch ($sel) {
            '1' { Invoke-Backup }
            '2' { Invoke-Restore }
            '3' { Invoke-Apply }
            '4' { Invoke-Verify }
            '0' { return }
            default { Write-Note '无效输入，请输入 0 到 4 的数字'; continue }
        }
        Write-Host ''
        [void](Read-Host '按回车返回菜单')
    }
}

# ---------------------------------------------------------------------------
# 启动时用注册表里最新的环境变量刷新当前进程（PATH / JAVA_HOME 等）
# 原因：用户刚配好环境变量但没重开窗口时，当前窗口里的 $env:Path、$env:JAVA_HOME 还是旧的，
#       不刷新的话，探测和 Get-Command 都找不到刚装好的工具。
# ---------------------------------------------------------------------------
$mPath = [Environment]::GetEnvironmentVariable('Path', 'Machine')
$uPath = [Environment]::GetEnvironmentVariable('Path', 'User')
$mergedPath = @($mPath, $uPath) | Where-Object { $_ }
if ($mergedPath) { $env:Path = ($mergedPath -join ';') }
foreach ($envName in @('JAVA_HOME', 'JAVA_EXE', 'KEYTOOL_DIR')) {
    $envVal = [Environment]::GetEnvironmentVariable($envName, 'User')
    if (-not $envVal) { $envVal = [Environment]::GetEnvironmentVariable($envName, 'Machine') }
    if ($envVal) { [Environment]::SetEnvironmentVariable($envName, $envVal, 'Process') }
}

if ($Mode -eq 'menu') {
    Show-Menu
} else {
    switch ($Mode) {
        'backup' { Invoke-Backup }
        'restore' { Invoke-Restore }
        'apply' { Invoke-Apply }
        'verify' { Invoke-Verify }
    }
}
