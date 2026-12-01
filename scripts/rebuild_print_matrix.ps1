# 打印元素矩阵 · 一键重建（样本 → 三家出页 → 判定 → 对照图 → 前端清单）
#
# 用法（在 对比工程 目录下）：
#   powershell -ExecutionPolicy Bypass -File tools\rebuild_print_matrix.ps1
#   ... -SkipSample     不重造样本与三家页图，只重跑判定 / 出图 / 前端清单（改了判定表用这个）
#   ... -SkipUniver     跳过 Univer 打印预览采集（约 2~3 分钟，需 8124 服务在跑）
#   ... -Python <路径>  指定 python（默认自动找 python → py）
#
# 产物：
#   out/data/print-matrix-items.json     判定表（**唯一数据源**，改判定改这个，本脚本不覆盖它）
#   out/data/print-matrix-verdict.json   逐项判定 + summary + 证据图
#   out/data/print-matrix-excel.json     Excel PageSetup 基准
#   out/pdf/excel-print-matrix.pdf       Excel 输出（基准）
#   out/pdf/sjs-print-matrix.pdf         SpreadJS 输出
#   out/shots/mx-excel-pN.png / mx-sjs-pN.png / mx-uni-<sheet>-pN.png
#   docs/assets/print-mx-*.png           报告用对照图
#   js/cases/print-elements.js           复核页读的前端清单（生成物，勿手改）
param(
    [switch]$SkipSample,
    [switch]$SkipUniver,
    [string]$Python = ''
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$sample = Join-Path $root 'samples\打印元素矩阵-样本.xlsx'
$cellimg = Join-Path $root 'samples\单元格内图片-样本.xlsx'
$env:NODE_PATH = (Resolve-Path (Join-Path $root '..\poc-compare\node_modules')).Path

function Step($n, $t) { Write-Host ''; Write-Host "[$n] $t" -ForegroundColor Cyan }

# python 与 node 都要显式解析：PowerShell 的 PATH 与 Bash 不同。
# 特别注意 WindowsApps 下的 python.exe 是应用商店的 0 字节转发器，调起来 exit 9009 且无输出，
# 必须靠"能不能跑出 Python 3"来验，不能只看 Get-Command 找到没有。
function Test-Python($p) {
    if (-not $p) { return $false }
    if ($p -match '\\WindowsApps\\') { return $false }
    if (-not (Test-Path $p)) { return $false }
    # 不只验版本，还要验依赖：本机有多个 Python，缺 PIL/fitz 的那个到出图/渲染这步才炸，
    # 报错位置离原因很远，所以在这里一次挑对。
    # 脚本级 $ErrorActionPreference='Stop' 会把 native 命令的 stderr（fitz 的 FutureWarning）
    # 变成终止错误，探测一律失败；这里临时放宽，并用 -W ignore 压掉告警。
    try {
        $old = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        $v = & $p -W ignore -c "import sys,PIL,fitz;print(sys.version_info[0])" 2>$null
        $code = $LASTEXITCODE
        $ErrorActionPreference = $old
        return ($code -eq 0 -and ("$v".Trim() -eq '3'))
    } catch { $ErrorActionPreference = 'Stop'; return $false }
}
function Resolve-Python {
    $cands = @()
    if ($Python) { $cands += $Python }
    if ($env:MATRIX_PYTHON) { $cands += $env:MATRIX_PYTHON }
    foreach ($n in @('python', 'python3', 'py')) {
        $c = Get-Command $n -ErrorAction SilentlyContinue
        if ($c) { $cands += $c.Source }
    }
    foreach ($dir in @("$env:LOCALAPPDATA\Programs\Python", "$env:USERPROFILE\.workbuddy\binaries\python\versions", 'C:\Python312', 'C:\Python311')) {
        if (-not (Test-Path $dir)) { continue }
        # 版本目录常是 symlink（Mode 里的 l），Get-ChildItem -Recurse 不会跟进去，
        # 只展开一层再拼 python.exe
        foreach ($it in @(Get-ChildItem $dir -ErrorAction SilentlyContinue)) {
            if ($it.PSIsContainer) { $cands += (Join-Path $it.FullName 'python.exe') }
            elseif ($it.Name -eq 'python.exe') { $cands += $it.FullName }
        }
    }
    foreach ($q in $cands) { if (Test-Python $q) { return $q } }
    Write-Host ('试过的候选：' + ($cands -join ' ; ')) -ForegroundColor Yellow
    throw '找不到可用的 python 3（用 -Python <路径> 指定）'
}
function Resolve-Node {
    $c = Get-Command node -ErrorAction SilentlyContinue
    if ($c) { return $c.Source }
    $hit = Get-ChildItem "$env:USERPROFILE\.workbuddy\binaries\node\versions" -Filter node.exe -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($hit) { return $hit.FullName }
    throw '找不到 node'
}
$Python = Resolve-Python
$Node = Resolve-Node
Write-Host ('python = ' + $Python)
Write-Host ('node   = ' + $Node)

function Run-Tool($exe, $argv, $label) {
    & $exe @argv
    if ($LASTEXITCODE -ne 0) { throw ($label + ' 失败') }
}
function Py($argv) { Run-Tool $Python $argv 'python' }
function Nd($argv) { Run-Tool $Node $argv 'node' }

function Test-Port($p) {
    $c = New-Object System.Net.Sockets.TcpClient
    try { $c.Connect('127.0.0.1', $p); return $true } catch { return $false } finally { $c.Dispose() }
}

$t0 = Get-Date
# 控制台按 GBK 解 Python 的 UTF-8 输出会整句乱码，判定结果看不清；统一成 UTF-8
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
$OutputEncoding = [System.Text.Encoding]::UTF8

if (-not $SkipSample) {
    Step '1/6' '造样本（Excel COM，七张表一表一类元素）'
    & (Join-Path $PSScriptRoot 'build_print_matrix_sample.ps1') -Root $root -Out $sample
    & (Join-Path $PSScriptRoot 'append_cellimg_sheet.ps1') -Matrix $sample -CellImg $cellimg

    Step '2/6' 'Excel 本体导出 PDF（基准）'
    & (Join-Path $PSScriptRoot 'excel-print-oracle.ps1') `
        -Sample $sample `
        -OutJson (Join-Path $root 'out\data\print-matrix-excel.json') `
        -OutPdf (Join-Path $root 'out\pdf\excel-print-matrix.pdf')

    Step '3/6' 'SpreadJS 导出 PDF'
    $env:PRINT_SAMPLE = 'samples/打印元素矩阵-样本.xlsx'
    $env:PRINT_OUT = 'sjs-print-matrix.pdf'
    Nd @((Join-Path $root 'tools\export_print_pdf.js'))

    Step '4/6' '两家 PDF 逐页渲染成 PNG（页数按判定表校验）'
    Py @((Join-Path $root 'tools\render_matrix_pages.py'))

    if (-not $SkipUniver) {
        Step '5/6' 'Univer 打印预览逐页采集（需 8124 服务）'
        if (-not (Test-Port 8124)) {
            Write-Host '  8124 没在跑，先起服务：node tools/serve.js 8124' -ForegroundColor Yellow
            throw '服务未启动'
        }
        $env:PRINT_SAMPLE = 'samples/打印元素矩阵-样本.xlsx'
        $env:PRINT_SHEETS = 'Obj1,Obj2,Obj3,Struct,Fmt,Note,CellImg'
        $env:PRINT_PREFIX = 'mx-uni'
        $env:PRINT_PAGES_JSON = 'print-matrix-uni-pages.json'
        Nd @((Join-Path $root 'tools\capture_print_pages.js'))
    } else {
        Step '5/6' '跳过 Univer 采集（-SkipUniver）'
    }
} else {
    Step '1-5/6' '跳过样本与页图重建（-SkipSample），直接用现有页图'
}

Step '6/6' '判定 → 对照图 → 前端清单'
Py @((Join-Path $root 'tools\build_print_matrix_verdict.py'))
Py @((Join-Path $root 'tools\compose_print_matrix.py'))

$secs = [int]((Get-Date) - $t0).TotalSeconds
Write-Host ''
Write-Host "完成，用时 ${secs}s" -ForegroundColor Green
Write-Host '判定表（改判定改这里）：out\data\print-matrix-items.json'
Write-Host '复核页：            打印元素矩阵.html（对比台顶栏「元素矩阵 21 项 ⇗」进入）'
Write-Host '报告取数：          out/data/print-matrix-verdict.json（禁止手写数字）'
