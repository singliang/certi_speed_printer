# -*- coding: utf-8 -*-
<#
证书/奖状速打（CertiSpeed）开发环境安装脚本

统一用 Python 3.12（默认 D:\Python\Python312\python.exe），做四件事：
  1. 在项目目录创建 .venv 虚拟环境（已存在就复用，不重装）
  2. 检查 pip 是否可用（不可用自动 ensurepip 修复）
  3. 按 requirements.txt 安装依赖（openpyxl / python-docx / pywin32 / xlrd / pymupdf / pyinstaller）
  4. 装完做依赖导入检查，并跑一次 main.py --selftest 自检

用法（在本目录执行）：
  powershell -ExecutionPolicy Bypass -File setup_env.ps1
  powershell -ExecutionPolicy Bypass -File setup_env.ps1 -PythonPath "D:\Python\Python312\python.exe"
  powershell -ExecutionPolicy Bypass -File setup_env.ps1 -Recreate            # 删掉旧 .venv 重装
  powershell -ExecutionPolicy Bypass -File setup_env.ps1 -IndexUrl "https://pypi.tuna.tsinghua.edu.cn/simple"
  powershell -ExecutionPolicy Bypass -File setup_env.ps1 -UpgradePip          # 顺手把 pip 升到最新
#>
param(
    [string]$PythonPath = "",
    [switch]$Recreate,
    [switch]$SkipSelfTest,
    [switch]$UpgradePip,
    [string]$IndexUrl = ""
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Definition
Set-Location -LiteralPath $root
$venvDir = Join-Path $root ".venv"
$venvPy = Join-Path $venvDir "Scripts\python.exe"
$pipArgs = @()
if ($IndexUrl) { $pipArgs = @("-i", $IndexUrl) }

function Step($text) { Write-Host ""; Write-Host "== $text ==" -ForegroundColor Cyan }
function Fail($text) { Write-Host "× $text" -ForegroundColor Red; exit 1 }

# ---------------------------------------------------------------- 1. 选解释器
function Find-BasePython {
    if ($PythonPath) {
        if (-not (Test-Path -LiteralPath $PythonPath)) { Fail "指定的解释器不存在：$PythonPath" }
        $ver = & $PythonPath -c "import sys; print('%d.%d' % sys.version_info[:2])" 2>$null
        if ($ver -ne "3.12") {
            Write-Host "! 指定的解释器是 Python $ver，本项目统一用 3.12（依赖与打包结果可复现）。" -ForegroundColor Yellow
        }
        return @{ Exe = $PythonPath; Args = @() }
    }
    # 统一用 Python 3.12：先本机既有 3.12，再 py 启动器；其它版本一概不用
    $candidates = @(
        "D:\Python\Python312\python.exe",
        "D:\python\python3.12\python.exe",
        (Join-Path $env:LOCALAPPDATA "Programs\Python\Python312\python.exe"),
        "C:\Python312\python.exe",
        "C:\Program Files\Python312\python.exe"
    )
    foreach ($exe in $candidates) {
        if (-not ($exe -and (Test-Path -LiteralPath $exe))) { continue }
        $ver = & $exe -c "import sys; print('%d.%d' % sys.version_info[:2])" 2>$null
        if ($ver -eq "3.12") { return @{ Exe = $exe; Args = @() } }
    }
    $launcher = Get-Command py -ErrorAction SilentlyContinue
    if ($launcher) {
        & $launcher.Source -3.12 -c "import sys" 2>$null
        if ($LASTEXITCODE -eq 0) { return @{ Exe = $launcher.Source; Args = @("-3.12") } }
    }
    Fail "没找到 Python 3.12。请先安装 Python 3.12（默认路径 D:\Python\Python312\），或用 -PythonPath 指定 3.12 的 python.exe。"
}

# ---------------------------------------------------------------- 2. 建虚拟环境
$create = $true
if (Test-Path -LiteralPath $venvPy) {
    if ($Recreate) {
        Step "删除旧虚拟环境"
        Remove-Item -LiteralPath $venvDir -Recurse -Force
        Write-Host "已删除：$venvDir"
    } else {
        $create = $false
        Write-Host "已存在虚拟环境，直接复用：$venvDir" -ForegroundColor Yellow
        Write-Host "（想彻底重装请加 -Recreate）"
    }
}

if ($create) {
    $base = Find-BasePython
    Step "创建虚拟环境 .venv（$($base.Exe) $($base.Args -join ' ')）"
    $venvArgs = @($base.Args) + @("-m", "venv", $venvDir)
    & $base.Exe @venvArgs
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $venvPy)) {
        Fail "创建虚拟环境失败，请确认上面打印的 Python 可用。"
    }
}

Step "Python 版本"
& $venvPy -c "import sys; print(sys.version)"
$pyVer = & $venvPy -c "import sys; print('%d.%d' % sys.version_info[:2])"
if ($PythonPath -and $pyVer -ne "3.12") {
    Write-Host "! 按 -PythonPath 用了 Python $pyVer（非 3.12）：依赖与打包结果可能与本机既有环境不一致。" -ForegroundColor Yellow
} elseif ($pyVer -ne "3.12") {
    Fail "当前虚拟环境是 Python $pyVer，本项目统一用 3.12。请加 -Recreate 用 3.12 重建。"
}

# ---------------------------------------------------------------- 3. 装依赖
Step "检查 pip"
& $venvPy -m pip --version
if ($LASTEXITCODE -ne 0) {
    Write-Host "! pip 不可用，尝试用 ensurepip 修复…" -ForegroundColor Yellow
    & $venvPy -m ensurepip --upgrade
    if ($LASTEXITCODE -ne 0) {
        Fail "pip 不可用且自动修复失败，请加 -Recreate 重建虚拟环境后重跑。"
    }
}
if ($UpgradePip) {
    Step "升级 pip（可选）"
    & $venvPy -m pip install --upgrade pip @pipArgs
    if ($LASTEXITCODE -ne 0) {
        Write-Host "! pip 没升级成功（多为 pip.exe 被杀毒/其它进程占用），继续用现有 pip 装依赖。" -ForegroundColor Yellow
    }
}

Step "安装依赖 requirements.txt"
& $venvPy -m pip install -r (Join-Path $root "requirements.txt") @pipArgs
if ($LASTEXITCODE -ne 0) {
    Fail "依赖安装失败：检查网络/代理，或加 -IndexUrl 换国内镜像后重跑。"
}

# ---------------------------------------------------------------- 4. 验证
Step "依赖导入检查"
# 注意：这段脚本会被管道送进 python，只用英文输出，避免控制台编码把中文打成问号
$check = @'
import sys, warnings
warnings.simplefilter("ignore")
need = [("tkinter", "ui"), ("openpyxl", "xlsx"), ("xlrd", "xls"),
        ("docx", "word"), ("fitz", "pdf preview"), ("win32com.client", "wps/word com")]
bad = []
for name, desc in need:
    try:
        __import__(name)
    except Exception as exc:
        bad.append("%s (%s): %s" % (name, desc, exc))
if bad:
    print("MISSING DEPENDENCIES:")
    for item in bad:
        print("  - " + item)
    sys.exit(1)
print("OK: all dependencies importable")
'@
$check | & $venvPy -
if ($LASTEXITCODE -ne 0) { Fail "依赖不完整，请重跑本脚本。" }

if (-not $SkipSelfTest) {
    Step "运行程序自检（main.py --selftest）"
    & $venvPy main.py --selftest
    if ($LASTEXITCODE -ne 0) {
        Write-Host "自检未全部通过，详细报告见 %TEMP%\cert_app_selftest.txt" -ForegroundColor Yellow
    }
}

Write-Host ""
Write-Host "安装完成。" -ForegroundColor Green
Write-Host "  运行程序：.venv\Scripts\python.exe main.py"
Write-Host "  跑自检  ：.venv\Scripts\python.exe main.py --selftest"
Write-Host "  打包 EXE：.venv\Scripts\pyinstaller.exe build.spec --noconfirm"
Write-Host "  虚拟环境：$venvDir"
exit 0
