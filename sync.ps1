<#
.SYNOPSIS
    一键同步「证书/奖状速打」仓库到 Gitee 与 GitHub。

.DESCRIPTION
    1) 可选：把工作区改动提交上去（-Message 给提交说明；不给就只推送已有提交）。
    2) 先推 Gitee（origin），再推 GitHub（github）。
    3) 推 GitHub 时若遇到连不上 / Connection was reset（github.com 被解析到不可用 IP），
       会自动挑一个当前可达的 GitHub 入口 IP，临时写进 hosts 推送，推完立刻还原 hosts。
       脚本退出前一定会还原 hosts，即使推送失败或被中断。

.PARAMETER Message
    给定时执行 git add -A + git commit -m <Message>；不给则跳过提交。

.PARAMETER SkipGitee
    跳过 Gitee。

.PARAMETER SkipGitHub
    跳过 GitHub。

.PARAMETER NoHostsFix
    禁止改写 hosts（只做常规重试）。适合没有管理员权限、或不想动系统文件时使用。

.EXAMPLE
    .\sync.ps1
    只把当前已有提交推到两端。

.EXAMPLE
    .\sync.ps1 -Message "更新 dist 打包产物"
    先提交工作区改动，再推两端。

.NOTES
    GitHub 单文件上限 100 MB、>50 MB 会告警；dist 里的 zip 接近上限，版本再大会推不上去，
    届时改用 GitHub Releases / Gitee 附件。
#>
[CmdletBinding()]
param(
    [string]$Message,
    [switch]$SkipGitee,
    [switch]$SkipGitHub,
    [switch]$NoHostsFix
)

$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot

$GiteeRemote  = 'origin'
$GitHubRemote = 'github'
$Branch       = 'master'

# 常用的 GitHub 入口 IP：DNS 返回的地址不通时，按顺序挑一个能连上的
$GitHubIPs = @('20.205.243.166', '20.27.177.113', '140.82.112.3', '140.82.113.3')

function Write-Step([string]$Text) { Write-Host ("`n=== " + $Text + " ===") -ForegroundColor Cyan }
function Test-Tcp([string]$HostName, [int]$Port = 443, [int]$TimeoutMs = 3000) {
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $task = $client.ConnectAsync($HostName, $Port)
        if ($task.Wait($TimeoutMs) -and $client.Connected) { return $true }
        return $false
    } catch { return $false } finally { $client.Dispose() }
}

function Invoke-Push([string]$Remote, [int]$Tries = 3) {
    $last = $null
    for ($i = 1; $i -le $Tries; $i++) {
        $last = & git push $Remote $Branch 2>&1
        if ($LASTEXITCODE -eq 0) { return @{ Ok = $true; Output = $last } }
        if (($last | Out-String) -match 'up-to-date') { return @{ Ok = $true; Output = $last } }
        if ($i -lt $Tries) { Start-Sleep -Seconds 4 }
    }
    return @{ Ok = $false; Output = $last }
}

function Test-GitHubPushFailure($Output) {
    return (($Output | Out-String) -match 'Could not connect|Connection was reset|Recv failure|RPC failed|remote end hung up|Failed to connect')
}

# ---------- 0. 前置检查 ----------
Write-Step "仓库与分支"
git rev-parse --is-inside-work-tree | Out-Null
$current = (git rev-parse --abbrev-ref HEAD).Trim()
if ($current -ne $Branch) {
    Write-Host "当前分支是 $current，脚本按 $Branch 推送；如需改分支请编辑脚本顶部 `$Branch。" -ForegroundColor Yellow
    $Branch = $current
}
git remote | Out-Null
git config http.postBuffer 524288000   # 大文件推送留足缓冲

# ---------- 1. 可选提交 ----------
if ($Message) {
    Write-Step "提交工作区改动"
    git add -A
    $staged = git diff --cached --name-only
    if ($staged) {
        git commit -m $Message | Select-Object -Last 3
    } else {
        Write-Host "没有需要提交的改动，跳过提交。" -ForegroundColor Yellow
    }
} else {
    $dirty = git status --porcelain
    if ($dirty) {
        Write-Host "工作区还有未提交的改动（未给 -Message，本次不提交，只推送已有提交）。" -ForegroundColor Yellow
    }
}

$head = (git rev-parse --short HEAD).Trim()
Write-Host "本地 HEAD：$head"

# ---------- 2. Gitee ----------
$resultGitee = 'skipped'
if (-not $SkipGitee) {
    Write-Step "推送 Gitee（$GiteeRemote）"
    $r = Invoke-Push $GiteeRemote 3
    $r.Output | Select-Object -Last 3
    $resultGitee = if ($r.Ok) { 'ok' } else { 'failed' }
}

# ---------- 3. GitHub ----------
$resultGitHub = 'skipped'
if (-not $SkipGitHub) {
    Write-Step "推送 GitHub（$GitHubRemote）"
    $r = Invoke-Push $GitHubRemote 2
    if (-not $r.Ok -and (Test-GitHubPushFailure $r.Output) -and -not $NoHostsFix) {
        Write-Host "`n直连失败，进入 IP 兜底：临时改写 hosts 后重试（结束后自动还原）。" -ForegroundColor Yellow

        $hostsPath = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
        $backup    = Join-Path $env:TEMP 'hosts.bak_certisync'
        $marker    = '# certisync-begin'

        try {
            Copy-Item -LiteralPath $hostsPath -Destination $backup -Force
        } catch {
            Write-Host "无法备份 hosts（可能没有管理员权限）：$($_.Exception.Message)" -ForegroundColor Red
            Write-Host "请用管理员身份重跑，或加 -NoHostsFix 只做常规重试。" -ForegroundColor Red
            $resultGitHub = 'failed'
        }

        if ($resultGitHub -ne 'failed') {
            try {
                foreach ($ip in $GitHubIPs) {
                    if (-not (Test-Tcp $ip 443 3000)) {
                        Write-Host "  $ip 不可达，换下一个" -ForegroundColor DarkGray
                        continue
                    }
                    Write-Host "  使用 $ip 作为 github.com 入口" -ForegroundColor Yellow
                    $content = Get-Content -LiteralPath $hostsPath -Raw
                    # 先去掉上一轮的条目，再写入本轮
                    $content = $content -replace "(?s)\r?\n# certisync-begin.*?# certisync-end\r?\n", "`r`n"
                    Set-Content -LiteralPath $hostsPath -Value $content -NoNewline
                    Add-Content -LiteralPath $hostsPath -Value "`r`n# certisync-begin`r`n$ip github.com`r`n# certisync-end`r`n"
                    ipconfig /flushdns | Out-Null

                    $r = Invoke-Push $GitHubRemote 2
                    if ($r.Ok) { break }
                    if (-not (Test-GitHubPushFailure $r.Output)) { break }   # 不是网络问题，别再换 IP
                }
            } finally {
                try {
                    Copy-Item -LiteralPath $backup -Destination $hostsPath -Force
                    ipconfig /flushdns | Out-Null
                    Write-Host "hosts 已还原（certisync 条目：" + [bool]((Get-Content -LiteralPath $hostsPath -Raw) -match 'certisync') + "）" -ForegroundColor DarkGray
                } catch {
                    Write-Host "hosts 还原失败，请手动恢复备份：$backup" -ForegroundColor Red
                }
            }
        }
        if ($r) { $r.Output | Select-Object -Last 4 }
        $resultGitHub = if ($r -and $r.Ok) { 'ok' } else { 'failed' }
    } elseif ($r.Ok) {
        $r.Output | Select-Object -Last 3
        $resultGitHub = 'ok'
    } else {
        $r.Output | Select-Object -Last 4
        $resultGitHub = 'failed'
    }
}

# ---------- 4. 汇总 ----------
Write-Step "汇总"
Write-Host ("本地 HEAD : " + $head)
Write-Host ("Gitee     : " + $resultGitee)
Write-Host ("GitHub    : " + $resultGitHub)

if ($resultGitee -eq 'failed' -or $resultGitHub -eq 'failed') {
    Write-Host "`n有远端推送失败；Gitee 侧可稍后重跑，GitHub 侧多半是网络，可在网络好时重跑本脚本。" -ForegroundColor Red
    exit 1
}
Write-Host "`n两端均已同步。" -ForegroundColor Green
exit 0
