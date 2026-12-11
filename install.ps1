# docx-for-ai-agents installer (Windows PowerShell)
#
# 自动检测本机的 AI 工具，把文档处理规范装到对应位置。
# 用法（在 PowerShell 中）：
#   irm https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main/install.ps1 | iex
#
# 全部内容只是纯文本文件，不执行任何仓库代码。

$ErrorActionPreference = 'Stop'

$Base     = 'https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main'
$AgentsMd = "$Base/AGENTS.md"
$SkillMd  = "$Base/skill/SKILL.md"
$GuideMd  = "$Base/skill/references/full-guide.md"

function Get-File($Url, $Dest) {
    $dir = Split-Path -Parent $Dest
    if ($dir -and -not (Test-Path $dir)) {
        New-Item -ItemType Directory -Force -Path $dir | Out-Null
    }
    Invoke-WebRequest -Uri $Url -OutFile $Dest -UseBasicParsing
}

$installed = $false

# --- dsh ------------------------------------------------------------------
$dshHome = if ($env:DSH_HOME) { $env:DSH_HOME } else { Join-Path $HOME '.dsh' }
if (Test-Path $dshHome) {
    $target = Join-Path $dshHome 'AGENTS.md'
    Get-File $AgentsMd $target
    Write-Host "OK  dsh         -> $target"
    $installed = $true
}

# --- Codex ----------------------------------------------------------------
$codexHome = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $HOME '.codex' }
if (Test-Path $codexHome) {
    $target = Join-Path $codexHome 'AGENTS.md'
    Get-File $AgentsMd $target
    Write-Host "OK  Codex       -> $target"
    $installed = $true
}

# --- Claude Code ----------------------------------------------------------
$claudeHome = Join-Path $HOME '.claude'
if (Test-Path $claudeHome) {
    $skillDir = Join-Path $claudeHome 'skills\docx-handbook'
    Get-File $SkillMd (Join-Path $skillDir 'SKILL.md')
    Get-File $GuideMd (Join-Path $skillDir 'references\full-guide.md')
    Write-Host "OK  Claude Code -> $skillDir"
    $installed = $true
}

# --- 兜底 -----------------------------------------------------------------
if (-not $installed) {
    Get-File $AgentsMd (Join-Path (Get-Location) 'AGENTS.md')
    Write-Host "OK  未检测到已知 AI 工具，已放到当前目录：$(Get-Location)\AGENTS.md"
    Write-Host "    把这个文件放进你所用工具的项目根目录，或直接贴进对话。"
}

Write-Host ""
Write-Host "完成。做 docx 相关任务时，工具会自动加载规范。"
Write-Host "详细内容：https://github.com/gehuhu/docx-for-ai-agents"
