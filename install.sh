#!/usr/bin/env bash
# docx-for-ai-agents installer
#
# 自动检测本机的 AI 工具，把文档处理规范装到对应位置。
# 用法：
#   curl -fsSL https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main/install.sh | bash
#
# 全部内容只是纯文本文件，不执行任何仓库代码。

set -euo pipefail

BASE="https://gcore.jsdelivr.net/gh/gehuhu/docx-for-ai-agents@main"
AGENTS_URL="$BASE/AGENTS.md"
SKILL_URL="$BASE/skill/SKILL.md"
GUIDE_URL="$BASE/skill/references/full-guide.md"

command -v curl >/dev/null 2>&1 || {
    echo "需要 curl。请先安装 curl 后重试。" >&2
    exit 1
}

fetch() {
    curl -fsSL --retry 3 --connect-timeout 15 "$1" -o "$2"
}

installed=0

# --- dsh：读 $DSH_HOME/AGENTS.md（全局） -----------------------------------
if [ -d "${DSH_HOME:-$HOME/.dsh}" ]; then
    target="${DSH_HOME:-$HOME/.dsh}/AGENTS.md"
    fetch "$AGENTS_URL" "$target"
    echo "✓ dsh         -> $target"
    installed=1
fi

# --- Codex：读 $CODEX_HOME/AGENTS.md ---------------------------------------
if [ -d "${CODEX_HOME:-$HOME/.codex}" ]; then
    target="${CODEX_HOME:-$HOME/.codex}/AGENTS.md"
    fetch "$AGENTS_URL" "$target"
    echo "✓ Codex       -> $target"
    installed=1
fi

# --- Claude Code：技能目录 ------------------------------------------------
if [ -d "$HOME/.claude" ]; then
    skill_dir="$HOME/.claude/skills/docx-handbook"
    mkdir -p "$skill_dir/references"
    fetch "$SKILL_URL" "$skill_dir/SKILL.md"
    fetch "$GUIDE_URL" "$skill_dir/references/full-guide.md"
    echo "✓ Claude Code -> $skill_dir"
    installed=1
fi

# --- 都没检测到：放到当前目录，仍可手动使用 -------------------------------
if [ "$installed" -eq 0 ]; then
    fetch "$AGENTS_URL" "./AGENTS.md"
    echo "✓ 未检测到已知 AI 工具，已放到当前目录：$(pwd)/AGENTS.md"
    echo "  把这个文件放进你所用工具的项目根目录，或直接贴进对话。"
fi

echo
echo "完成。做 docx 相关任务时，工具会自动加载规范。"
echo "详细内容：https://github.com/gehuhu/docx-for-ai-agents"
