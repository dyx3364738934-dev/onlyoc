# onlyoc skill 安装脚本
# 把仓库里的 skills/onlyoc/SKILL.md 复制到 opencode 的 skill 目录
# 用法：.\install-skill.ps1
#
# 这是「按需调用 + skill 懒加载」架构的一部分 -- SKILL.md 是命令的完整参数文档，
# AI agent 调用 onlyoc 命令前通过 skill 工具按需加载，不用把 58 个命令全注入 context
# （省 ~2000 token/轮）。
#
# 当前只适配 opencode（路径 ~/.config/opencode/skills/onlyoc/）。其他 MCP 客户端
# （Cursor / Claude Code 等）直接读仓库 skills/onlyoc/SKILL.md 或 README 的「工具列表」段。

$ErrorActionPreference = "Stop"

$src = Join-Path $PSScriptRoot "skills\onlyoc\SKILL.md"
$dstDir = Join-Path $env:USERPROFILE ".config\opencode\skills\onlyoc"
$dst = Join-Path $dstDir "SKILL.md"

# 检查源文件
if (-not (Test-Path $src)) {
  Write-Host "源文件不存在: $src" -ForegroundColor Red
  Write-Host "请确认仓库完整，skills/onlyoc/SKILL.md 应随仓库分发" -ForegroundColor Red
  exit 1
}

# 目标目录不存在就创建
if (-not (Test-Path $dstDir)) {
  Write-Host "创建目录: $dstDir" -ForegroundColor Cyan
  New-Item -ItemType Directory -Path $dstDir -Force | Out-Null
}

# 复制
Copy-Item -Path $src -Destination $dst -Force
Write-Host "已安装 SKILL.md -> $dst" -ForegroundColor Green

# 验证 MD5 一致
$h1 = (Get-FileHash $src -Algorithm MD5).Hash
$h2 = (Get-FileHash $dst -Algorithm MD5).Hash
if ($h1 -eq $h2) {
  Write-Host "MD5 一致，安装成功" -ForegroundColor Green
} else {
  Write-Host "MD5 不一致，安装异常" -ForegroundColor Red
  exit 1
}

Write-Host ""
Write-Host "下一步：" -ForegroundColor Cyan
Write-Host "1. 重启 opencode，让它加载新的 SKILL.md"
Write-Host "2. AI agent 调 onlyoc 命令时会自动通过 skill 工具按需加载命令文档"
Write-Host "3. 改 SKILL.md 后重跑此脚本即可更新"