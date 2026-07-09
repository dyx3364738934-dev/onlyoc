# 同步插件文件到 OnlyOffice 加载目录
# OnlyOffice 桌面版把插件复制到 sdkjs-plugins\<GUID>\，改源文件不会自动同步
# 用法：改完 code.js 后运行此脚本，再重启 OnlyOffice
$src = "C:\Users\33647\Desktop\大宗\ai-bridge-plugin"
$guid = "{a1e7f3c2-9b4d-4e8a-b6f5-1d2c3b4a5e6f}"
$dst = "$env:LOCALAPPDATA\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\$guid"

if (-not (Test-Path $dst)) {
  Write-Host "目标目录不存在: $dst" -ForegroundColor Red
  Write-Host "OnlyOffice 可能未安装此插件" -ForegroundColor Red
  exit 1
}

# 检查 OnlyOffice 是否在运行
$proc = Get-Process -Name "DesktopEditors" -ErrorAction SilentlyContinue
if ($proc) {
  Write-Host "警告: OnlyOffice 正在运行 (PID: $($proc.Id -join ', '))" -ForegroundColor Yellow
  Write-Host "建议先关闭 OnlyOffice 再同步，否则文件可能被锁" -ForegroundColor Yellow
  $ans = Read-Host "继续? (y/N)"
  if ($ans -ne "y") { exit 0 }
}

# 只同步插件运行所需文件（排除 Python 桥、日志、快照等）
$items = @("index.html", "config.json", "style_presets.json", "scripts", "resources")
foreach ($item in $items) {
  $from = Join-Path $src $item
  $to = Join-Path $dst $item
  if (Test-Path $from) {
    if (Test-Path $to -PathType Container) {
      Remove-Item $to -Recurse -Force
    }
    Copy-Item -Path $from -Destination $to -Recurse -Force
    Write-Host "已同步: $item" -ForegroundColor Green
  }
}

# 验证 code.js 一致
$codeSrc = Join-Path $src "scripts\code.js"
$codeDst = Join-Path $dst "scripts\code.js"
$h1 = (Get-FileHash $codeSrc -Algorithm MD5).Hash
$h2 = (Get-FileHash $codeDst -Algorithm MD5).Hash
Write-Host ""
Write-Host "=== 验证 ===" -ForegroundColor Cyan
if ($h1 -eq $h2) {
  Write-Host "code.js MD5 一致，同步成功" -ForegroundColor Green
} else {
  Write-Host "code.js MD5 不一致，同步失败" -ForegroundColor Red
  exit 1
}
Write-Host ""
Write-Host "现在重启 OnlyOffice 即可加载新代码" -ForegroundColor Cyan
