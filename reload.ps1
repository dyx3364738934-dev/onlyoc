# onlyoc 自动重载脚本
# 用法：reload.ps1 [-File "文件路径"]
# 功能：同步 code.js -> 优雅关闭 OnlyOffice（弹保存提示）-> 重新打开文件（插件自动启动）
param(
  [string]$File = ""
)

# 用 $PSScriptRoot 自动定位仓库根目录（脚本所在目录），不硬编码路径
$pluginSrc = $PSScriptRoot
$ooExe = "C:\Program Files\ONLYOFFICE\DesktopEditors\DesktopEditors.exe"

# 1. 语法检查 code.js + bridge.py
Write-Host "1. 语法检查..." -ForegroundColor Cyan
$nodeCmd = Get-Command node -ErrorAction SilentlyContinue
if ($nodeCmd) {
  node --check "$pluginSrc\scripts\code.js"
  if ($LASTEXITCODE -ne 0) { Write-Host "code.js 语法错误" -ForegroundColor Red; exit 1 }
} else {
  Write-Host "   跳过 code.js 语法检查（未安装 Node.js，可选依赖）" -ForegroundColor Yellow
}
python -c "import py_compile; py_compile.compile(r'$pluginSrc\bridge.py', doraise=True)"
if ($LASTEXITCODE -ne 0) { Write-Host "bridge.py 语法错误" -ForegroundColor Red; exit 1 }
Write-Host "   语法 OK" -ForegroundColor Green

# 2. 同步文件到 OnlyOffice 加载目录
Write-Host "2. 同步插件文件..." -ForegroundColor Cyan
& "$pluginSrc\sync.ps1" | Where-Object { $_ -match "已同步|MD5" }

# 3. 记录当前打开的文件（如果没指定 -File，从窗口标题推断）
if (-not $File) {
  $proc = Get-Process | Where-Object { $_.Path -ne $null -and $_.Path -like "*ONLYOFFICE*" -and $_.MainWindowTitle -ne "" } | Select-Object -First 1
  if ($proc) {
    # 窗口标题格式："文件名.ext - ONLYOFFICE"
    $title = $proc.MainWindowTitle -replace '\s*-\s*ONLYOFFICE\s*$', ''
    # 在常见目录找这个文件
    $found = Get-ChildItem "$env:USERPROFILE\Downloads" -Filter $title -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $found) {
      $found = Get-ChildItem "$env:USERPROFILE\Desktop" -Filter $title -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if ($found) { $File = $found.FullName }
  }
}

# 4. 优雅关闭 OnlyOffice（发 WM_CLOSE，有未保存修改时弹保存提示）
Write-Host "3. 关闭 OnlyOffice（优雅关闭，有未保存修改会弹提示）..." -ForegroundColor Cyan
$procs = Get-Process | Where-Object { $_.Path -ne $null -and $_.Path -like "*ONLYOFFICE*" }
if ($procs) {
  foreach ($p in $procs) { [void]$p.CloseMainWindow() }
  # 等最多 15 秒（弹了保存提示的话，用户需要时间选）
  $deadline = (Get-Date).AddSeconds(15)
  while ((Get-Date) -lt $deadline) {
    $still = Get-Process | Where-Object { $_.Path -ne $null -and $_.Path -like "*ONLYOFFICE*" }
    if (-not $still) { break }
    Start-Sleep -Milliseconds 500
  }
  $still = Get-Process | Where-Object { $_.Path -ne $null -and $_.Path -like "*ONLYOFFICE*" }
  if ($still) {
    Write-Host "   OnlyOffice 未关闭 -- 可能在弹保存提示等你选，或你选了取消" -ForegroundColor Yellow
    Write-Host "   处理完后重新运行 reload.ps1" -ForegroundColor Yellow
    exit 1
  }
  Write-Host "   已关闭" -ForegroundColor Green
} else {
  Write-Host "   OnlyOffice 未运行" -ForegroundColor Yellow
}

# 5. 重新打开文件（如果有）
if ($File -and (Test-Path $File)) {
  Write-Host "4. 重新打开: $File" -ForegroundColor Cyan
  Start-Process -FilePath $ooExe -ArgumentList "--edit=`"$File`""
  Write-Host "   已启动，等 6 秒..." -ForegroundColor Green
  Start-Sleep -Seconds 6
  # 验证 onlyoc 连上
  try {
    $r = Invoke-RestMethod -Uri "http://localhost:8766/status" -Method Get -TimeoutSec 3
    if ($r.plugins_connected -gt 0) {
      Write-Host "5. onlyoc 已连接 (docs: $($r.plugins_connected))" -ForegroundColor Green
      $r.docs | ForEach-Object { Write-Host "   $($_.doc_id) | $($_.editor_type) | $($_.doc_name)" }
    } else {
      Write-Host "5. onlyoc 未连接（可能需要手动启动）" -ForegroundColor Yellow
    }
  } catch {
    Write-Host "5. bridge 不可达，请检查 bridge.py 是否在运行" -ForegroundColor Red
  }
} else {
  Write-Host "4. 未指定文件，请手动打开 OnlyOffice" -ForegroundColor Yellow
}
