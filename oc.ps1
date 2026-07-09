#!/usr/bin/env pwsh
# onlyoc 工具调用包装
# 用法: oc <工具名> [参数JSON或@文件]
# 示例: oc get_used_range '{}'
#       oc get_range '{"range":"A1:C3"}'
#       oc set_range '{"range":"A5","data":[["写","入"]]}'
#       oc insert_table '@params.json'   # 长参数写文件
param(
  [Parameter(Mandatory=$true, Position=0)]
  [string]$Tool,
  [Parameter(Position=1)]
  [string]$Params = '{}'
)

# 支持 @file 从文件读参数（长 JSON 用）
if ($Params.StartsWith('@')) {
  $Params = Get-Content $Params.Substring(1) -Raw
}

$body = @{ tool = $Tool; params = ($Params | ConvertFrom-Json) } | ConvertTo-Json -Depth 10 -Compress

try {
  $r = Invoke-WebRequest -Uri "http://localhost:8766/execute" -Method POST -Body $body -ContentType "application/json" -UseBasicParsing -TimeoutSec 30
  $r.Content
} catch {
  Write-Output ("ERROR: " + $_)
}
