# onlyoc

![OnlyOffice](https://img.shields.io/badge/OnlyOffice-DesktopEditors-red?logo=onlyoffice)
![Python](https://img.shields.io/badge/Python-3.12+-blue?logo=python&logoColor=white)
![MCP](https://img.shields.io/badge/MCP-stdio-orange?logo=modelcontextprotocol&logoColor=white)
![Platform](https://img.shields.io/badge/Platform-Windows-blue?logo=windows&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green)

> OnlyOffice 文档控制桥 -- 让外部 AI agent 实时读写 OnlyOffice 文档，取代 WPS + 解决内置 AI 读不到整篇的痛点。

## 是什么

`onlyoc` 是一个本地桥接系统，把 **OnlyOffice 桌面版** 和 **外部 AI agent**（如 opencode / Claude Code）连起来，让 AI 可以：

- 读文档全文 / 结构 / 表格 / 单元格 / 幻灯片
- 改文本 / 插入段落 / 查找替换 / 格式化
- 写 Excel 范围 / 改 PPT shape / 插图片
- **伪轮询**：监视文档变化，分时机分区域介入，不打断写作心流

核心设计：**1 个元工具包 31 个命令**，上下文只占 1 个 MCP 工具位。

## 架构

```
┌─────────────┐   WebSocket    ┌──────────┐   HTTP     ┌────────────┐   stdio    ┌──────────┐
│  OnlyOffice │  :8765         │          │  :8766     │            │            │          │
│  插件       │ ◄────────────► │ bridge.py│ ◄────────► │ mcp_server │ ◄────────► │ opencode │
│ (code.js)   │                │ +watcher │            │  (1 元工具) │            │   AI     │
└─────────────┘                │ +rules.py│            └────────────┘            └──────────┘
                               └──────────┘
                                     │
                                     ├─ get_context / ack_events（本地处理，不转发）
                                     └─ rules 引擎（事件队列 + 触发评估 + 伪轮询游标）
```

| 组件 | 文件 | 职责 |
|---|---|---|
| OnlyOffice 插件 | `scripts/code.js` `config.json` `index.html` | 侧边栏 UI，WebSocket 连桥，callCommand 调 sdkjs API |
| Python 桥 | `bridge.py` | WS server(:8765) 接插件 + HTTP server(:8766) 接 AI + watcher 监视文档 |
| 规则引擎 | `rules.py` `rules_config.json` | 事件队列 + 触发评估 + 伪轮询状态管理（独立可测） |
| MCP 适配层 | `mcp_server.py` | stdio MCP server，1 个元工具 `onlyoc_call` 包 31 命令 |
| Toast 通知 | `toast.ps1` | Win10 toast API，文档变化时弹通知 |
| Shell 包装 | `oc.ps1` | `oc <工具名> <参数JSON>` 命令行调用 |

## 安装

### 1. OnlyOffice 插件挂载

OnlyOffice 桌面版的插件目录在：

```
%LOCALAPPDATA%\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\
```

把 `config.json` 的 `guid` 对应的文件夹建好，把插件文件放进去：

```powershell
$pluginDir = "$env:LOCALAPPDATA\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\{a1e7f3c2-9b4d-4e8a-b6f5-1d2c3b4a5e6f}"
New-Item -ItemType Directory -Path "$pluginDir\scripts" -Force
New-Item -ItemType Directory -Path "$pluginDir\resources\img" -Force

Copy-Item config.json      "$pluginDir\"
Copy-Item index.html       "$pluginDir\"
Copy-Item scripts\code.js  "$pluginDir\scripts\"
Copy-Item resources\img\*  "$pluginDir\resources\img\"
```

重启 OnlyOffice，在「插件」标签页能看到 `onlyoc`，双击打开侧边栏。

### 2. Python 桥

```powershell
pip install websockets aiohttp
```

启动桥：

```powershell
python bridge.py
```

看到以下输出说明成功：

```
[bridge] WebSocket (plugin)  : ws://localhost:8765
[bridge] HTTP (AI agent)    : http://localhost:8766/execute
[bridge] watcher enabled    : True
[bridge] waiting for plugin...
```

在 OnlyOffice 打开任意文档，桥会打印 `[bridge] plugin connected`。

### 3. MCP server 接入 opencode

在 opencode 配置（`~/.config/opencode/opencode.jsonc`）加：

```jsonc
{
  "mcp": {
    "onlyoc": {
      "type": "local",
      "command": ["python", "C:\\path\\to\\ai-bridge-plugin\\mcp_server.py"],
      "enabled": true
    }
  }
}
```

重启 opencode，`/mcp` 看到 onlyoc 已连接即可。

## 工具列表（31 命令）

全部通过 `onlyoc_call(tool=<命令名>, params={...})` 调用。

### 基础
- `ping()` - 验证连接
- `get_doc_info()` - 文档信息
- `get_full_text()` - 全文
- `get_structure()` - 结构（段落/单元格/幻灯片）

### 伪轮询（rules 引擎本地处理）
- `get_context()` - 返回 `{doc_info, unread_events, action, has_more}`
  - `action.can_write` 决定能否写（3 触发：idle 3分钟 / 关键词 / 完成信号）
  - `action.safe_regions` 安全可写区域
  - `action.protected_region` 需避开的活跃区
  - `has_more=true` 继续轮询，`false` 可收尾
- `ack_events(event_ids=[], ack_all=false)` - 推进游标

### Word 文本
- `insert_text(text)`
- `insert_paragraph_at(text, index=0)`
- `search_text(text)`
- `replace_text(find, replace="", replace_all=true)`
- `delete_paragraph(index)`
- `update_paragraph(index, text)`
- `get_paragraph_format(index)`
- `set_paragraph_format(index, bold?, italic?, font_size?, align?, color?)`

### Word 表格
- `get_tables()` `get_table_data(table_index)` `insert_table(rows, position, index)`
- `update_cell(table_index, row, col, text)`
- `add_table_row/column` `delete_table_row/column`

### Excel
- `get_sheets()` `get_range(range)` `set_range(range, data)` `get_used_range()`

### PPT
- `get_slides()` `get_slide_content(slide_index)` `set_slide_text(slide_index, shape_index, text)` `add_slide(title?, text?)`

### 图片
- `insert_image_from_url(url, width=200, height=150)`

## 伪轮询工作流

AI 不能自主 `while True`，所以用「事件队列 + 游标」实现伪轮询：

```
用户叫 AI
  │
  ▼
AI 调 get_context  ◄── rules 引擎返回：文档状态 + 未读事件 + Action
  │
  ├─ action.can_write = true  → 可直接改文档
  ├─ action.can_write = false → 只能分析/建议
  ├─ has_more = true          → 处理完继续 get_context
  └─ has_more = false         → 收尾回复用户
  │
  ▼
AI 调写工具（如果 can_write）
  │
  ▼
AI 调 get_context 确认改动
  │
  ▼
AI 调 ack_events 推进游标
  │
  ▼
has_more? → 继续 / 收尾回复
```

### 三个写触发条件

1. **3 分钟无变化** - 用户停笔，安全窗口
2. **关键词指令** - 文档里出现 `@小雪` / `冬蕴雪` 等，用户主动喊改
3. **完成信号** - 段落末尾有句号 + 30s idle，暗示这段写完了

### 保护区

即使满足触发条件，如果操作落在用户最近活跃的区域（活跃段落 ± 2 段），仍只建议不改 -- 防止光标跳飞打断心流。

## 配置

`rules_config.json` 可热加载：

```jsonc
{
  "safe_window_seconds": 180,        // 3分钟无变化可写
  "active_region_radius": 2,         // 活跃区域半径
  "completion_idle_seconds": 30,     // 完成信号 idle
  "keywords": ["@小雪", "冬蕴雪", "小雪帮我", "小雪看看", "@ai", "小雪"],
  "completion_punctuation": ["。", "！", "？", "…", "\n\n"],
  "max_events": 50,
  "event_coalesce_seconds": 5
}
```

改这个文件，下个 watcher 周期自动生效，不用重启。

## 验证

```powershell
# 单元测试 rules 引擎
python test_rules.py

# HTTP 验证桥
curl -X POST http://localhost:8766/execute -H "Content-Type: application/json" -d '{"tool":"ping","params":{}}'

# 状态
curl http://localhost:8766/status
```

## 技术约束

- **OnlyOffice 桌面版不支持外部文件修改自动重载** - 所以走插件 callCommand API，不走文件改写
- **callCommand 会获取文档写锁** - 执行时用户击键排队，光标可能跳到操作位置
- **MCP 是请求-响应模型** - bridge 无法主动触发 AI，伪轮询是 AI 侧拉取
- **插件改 code.js 后必须重载** - 关文档重开 / 禁用启用 / 重启 OnlyOffice

## 依赖

- OnlyOffice DesktopEditors（桌面版）
- Python 3.12+
- `websockets` `aiohttp`（桥）
- `mcp` `httpx`（MCP server）
- Windows 10+（toast 通知用 Win10 API，其他平台需改 `toast.ps1`）

## License

MIT
