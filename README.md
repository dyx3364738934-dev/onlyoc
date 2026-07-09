# onlyoc

![OnlyOffice](https://img.shields.io/badge/OnlyOffice-DesktopEditors_9.3+-red?logo=onlyoffice)
![Python](https://img.shields.io/badge/Python-3.12+-blue?logo=python&logoColor=white)
![MCP](https://img.shields.io/badge/MCP-stdio-orange?logo=modelcontextprotocol&logoColor=white)
![Platform](https://img.shields.io/badge/Platform-Windows-blue?logo=windows&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green)

> OnlyOffice 文档控制桥 -- 让外部 AI agent 实时读写 OnlyOffice 文档（Word / Excel / PPT / PDF），取代 WPS + 解决内置 AI 读不到整篇的痛点。

## 是什么

`onlyoc` 是一个本地桥接系统，把 **OnlyOffice 桌面版** 和 **外部 AI agent**（如 opencode / Claude Code）连起来，让 AI 可以：

- **读**：文档全文 / 结构 / 表格 / 单元格 / 幻灯片 / 段落格式
- **写**：插入段落 / 查找替换 / 格式化（粗体斜体字号颜色对齐）/ 写 Excel / 改 PPT shape / 插图片表格
- **PDF**：定位插入图片、色块、文字（PDF API，pt 坐标系）
- **文件名识别**：`list_docs` 返回每个文档的真实文件名（如 "论文.pdf"），AI 不用猜
- **伪轮询**：监视文档变化，分时机分区域介入，不打断写作心流
- **自动重载**：改 `code.js` 后 `reload.ps1` 一键同步 + 重开 + 插件自启动

核心设计：**1 个元工具包 58 个命令**，上下文只占 1 个 MCP 工具位。

## 架构

```
┌─────────────┐   WebSocket    ┌──────────┐   HTTP     ┌────────────┐   stdio    ┌──────────┐
│  OnlyOffice │  :8765         │          │  :8766     │            │            │          │
│  插件       │ ◄────────────► │ bridge.py│ ◄────────► │ mcp_server │ ◄────────► │ opencode │
│ (code.js)   │  +hello 带     │ +watcher │            │  (1 元工具) │            │   AI     │
│  background  │  docName       │  +rules.py│            │  58 命令    │            │          │
└─────────────┘                └──────────┘            └────────────┘            └──────────┘
                                      │
                                      ├─ get_context / ack_events（本地处理，不转发）
                                      └─ rules 引擎（事件队列 + 触发评估 + 伪轮询游标）
```

| 组件 | 文件 | 职责 |
|---|---|---|
| OnlyOffice 插件 | `scripts/code.js` `config.json` `index.html` | background 类型自动启动，WS 连桥，callCommand 调 sdkjs API |
| Python 桥 | `bridge.py` | WS server(:8765) 接插件 + HTTP server(:8766) 接 AI + watcher 监视文档 |
| 规则引擎 | `rules.py` `rules_config.json` | 事件队列 + 触发评估 + 伪轮询状态管理（独立可测） |
| MCP 适配层 | `mcp_server.py` | stdio MCP server，1 个元工具 `onlyoc_call` 包 58 命令 |
| 开发工具 | `sync.ps1` `reload.ps1` | 同步插件到 OnlyOffice 加载目录 / 一键重载 |
| Toast 通知 | `toast.ps1` | Win10 toast API，文档变化时弹通知 |
| Shell 包装 | `oc.ps1` | `oc <工具名> <参数JSON>` 命令行调用 |

## 完整安装（零配置开发者向）

### 前置依赖

| 依赖 | 版本 | 说明 |
|---|---|---|
| OnlyOffice DesktopEditors | 9.3+（推荐 9.4） | PDF API 需要 9.3+ |
| Python | 3.12+ | 桥和 MCP server |
| Windows | 10+ | toast 通知用 Win10 API |
| opencode / Claude Code 等支持 MCP 的 AI 客户端 | 任意 | 可选，也可纯 HTTP 调用 |

### 步骤 1：克隆仓库

```powershell
git clone https://github.com/dyx3364738934-dev/onlyoc.git
cd onlyoc
```

### 步骤 2：安装 Python 依赖

```powershell
pip install websockets aiohttp mcp httpx
```

依赖说明：
- `websockets` `aiohttp` --桥（bridge.py）
- `mcp` `httpx` --MCP server（mcp_server.py）

### 步骤 3：挂载插件到 OnlyOffice

OnlyOffice 桌面版的插件目录在（Windows）：

```
%LOCALAPPDATA%\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\
```

**用 `sync.ps1` 一键同步**（推荐，改完代码也用它）：

```powershell
.\sync.ps1
```

`sync.ps1` 会把 `config.json` / `index.html` / `scripts/` / `resources/` / `style_presets.json` 复制到 OnlyOffice 的插件加载目录（按 `config.json` 里的 guid 建文件夹）。

或手动复制：

```powershell
$pluginDir = "$env:LOCALAPPDATA\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\{a1e7f3c2-9b4d-4e8a-b6f5-1d2c3b4a5e6f}"
New-Item -ItemType Directory -Path "$pluginDir\scripts" -Force
New-Item -ItemType Directory -Path "$pluginDir\resources\img" -Force

Copy-Item config.json      "$pluginDir\"
Copy-Item index.html       "$pluginDir\"
Copy-Item scripts\code.js  "$pluginDir\scripts\"
Copy-Item resources\img\*  "$pluginDir\resources\img\"
Copy-Item style_presets.json "$pluginDir\"
```

### 步骤 4：启动桥

```powershell
python bridge.py
```

看到以下输出说明成功：

```
[bridge] WebSocket (plugin)  : ws://localhost:8765
[bridge] HTTP (AI agent)    : http://localhost:8766/execute
[bridge] watcher enabled    : True
[bridge] waiting for plugins... (multi-doc mode)
```

> 桥不用手动启动 --配好 MCP server 后，`mcp_server.py` 会自动拉起 bridge（`CREATE_NEW_PROCESS_GROUP + CREATE_NO_WINDOW`，输出写入 `bridge.log`，启动 5s 超时后 stderr 提示 `check bridge.log`）。单独 `python bridge.py` 时输出到 console；排错以 `bridge.log` 为准。

### 步骤 5：打开 OnlyOffice 文档

打开任意 Word / Excel / PPT / PDF 文档，onlyoc 插件会**自动启动**（`config.json` 设了 `type: "background"`），桥打印：

```
[bridge] plugin connected: doc_1 (active=doc_1)
[watcher] started for doc_1
```

不用手动点插件图标。**设计意图**：onlyoc 是后台插件，用户视角看不到任何按钮，所有操作必须由 AI 通过 MCP 发起（`config.json` 的 `buttons: []` 和 `type: "background"` 决定）。侧边栏面板（`isVisual: true` + `isInsideMode: true`）可手动看连接状态和日志，但无任何手动触发按钮。

### 步骤 6：接 MCP server 到 AI 客户端

**opencode**（配置文件路径：`C:\Users\<你的用户名>\.config\opencode\opencode.jsonc`，即 `~/.config/opencode/opencode.jsonc`）：

```jsonc
{
  "mcp": {
    "onlyoc": {
      "type": "local",
      "command": ["python", "C:\\Users\\你的用户名\\Desktop\\onlyoc\\mcp_server.py"],
      "enabled": true
    }
  }
}
```

> 把 `command` 里的路径改成你**克隆仓库的实际路径**。JSON 里反斜杠要双写 `\\`（转义），或者用正斜杠 `/` 也行（Python 和 Windows 都认）。

> 如果 `opencode.jsonc` 不存在就新建。文件已有其他 MCP 配置时，把 `onlyoc` 加到 `mcp` 对象里即可，别覆盖整个文件。

重启 opencode，`/mcp` 看到 onlyoc 已连接即可。

**其他 MCP 客户端**：用 stdio 方式拉起 `mcp_server.py`，工具名 `onlyoc_call`。

### 步骤 7：安装 skill（按需加载命令文档）

onlyoc 采用「按需调用 + skill 懒加载」架构：`mcp_server.py` 的 `onlyoc_call` description 只暴露工具名 enum（58 个），不注入完整参数文档——AI agent 在调用前通过 skill 工具按需加载，省 ~2000 token/轮。

**当前 onlyoc skill 只适配 opencode**（路径：`~/.config/opencode/skills/onlyoc/SKILL.md`）。其他客户端（Cursor / Claude Code / 其他）暂不支持按需加载——需要完整命令参数请直接读 `skills/onlyoc/SKILL.md` 或本 README 的「工具列表」段。

`skills/onlyoc/SKILL.md` 随仓库分发。用 `install-skill.ps1` 一键复制：

```powershell
.\install-skill.ps1
```

输出示例：

```
已安装 SKILL.md -> C:\Users\<user>\.config\opencode\skills\onlyoc\SKILL.md
MD5 一致，安装成功
```

安装后**重启 opencode**，AI agent 调 onlyoc 命令时会自动通过 skill 工具按需加载。改 SKILL.md 后重跑此脚本即可更新。

### 步骤 8（可选）：纯 HTTP 调用

不用 MCP 也能调，直接 POST 到桥：

```powershell
# 注意：Windows PowerShell 5.1 里 curl 是 Invoke-WebRequest 的别名，
# 用 curl.exe 明确调用系统自带的真正 curl（Win10 1803+ 自带）
curl.exe -X POST http://localhost:8766/execute `
  -H "Content-Type: application/json" `
  -d '{"tool":"ping","params":{}}'
```

`oc.ps1` 提供命令行包装（无需 MCP，直接打 HTTP）。支持全部 58 个工具名（跟 `mcp_server.py` 的 `SUB_TOOLS` 一致）：

```powershell
.\oc.ps1 ping {}
.\oc.ps1 get_doc_info {}
.\oc.ps1 list_docs {}
.\oc.ps1 set_cell_format '{"address":"A1","bold":true,"fill_color":[255,0,0]}'
```

### 验证

```powershell
# 单元测试 rules 引擎
python test_rules.py

# 查状态
curl.exe http://localhost:8766/status

# 列文档（确认 doc_name 字段有文件名）
curl.exe -X POST http://localhost:8766/execute -H "Content-Type: application/json" -d '{"tool":"list_docs","params":{}}'
```

## 开发工作流（改 code.js 后重载）

改完 `scripts/code.js` 后：

```powershell
.\reload.ps1                    # 默认重开当前文档
.\reload.ps1 -File "C:\路径\文档.pdf"  # 指定重开
```

`reload.ps1` 自动完成：
1. 语法检查：`node --check code.js`（未装 Node.js 则跳过，只警告）+ `py_compile bridge.py`
2. `sync.ps1` 同步到 OnlyOffice 加载目录
3. 优雅关闭 OnlyOffice（`CloseMainWindow` 发 WM_CLOSE，有未保存修改会弹保存提示等你选）
4. `DesktopEditors.exe --edit="文件路径"` 命令行重开
5. 等 6 秒验证 onlyoc 自动连上

> ⚠️ 第 3 步是**优雅关闭**（不是强杀）：如果文档有未保存修改，OnlyOffice 会弹保存提示等你选。你选「保存」或「不保存」才会继续；选「取消」则 reload 中止，需要你手动处理完再跑一次。

## 工具列表（58 命令）

全部通过 `onlyoc_call(tool=<命令名>, params={...})` 调用。多文档时加 `doc_id` 参数指定（不传默认操作最近活跃文档）。

### 多文档
- `list_docs()` - 列出所有连接的文档，返回 `{doc_id, editor_type, doc_name, active, ...}`
  - `doc_name` 是真实文件名（如 "论文.pdf"），来源 `Asc.plugin.info.documentTitle`
  - AI 靠文件名区分多个文档，不用猜

### 风格预设
- `get_style_presets(preset?)` - 查 PPT 风格预设库（business_dark / academic_clean / warning_safety / tech_gradient / minimal_light / warm_earth）

### 基础
- `ping()` - 验证连接
- `get_doc_info()` - 文档信息（Word: 段落/表格数；Excel: sheet/used range；PPT: 幻灯片数）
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
- `insert_text(text)` - **追加到文档末尾**（用 `doc.Push`）
- `insert_paragraph_at(text, index=0, bold?, italic?, underline?, strikeout?, align?, font_size?, font_name?, color?, superscript?, subscript?)` - 定位插入，支持完整格式化
  - 定位用 `doc.AddElement(nPos, oElement)`（旧版误用了 InsertContent 第三参）
- `search_text(text)` - 搜索，返回匹配数和预览
- `replace_text(find, replace="", replace_all=true)` - 查找替换
- `delete_paragraph(index)` / `update_paragraph(index, text)`
- `get_paragraph_format(index)` - 读格式（bold/italic/underline/strikeout/fontSize/fontName/align/color）
- `set_paragraph_format(index, bold?, italic?, underline?, font_size?, align?, font_name?, color?)` - 改格式（仅 Word/PDF）

### Word 表格
- `get_tables()` `get_table_data(table_index)` `insert_table(rows, position="end"|"index", index=0)`
- `update_cell(table_index, row, col, text)`
- `add_table_row/column` `delete_table_row/column`

### Excel
- `get_sheets()` `get_range(range)` `set_range(range, data)` `get_used_range()`

### PPT
- `get_slides()` `get_slide_content(slide_index)`
- `set_slide_text(slide_index, shape_index, text, text_color?, font_size?, bold?, font_name?)`
- `add_slide(title?, text?, text_color="black", title_size=44, text_size=0)` - `text_size=0` 自动按行数缩字号
- `delete_slide(slide_index)` `reorder_slides(from, to)`
- `set_slide_background(slide_index=-1, type="solid"|"gradient", color=[r,g,b], color2?, alpha?=255)` - A4 全部/单页
- `set_slide_transition(slide_index=-1, effect="effectRandom", speed="fast")`
- `add_shape(slide_index=-1, shape_type="rect", width, height, x, y, fill_color?, stroke_color?, stroke_width=0, text?, text_color="black", font_size=18, bold=false, align="left", alpha?=255, font_name?, z_order?="front")`
  - **z_order=back 不生效**：OnlyOffice sdkjs 的 ApiDrawing 无 SetZOrder/MoveToBack 方法，返回 `zOrderNote` 标注

### 图片
- `insert_image_from_url(url, width=200, height=150, slide_index=-1, x?, y?, z_order?="front")` - width/height 为像素，PPT 支持 slide_index + x/y(EMU) 定位

### PDF（PDF API，pt 坐标系）
PDF 编辑器用独立的 `ApiPage.AddObject` 体系，不是 word API。坐标单位 **pt**（A4 = 595×842 pt），原点左上角，内部 ×12700 转 EMU。

- `add_pdf_image(page_index=-1, src, x, y, width, height)` - 定位插入图片
  - `src` 支持**本地路径**、URL、data URI
  - `page_index` -1=最后一页
- `add_pdf_shape(page_index=-1, shape_type="rect", x, y, width, height, fill_color?, stroke_color?, stroke_width?, text?, text_color?, font_size?, bold?, align?, font_name?, alpha?)` - 色块/形状，可带文字
- `add_pdf_text(page_index=-1, x, y, text, width?, font_size?, color?, bold?, italic?, align?, font_name?)` - 独立定位文字（透明 shape 承载）

> PDF 文字用 **RichParagraph + RichRun**（`Api.CreateRichParagraph()` / `Api.CreateRichRun()`），不是 word 的 `CreateParagraph` / `CreateRun`。shape 取内容用 `shape.GetContent()`（不是 `GetDocContent`）。

> ⚠️ `get_doc_info` / `get_full_text` / `get_structure` 在**复杂图文 PDF** 上会报错（PDF 版 ApiDocument 无 `GetAllParagraphs` 等 word 方法）。简单 PDF（纯文字）能用。读复杂 PDF 内容需要用 `page.GetText()`，暂未实现。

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

### 插件配置（`config.json`）

控制 OnlyOffice 插件如何加载和呈现。这是只读文档（`sync.ps1` 复制，Koko 设计过），大部分用户**不需要改**。字段说明：

| 字段 | 值 | 含义 |
|---|---|---|
| `name` | `"onlyoc"` | 插件名 |
| `guid` | `"asc.{a1e7f3c2-...}"` | OnlyOffice 加载目录名（`%LOCALAPPDATA%\ONLYOFFICE\DesktopEditors\data\sdkjs-plugins\<guid>\`） |
| `version` | `"0.1.0"` | 插件版本 |
| `variations[].type` | `"background"` | **后台插件**：OnlyOffice 打开文档时自动启动，不在插件列表显示图标 |
| `variations[].isVisual` | `true` | 插件有可见 UI（侧边栏面板 `index.html`，显示连接状态和日志） |
| `variations[].isInsideMode` | `true` | 面板在文档内（不是浮动窗） |
| `variations[].isModal` | `false` | 非模态（用户可继续操作文档） |
| `variations[].initDataType` | `"none"` | 无 init data（插件启动时不接收数据） |
| `variations[].buttons` | `[]` | **无按钮**：所有操作必须由 AI 通过 MCP 发起 |
| `variations[].EditorsSupport` | `["word","cell","slide","pdf"]` | 支持 4 种编辑器 |

> **设计要点**：`type: "background"` + `isVisual: true` + `buttons: []` 三者组合 = 自动启动、有侧边栏可见、无任何手动入口。这是 onlyoc 的核心定位——纯 AI 控制，不让用户通过插件界面手动操作（避免和 AI 操作冲突）。

### 规则引擎配置（`rules_config.json`）

控制伪轮询触发条件和事件合并行为。可热加载（改文件后下个 watcher 周期自动生效，不用重启）：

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

## 技术约束 / 已知限制

- **OnlyOffice 桌面版不支持外部文件修改自动重载** - 走插件 callCommand API，不走文件改写
- **callCommand 会获取文档写锁** - 执行时用户击键排队，光标可能跳到操作位置
- **MCP 是请求-响应模型** - bridge 无法主动触发 AI，伪轮询是 AI 侧拉取
- **插件改 code.js 后必须重载** - 用 `reload.ps1` 一键完成（同步 + 重开）
- **OnlyOffice 加载的是副本** - 源文件改了 OnlyOffice 不知道，必须 `sync.ps1` 同步到 `sdkjs-plugins\{guid}\`
- **z_order=back 不生效** - OnlyOffice sdkjs 的 ApiDrawing 无 SetZOrder API（PPT 和 PDF 都没有）
- **复杂图文 PDF 读取受限** - `get_doc_info` 等用 word API，复杂 PDF 要用 PDF API 的 `page.GetText()`
- **PDF 没有背景概念** - OnlyOffice PDF API 无 `SetBackground`，整页背景靠插入盖满的图片实现

## 已修复的核心 bug

详见 git log。关键修复：

### Word/通用
- `insert_text` 改用 `doc.Push`（原 `InsertContent` 插光标位置，不是末尾）
- `insert_paragraph_at` 定位插入改用 `doc.AddElement(nPos, oElement)`（原误用 `InsertContent` 第三参）
- `_SCOPE_KEYS` 手动清单改 `_usedScopeKeys` Set 自动收集（原漏 22 个 key）
- `runCommand` 的 `recalc` 死参数清理（原存了但 `_drainQueue` 硬编码 false）
- `Asc.scope` 跨 callCommand 残留防护（每命令前显式置空历史 key，`editorType` 例外）

### Excel（v26.7.9，14 个 sdkjs API 修正）

从 `sdkjs/cell/sdk-all.js` 反查真实 API 后的修正：

- **`get_cell_format`**：Bold/Italic/FontName/FontSize/Underline/Strikeout 是 ApiFont 方法不是 ApiRange 属性。改走 `range.GetCharacters(1, 1000).GetFont().GetXxx()` 路径
- **`get_merged_cells`**：`sheet.GetMergedCells()` 不存在，改遍历 `cell.MergeArea` property（地址含 `:` 判定是合并区域）
- **border**：`SetBorderTop/Right/Bottom/Left` 单边方法不存在，改用 `SetBorders(bordersIndex, lineStyle, oColor)` 3 参 API + LineStyle 枚举映射（`thin`→`Thin` 等）
- **SetFontColor/SetFillColor**：直接传 ApiColor 实例（不要 `{color: ApiColor}` 包装），SDK 内部读 own property `color`，包装会让内部把 ApiColor 当 Xf-like 对象调 `.PZ()` 失败
- **ApiColor 读取**：cell SDK 只有 `GetRGB()` 返回 number（`(r<<16)|(g<<8)|b`），无 `GetHex/GetRGBA`，读时按位解包成 `[r,g,b]`
- **underline**：SDK 只接受字符串枚举 `"single"/"double"/"none"`，布尔 `true` 落到 default 分支设成 none。改 `true→"single"`/`false→"none"` 映射
- **copy_cell_format / clear_cell_format**：颜色传递同步修正（直接传 ApiColor，不用包装）
- **clear_cell_format border 清空**：用 `SetBorders(idx, "None", color)` 统一清，不用不存在的 `SetBorderXxx("none")`
- **params 数组字符串容错**：MCP/bridge 链路某环节 JSON.stringify 了数组，加 `_unstr` 反序列化兜底

### 已知 OnlyOffice API 限制（当前版本未提供）
- `align_horizontal` / `align_vertical` 读取：ApiRange/ApiCell/ApiFont 均无公开 Get 方法（官方只有 `SetAlignHorizontal`/`SetAlignVertical`）。内部 CellXfs 的 `asc_getHorAlign`/`asc_getVertAlign` 字段名随版本混淆（`Ba`/`Sa`/`WE`/`$V` 等），`range.Ab.Ba` 路径下 prototype 无此方法，不可靠访问。**set 能写，get 读不回**。需要读对齐时用 openpyxl（用户先 Ctrl+S 保存）：`load_workbook(path).active[addr].alignment.horizontal/.vertical`
- border 读取：同上 `asc_getBorderTop` 等未公开
- `ApiFont` 类在 cell SDK 里只有 `GetBold/GetItalic/GetSize/GetName/GetColor` 等，没有 `GetHex/GetRGBA`

## 依赖

- OnlyOffice DesktopEditors 9.3+（桌面版，PDF API 需 9.3+）
- Python 3.12+
- `websockets` `aiohttp`（桥）
- `mcp` `httpx`（MCP server）
- Node.js（仅 `reload.ps1` 的 `node --check` 语法检查用，可不装）
- Windows 10+（toast 通知用 Win10 API，其他平台需改 `toast.ps1`）

## License

MIT
