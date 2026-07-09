---
name: onlyoc
description: OnlyOffice 文档控制桥（58 命令）。通过 onlyoc MCP 工具实时读写 Word/Excel/PPT/PDF 文档内容。当用户要操作 OnlyOffice 文档、编辑 docx/xlsx/pptx/pdf、提到 onlyoc，或需要文档读写能力时使用。
---

# onlyoc 命令文档

## 前提条件

调用前必须满足（用户/系统已配好，AI 不需要操作）：

1. **OnlyOffice DesktopEditors 9.3+ 已安装并打开至少一个文档**（Word/Excel/PPT/PDF 任一）
2. **onlyoc 插件已自动加载**：打开文档时插件通过 `config.json` 的 `type: "background"` 自动启动并连接本地桥
3. **本地桥在跑**：`mcp_server.py` 启动时自动拉起 `bridge.py`（监听 WS 8765 + HTTP 8766），日志写到 `bridge.log`
4. **MCP server 已连接**：opencode `/mcp` 列表里能看到 `onlyoc`，1 个元工具 `onlyoc_call` 包 58 个命令

**AI 视角的特殊点**：
- 用户在 OnlyOffice 插件列表里**找不到** onlyoc 插件——它是后台插件，无图标无按钮
- 侧边栏面板（`isVisual: true` + `isInsideMode: true`）只显示连接状态和日志，**没有任何手动按钮**——所有操作必须由 AI 通过 MCP 发起
- 调 `ping()` 验证链：`{ok: true, msg: "pong"}` 即表示插件+桥+OnlyOffice 三层全通

如果 `ping` 失败，按顺序排查：
- 看 OnlyOffice 是否开着且有文档打开（否则插件没运行）
- 看 `bridge.log` 里是否有 `[bridge] plugin connected`（否则插件没连上桥）
- 看 8765/8766 端口是否在 LISTENING：`netstat -ano | findstr ":8765 :8766"`

## 调用方式

`onlyoc_call(tool=<命令名>, params={<该命令的参数>}, doc_id=<可选文档标识>)`

- 不传 `doc_id` 时默认操作最近活跃的文档
- 多文档并存时先调 `list_docs` 看有哪些，再指定 `doc_id` 操作
- 工具名必须精确匹配下方枚举值，传错会报 available 列表

## 定位与边界

onlyoc 是 OnlyOffice **实时协同桥**，不是全能文档工具。文档操作有两条路，按场景选：

### 用 onlyoc（需要 OnlyOffice 开着 + 文档在编辑）

- 用户在 OnlyOffice 里编辑，AI 实时介入（改格式、插内容、调结构）
- 复杂格式操作（OnlyOffice sdkjs 保真度 100%）
- PDF 定位写入 + 用户实时看（add_pdf_image / add_pdf_shape / add_pdf_text）

### 用 python 库（已装，直接 import 用）

- 从零创建文档 -> python-docx / python-pptx（`doc.save()` 无痛落盘，不用开 OnlyOffice）
- 批量处理多个文件 -> python（onlyoc 四层链路太慢）
- 读文档内容 -> python-docx 读 docx / openpyxl 读 xlsx / python-pptx 读 pptx
- 读图文 PDF -> PyMuPDF（`import fitz; doc=fitz.open(path)`，onlyoc 读不了复杂图文 PDF）
- 不需要实时协同的文件操作 -> python

### 混合工作流（各取所长）

```
创建：python-docx 建文档骨架 -> doc.save() 落盘
打开：DesktopEditors.exe --edit="路径"（或 --new:word / --new:cell / --new:slide 新建）
协同：onlyoc 实时操作（用户看着 AI 改）
保存：用户 Ctrl+S（人在 OnlyOffice 里，按一下自然）
读取（下次）：PyMuPDF / python-docx
```

混合场景举例："把这篇 docx 转成 PPT" -> python-docx 读内容 -> OnlyOffice 打开空 PPT -> onlyoc add_slide 实时搭建

### 判断原则

一句话：**用户在 OnlyOffice 里看着 -> onlyoc；AI 自己处理文件 -> python。**

## 多文档

list_docs() - 列出所有连接的文档。返回 {count, docs:[{doc_id, editor_type, active, connected_at, text_len, slide_count, paragraph_count, table_count, sheet_name, row_count, col_count, doc_name}], active}
  多个 OnlyOffice 文档同时开 onlyoc 插件时，每个文档独立连接、独立 watcher、独立事件队列。
  slide_count/paragraph_count 等字段由 watcher 缓存（首次连接约 5 秒后可用），用于区分多个文档（如"空目标文档"vs"有内容的参考文档"）。
  doc_name 是真实文件名（如 "论文.pdf"），来源 Asc.plugin.info.documentTitle。
  多文档操作时务必先调 list_docs 看清 doc_id 和特征，再指定 doc_id 操作，不要依赖默认活跃文档。

## 风格预设（本地处理，不转发插件）

get_style_presets(preset?) - 查 PPT 风格预设库。不传 preset 返回所有预设名+描述；传 preset 名返回该预设完整参数（section_bg/content_bg/title_color/text_color/accent_color/title_size/text_size）。做 PPT 前先调这个选风格，再按参数调 set_slide_background/add_slide/set_slide_text。
  可用预设：business_dark（商务深蓝）/academic_clean（学院清爽）/warning_safety（警示安全）/tech_gradient（科技渐变）/minimal_light（极简白）/warm_earth（暖色大地）

## 基础

ping() - 验证桥+插件+OnlyOffice 连接是否活着，返回 {ok, msg, time}
get_doc_info() - 当前文档信息。Word: editorType/paragraphCount/tableCount/textLength；Excel: sheetName/usedRange/rowCount/colCount；PPT: slideCount
get_full_text() - 文档全文。Word: 段落用换行拼接；Excel: used range 用制表符拼接；PPT: 所有幻灯片文本
get_structure() - 文档结构。Word: 每段 index/style/preview；Excel: 每格 address/value；PPT: 每幻灯片 shapes+preview

## 伪轮询（rules 引擎本地处理，不转发插件）

get_context() - 伪轮询入口。返回 {doc_info, unread_events, unread_count, action, has_more}。
  action.can_write 决定能否直接写文档（3 触发条件：idle 3分钟 / 关键词 / 完成信号）。
  action.safe_regions 标注安全可写的区域，action.protected_region 标注需避开的活跃区。
  has_more=true 表示还有未处理事件，应继续轮询；has_more=false 可收尾回复用户。
ack_events(event_ids=[], ack_all=false) - 处理完事件后 ack，推进游标。ack_all=true 清空所有未读。

## Word 文本

insert_text(text) - 在文档末尾插入新段落
insert_paragraph_at(text, index=0) - 在指定位置插入段落
search_text(text) - 搜索文本，返回匹配数和预览
replace_text(find, replace="", replace_all=true) - 查找替换
delete_paragraph(index) - 删除指定段落
update_paragraph(index, text) - 修改指定段落文本
get_paragraph_format(index) - 读段落格式（bold/italic/fontSize/align/color）
set_paragraph_format(index, bold?, italic?, underline?, font_size?, align?, font_name?, color?) - 改段落格式（仅 Word 文档，PPT 勿用），只改提供的字段。font_name 为字体名（如 "微软雅黑"/"Calibri"）。color 支持 [r,g,b]/[[r,g,b]]/"white"/"black"/#RRGGBB，非法值会报错而非崩溃

## Word 表格

get_tables() - 列出所有表格（index/rows/cols）
get_table_data(table_index) - 读表格全部单元格为 2D 数组
insert_table(rows, position="end", index=0) - 插入表格，rows 是 2D 数组（首行表头）
update_cell(table_index, row, col, text) - 改单元格
add_table_row(table_index, values=[]) - 加行到末尾
add_table_column(table_index, values=[]) - 加列到末尾
delete_table_row(table_index, row) - 删行
delete_table_column(table_index, col) - 删列

## Excel

get_sheets() - 列出所有工作表（name/index/active）
get_range(range) - 读范围，如 "A1:C3" 或 "A1"，返回 2D 数组
set_range(range, data) - 写范围，range 是起始单元格如 "A1"，data 是 2D 数组
get_used_range() - 读活动表已用区域全部单元格

### 单元格格式

set_cell_format(address, bold?, italic?, underline?, strike?, font_size?, font_name?, color?, fill_color?, align_horizontal?, align_vertical?, wrap_text?, indent?, number_format?, border_top?, border_right?, border_bottom?, border_left?) - 设单元格格式（只改提供的字段）。address 可为单个单元格或区域（如 "A1:C3"）。color/fill_color 支持 [r,g,b]/[[r,g,b]]/"white"/"black"/#RRGGBB。align_horizontal: "left"/"center"/"right"。align_vertical: "top"/"center"/"bottom"。border 样式: "none"/"thin"/"medium"/"thick"/"dashed"/"dotted"/"double"/"hair"（内部映射到 OnlyOffice LineStyle 枚举首字母大写）。number_format 如 "¥#,##0"/"0.00%"/"yyyy-mm-dd"。underline 接受 boolean（true→"single"）或字符串 "single"/"double"/"none"
get_cell_format(address) - 读单元格格式，返回 {bold, italic, strikeout, underline, font_size, font_name, color, fill_color, wrap_text, number_format}。color/fill_color 返回 [r,g,b] 数组（ApiColor.GetRGB 解包）。underline 是字符串枚举（"xlUnderlineStyleNone"/"xlUnderlineStyleSingle"/"xlUnderlineStyleDouble"）。**align_horizontal/align_vertical 无法读取**：OnlyOffice 9.x 的 ApiRange/ApiCell/ApiFont 均无公开 Get 方法（官方只有 SetAlignHorizontal/SetAlignVertical），内部 CellXfs 的 asc_getHorAlign/asc_getVertAlign 字段名随版本混淆、不可靠访问。set_cell_format 能写对齐但 get 读不回。需要读对齐时用 openpyxl（用户先 Ctrl+S 保存）：`from openpyxl import load_workbook; ws=load_workbook(path).active; ws["A1"].alignment.horizontal / .vertical`
copy_cell_format(src, dst) - 从 src 地址复制格式到 dst 地址
clear_cell_format(address) - 清除所有格式（恢复默认，包括 fill_color 清为 No Fill、border_* 用 SetBorders "None"）

### 列宽行高

set_column_width(col_letter, width) - 设列宽（col_letter 如 "A"/"B"）
get_column_width(col_letter) - 读列宽
set_row_height(row, height) - 设行高（row 1-based）
get_row_height(row) - 读行高
auto_fit_column(col_letter) - 按内容自动调整列宽
auto_fit_all_columns() - 自动调整所有已用列宽

### 合并单元格

merge_cells(range) - 合并区域（如 "A1:K1"）
unmerge_cells(range) - 拆分合并
get_merged_cells() - 列出所有合并区域地址

### 行列结构

insert_rows(row, count=1) - 在 row 处插入 count 行（row 1-based，插入在此行之前）
delete_rows(row, count=1) - 从 row 处删除 count 行
insert_columns(col, count=1) - 在 col 处插入列（col 可为字母 "A" 或 1-based 数字）
delete_columns(col, count=1) - 从 col 处删除列

## PPT

get_slides() - 列出所有幻灯片及 shapes 预览
get_slide_content(slide_index) - 读幻灯片所有 shape 的文本
set_slide_text(slide_index, shape_index, text, text_color?, font_size?, bold?, font_name?) - 改 shape 文本。text_color 支持 "white"/"black"/[r,g,b]/[[r,g,b]]/#RRGGBB（默认黑）；font_name 为字体名（需系统已装，如 "Comic Sans MS"），用 run.SetFontFamily 生效
add_slide(title?, text?, text_color="black", title_size=44, text_size=0) - 末尾加幻灯片。text_size=0 自动按行数缩字号
delete_slide(slide_index) - 删除指定幻灯片
reorder_slides(from, to) - 移动幻灯片位置
set_slide_background(slide_index=-1, type="solid"/"gradient", color=[r,g,b], color2?, alpha?=255) - 设背景。slide_index=-1 全部。color/color2 支持 [r,g,b]/[[r,g,b]]/"white"/"black"/#RRGGBB。gradient 现已生效（两色线性渐变）。alpha 0-255，<255 为半透明
set_slide_transition(slide_index=-1, effect="effectRandom", speed="fast") - 设转场效果。slide_index=-1 表示所有幻灯片
add_shape(slide_index=-1, shape_type="rect", width, height, x, y, fill_color?, stroke_color?, stroke_width=0, text?, text_color="black", font_size=18, bold=false, align="left", alpha?=255, font_name?, z_order?="front") - PPT 自由布局形状（矩形/色块/文本框）。fill_color/stroke_color/text_color 支持 [r,g,b]/[[r,g,b]]/"white"/"black"/#RRGGBB，fill_color 可带第4元素做 alpha。font_name 用 run.SetFontFamily 生效。z_order="front"(默认)/"back" 控制层级（best-effort）。alpha 0-255 半透明填充。坐标单位 EMU，width/height 建议 >= 5000000 EMU

## 图片

insert_image_from_url(url, width=200, height=150, slide_index=-1, x?, y?, z_order?="front") - 从 URL 下载图片插入文档（width/height 为像素）。PPT 支持 slide_index 定位 + x/y(EMU) 定位。z_order="front"(默认)/"back" 控制层级（best-effort）

## PDF（PDF API，pt 坐标系）

PDF 编辑器用独立的 ApiPage.AddObject 体系，不是 word API。坐标单位 pt（A4 = 595x842 pt），原点左上角，内部 x12700 转 EMU。

add_pdf_image(page_index=-1, src, x, y, width, height) - 定位插入图片。src 支持本地路径、URL、data URI。page_index -1=最后一页
add_pdf_shape(page_index=-1, shape_type="rect", x, y, width, height, fill_color?, stroke_color?, stroke_width?, text?, text_color?, font_size?, bold?, align?, font_name?, alpha?) - 色块/形状，可带文字
add_pdf_text(page_index=-1, x, y, text, width?, font_size?, color?, bold?, italic?, align?, font_name?) - 独立定位文字（透明 shape 承载）

PDF 文字用 RichParagraph + RichRun（Api.CreateRichParagraph() / Api.CreateRichRun()），不是 word 的 CreateParagraph / CreateRun。shape 取内容用 shape.GetContent()（不是 GetDocContent）。

## 已知限制

- z_order=back 不生效：OnlyOffice sdkjs 的 ApiDrawing 无 SetZOrder/MoveToBack 方法（PPT 和 PDF 都没有），返回 zOrderNote 标注
- 复杂图文 PDF 读取受限：get_doc_info / get_full_text / get_structure 在复杂图文 PDF 上会报错（PDF 版 ApiDocument 无 GetAllParagraphs 等 word 方法）。简单 PDF（纯文字）能用。读复杂 PDF 内容需要用 page.GetText()，暂未实现
- PDF 没有背景概念：OnlyOffice PDF API 无 SetBackground，整页背景靠插入盖满的图片实现
- callCommand 会获取文档写锁：执行时用户击键排队，光标可能跳到操作位置
