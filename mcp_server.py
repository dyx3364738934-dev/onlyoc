"""
onlyoc MCP server - opencode 适配层
stdio MCP server，1 个元工具 onlyoc_call 包 29 个子命令，转发到 HTTP 桥（8766）
让 opencode 原生调用，跨对话持久。懒加载设计：上下文只占 1 个工具。

依赖: pip install mcp httpx
启动: 由 opencode 以 local MCP 方式拉起（stdio）
"""
import asyncio
import json
import sys
import os

import httpx
from mcp.server import Server
from mcp.server.stdio import stdio_server
from mcp.types import Tool, TextContent

BRIDGE_URL = "http://localhost:8766/execute"
BRIDGE_TIMEOUT = 60

server = Server("onlyoc")

# 29 个子工具的文档（只作 description 展示，不单独注册为 MCP 工具）
TOOLS_DOC = """
onlyoc - OnlyOffice 文档控制桥（1 个元工具包 31 个命令）

调用方式：onlyoc_call(tool=<命令名>, params={<该命令的参数>})

=== 基础 ===
ping() - 验证桥+插件+OnlyOffice 连接是否活着，返回 {ok, msg, time}
get_doc_info() - 当前文档信息。Word: editorType/paragraphCount/tableCount/textLength；Excel: sheetName/usedRange/rowCount/colCount；PPT: slideCount
get_full_text() - 文档全文。Word: 段落用换行拼接；Excel: used range 用制表符拼接；PPT: 所有幻灯片文本
get_structure() - 文档结构。Word: 每段 index/style/preview；Excel: 每格 address/value；PPT: 每幻灯片 shapes+preview

=== 伪轮询（rules 引擎本地处理，不转发插件）===
get_context() - 伪轮询入口。返回 {doc_info, unread_events, unread_count, action, has_more}。
  action.can_write 决定能否直接写文档（3 触发条件：idle 3分钟 / 关键词 / 完成信号）。
  action.safe_regions 标注安全可写的区域，action.protected_region 标注需避开的活跃区。
  has_more=true 表示还有未处理事件，应继续轮询；has_more=false 可收尾回复用户。
ack_events(event_ids=[], ack_all=false) - 处理完事件后 ack，推进游标。ack_all=true 清空所有未读。

=== Word 文本 ===
insert_text(text) - 在文档末尾插入新段落
insert_paragraph_at(text, index=0) - 在指定位置插入段落
search_text(text) - 搜索文本，返回匹配数和预览
replace_text(find, replace="", replace_all=true) - 查找替换
delete_paragraph(index) - 删除指定段落
update_paragraph(index, text) - 修改指定段落文本
get_paragraph_format(index) - 读段落格式（bold/italic/fontSize/align/color）
set_paragraph_format(index, bold?, italic?, underline?, font_size?, align?, color?) - 改段落格式，只改提供的字段。color=[r,g,b] 0-255

=== Word 表格 ===
get_tables() - 列出所有表格（index/rows/cols）
get_table_data(table_index) - 读表格全部单元格为 2D 数组
insert_table(rows, position="end", index=0) - 插入表格，rows 是 2D 数组（首行表头）
update_cell(table_index, row, col, text) - 改单元格
add_table_row(table_index, values=[]) - 加行到末尾
add_table_column(table_index, values=[]) - 加列到末尾
delete_table_row(table_index, row) - 删行
delete_table_column(table_index, col) - 删列

=== Excel ===
get_sheets() - 列出所有工作表（name/index/active）
get_range(range) - 读范围，如 "A1:C3" 或 "A1"，返回 2D 数组
set_range(range, data) - 写范围，range 是起始单元格如 "A1"，data 是 2D 数组
get_used_range() - 读活动表已用区域全部单元格

=== PPT ===
get_slides() - 列出所有幻灯片及 shapes 预览
get_slide_content(slide_index) - 读幻灯片所有 shape 的文本
set_slide_text(slide_index, shape_index, text) - 改 shape 文本
add_slide(title?, text?) - 末尾加幻灯片

=== 图片 ===
insert_image_from_url(url, width=200, height=150) - 从 URL 下载图片插入文档（像素）
"""

# 31 个子工具名（枚举值）
SUB_TOOLS = [
    "ping", "get_doc_info", "get_full_text", "get_structure",
    "get_context", "ack_events",
    "insert_text", "insert_paragraph_at", "search_text", "replace_text",
    "delete_paragraph", "update_paragraph", "get_paragraph_format", "set_paragraph_format",
    "get_tables", "get_table_data", "insert_table", "update_cell",
    "add_table_row", "add_table_column", "delete_table_row", "delete_table_column",
    "get_sheets", "get_range", "set_range", "get_used_range",
    "get_slides", "get_slide_content", "set_slide_text", "add_slide",
    "insert_image_from_url"
]

TOOLS = [
    Tool(
        name="onlyoc_call",
        description=TOOLS_DOC,
        inputSchema={
            "type": "object",
            "properties": {
                "tool": {
                    "type": "string",
                    "enum": SUB_TOOLS,
                    "description": "要调用的子工具名（见 description 里的文档）"
                },
                "params": {
                    "type": "object",
                    "description": "子工具的参数对象。无参工具传 {}。具体参数见 description。",
                    "additionalProperties": True
                }
            },
            "required": ["tool"],
            "additionalProperties": False
        }
    ),
]


@server.list_tools()
async def list_tools():
    return TOOLS


@server.call_tool()
async def call_tool(name: str, arguments: dict):
    """转发 MCP 工具调用到 HTTP 桥"""
    if name != "onlyoc_call":
        return [TextContent(type="text", text=json.dumps(
            {"error": "unknown tool: " + name + ", use onlyoc_call"}, ensure_ascii=False))]

    tool = arguments.get("tool")
    params = arguments.get("params", {}) or {}

    if tool not in SUB_TOOLS:
        return [TextContent(type="text", text=json.dumps(
            {"error": "unknown sub-tool: " + str(tool), "available": SUB_TOOLS},
            ensure_ascii=False))]

    payload = {"tool": tool, "params": params}
    try:
        async with httpx.AsyncClient(timeout=BRIDGE_TIMEOUT) as client:
            r = await client.post(BRIDGE_URL, json=payload)
            data = r.json()
    except httpx.ConnectError:
        return [TextContent(type="text", text=json.dumps(
            {"error": "bridge not running at " + BRIDGE_URL + ". Start bridge.py first.",
             "hint": "python C:\\Users\\33647\\Desktop\\大宗\\ai-bridge-plugin\\bridge.py"},
            ensure_ascii=False))]
    except httpx.ReadTimeout:
        return [TextContent(type="text", text=json.dumps(
            {"error": "bridge timeout (plugin may be disconnected or command took too long)", "tool": tool},
            ensure_ascii=False))]
    except Exception as e:
        return [TextContent(type="text", text=json.dumps(
            {"error": str(e), "type": type(e).__name__}, ensure_ascii=False))]

    return [TextContent(type="text", text=json.dumps(data, ensure_ascii=False, indent=2))]


async def main():
    async with stdio_server() as (read, write):
        await server.run(read, write, server.create_initialization_options())


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        pass
