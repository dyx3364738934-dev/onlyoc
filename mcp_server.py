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
onlyoc - OnlyOffice 文档控制桥（1 个元工具包 38 个命令，支持多文档）

调用方式：onlyoc_call(tool=<命令名>, params={<该命令的参数>}, doc_id=<可选文档标识>)
  - 不传 doc_id 时默认操作最近活跃的文档
  - 多文档并存时先调 list_docs 看有哪些，再指定 doc_id 操作

=== 多文档 ===
list_docs() - 列出所有连接的文档。返回 {count, docs:[{doc_id, editor_type, active, connected_at, text_len, slide_count, paragraph_count, table_count, sheet_name, row_count, col_count}], active}
  多个 OnlyOffice 文档同时开 onlyoc 插件时，每个文档独立连接、独立 watcher、独立事件队列。
  slide_count/paragraph_count 等字段由 watcher 缓存（首次连接约 5 秒后可用），用于区分多个文档（如"空目标文档"vs"有内容的参考文档"）。
  多文档操作时务必先调 list_docs 看清 doc_id 和特征，再指定 doc_id 操作，不要依赖默认活跃文档。

=== 风格预设（本地处理，不转发插件）===
get_style_presets(preset?) - 查 PPT 风格预设库。不传 preset 返回所有预设名+描述；传 preset 名返回该预设完整参数（section_bg/content_bg/title_color/text_color/accent_color/title_size/text_size）。做 PPT 前先调这个选风格，再按参数调 set_slide_background/add_slide/set_slide_text。
  可用预设：business_dark（商务深蓝）/academic_clean（学院清爽）/warning_safety（警示安全）/tech_gradient（科技渐变）/minimal_light（极简白）/warm_earth（暖色大地）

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
set_paragraph_format(index, bold?, italic?, underline?, font_size?, align?, font_name?, color?) - 改段落格式（仅 Word 文档，PPT 勿用），只改提供的字段。font_name 为字体名（如 "微软雅黑"/"Calibri"）。color 支持 [r,g,b]/[[r,g,b]]/"white"/"black"/#RRGGBB，非法值会报错而非崩溃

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
set_slide_text(slide_index, shape_index, text, text_color?, font_size?, bold?, font_name?) - 改 shape 文本。text_color 支持 "white"/"black"/[r,g,b]/[[r,g,b]]/#RRGGBB（默认黑）；font_name 为字体名（需系统已装，如 "Comic Sans MS"），用 run.SetFontFamily 生效
add_slide(title?, text?, text_color="black", title_size=44, text_size=0) - 末尾加幻灯片。text_size=0 自动按行数缩字号
delete_slide(slide_index) - 删除指定幻灯片
reorder_slides(from, to) - 移动幻灯片位置
set_slide_background(slide_index=-1, type="solid"/"gradient", color=[r,g,b], color2?, alpha?=255) - 设背景。slide_index=-1 全部。color/color2 支持 [r,g,b]/[[r,g,b]]/"white"/"black"/#RRGGBB。gradient 现已生效（两色线性渐变）。alpha 0-255，<255 为半透明
set_slide_transition(slide_index=-1, effect="effectRandom", speed="fast") - 设转场效果。slide_index=-1 表示所有幻灯片
add_shape(slide_index=-1, shape_type="rect", width, height, x, y, fill_color?, stroke_color?, stroke_width=0, text?, text_color="black", font_size=18, bold=false, align="left", alpha?=255, font_name?, z_order?="front") - PPT 自由布局形状（矩形/色块/文本框）。fill_color/stroke_color/text_color 支持 [r,g,b]/[[r,g,b]]/"white"/"black"/#RRGGBB，fill_color 可带第4元素做 alpha。font_name 用 run.SetFontFamily 生效。z_order="front"(默认)/"back" 控制层级（best-effort）。alpha 0-255 半透明填充。坐标单位 EMU，width/height 建议 >= 5000000 EMU

=== 图片 ===
insert_image_from_url(url, width=200, height=150, slide_index=-1, x?, y?, z_order?="front") - 从 URL 下载图片插入文档（width/height 为像素）。PPT 支持 slide_index 定位 + x/y(EMU) 定位。z_order="front"(默认)/"back" 控制层级（best-effort）
"""

# 38 个子工具名（枚举值）
SUB_TOOLS = [
    "list_docs", "get_style_presets",
    "ping", "get_doc_info", "get_full_text", "get_structure",
    "get_context", "ack_events",
    "insert_text", "insert_paragraph_at", "search_text", "replace_text",
    "delete_paragraph", "update_paragraph", "get_paragraph_format", "set_paragraph_format",
    "get_tables", "get_table_data", "insert_table", "update_cell",
    "add_table_row", "add_table_column", "delete_table_row", "delete_table_column",
    "get_sheets", "get_range", "set_range", "get_used_range",
    "get_slides", "get_slide_content", "set_slide_text", "add_slide", "delete_slide", "reorder_slides", "set_slide_background", "set_slide_transition", "add_shape",
    "insert_image_from_url",
    "add_pdf_image", "add_pdf_shape", "add_pdf_text"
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
                },
                "doc_id": {
                    "type": "string",
                    "description": "可选。目标文档标识（多文档并存时用）。不传则默认操作最近活跃文档。先调 list_docs 查看可用 doc_id。"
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
    doc_id = arguments.get("doc_id")  # 可选

    if tool not in SUB_TOOLS:
        return [TextContent(type="text", text=json.dumps(
            {"error": "unknown sub-tool: " + str(tool), "available": SUB_TOOLS},
            ensure_ascii=False))]

    # 本地路由：get_style_presets 在 mcp_server 本地处理（读 style_presets.json）
    if tool == "get_style_presets":
        preset_name = params.get("preset")
        presets_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "style_presets.json")
        try:
            with open(presets_path, "r", encoding="utf-8") as f:
                presets = json.load(f)
            # 过滤掉 _comment
            presets = {k: v for k, v in presets.items() if not k.startswith("_")}
            if preset_name:
                if preset_name in presets:
                    return [TextContent(type="text", text=json.dumps(
                        {"preset": preset_name, "params": presets[preset_name]}, ensure_ascii=False, indent=2))]
                else:
                    return [TextContent(type="text", text=json.dumps(
                        {"error": "preset not found: " + preset_name, "available": list(presets.keys())}, ensure_ascii=False))]
            else:
                summary = [{"id": k, "name": v.get("name", k), "desc": v.get("desc", "")} for k, v in presets.items()]
                return [TextContent(type="text", text=json.dumps(
                    {"presets": summary}, ensure_ascii=False, indent=2))]
        except Exception as e:
            return [TextContent(type="text", text=json.dumps(
                {"error": "style_presets.json load failed: " + str(e)}, ensure_ascii=False))]

    payload = {"tool": tool, "params": params}
    if doc_id:
        payload["doc_id"] = doc_id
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


def ensure_bridge_running():
    """MCP server 启动时自动检查 bridge.py 是否在运行，没有就启动。
    bridge.py 作为独立进程运行（CREATE_NEW_PROCESS_GROUP + CREATE_NO_WINDOW），
    不弹窗、不随 MCP server 退出而终止。日志写入 bridge.log。"""
    import socket
    import subprocess
    import time

    bridge_dir = os.path.dirname(os.path.abspath(__file__))
    bridge_path = os.path.join(bridge_dir, "bridge.py")

    def is_port_open(port):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.settimeout(1)
            return s.connect_ex(("localhost", port)) == 0

    if is_port_open(8766):
        print("[onlyoc] bridge already running", file=sys.stderr)
        return True

    log_file = os.path.join(bridge_dir, "bridge.log")
    try:
        log_f = open(log_file, "w", encoding="utf-8")
        subprocess.Popen(
            [sys.executable, "-u", bridge_path],
            cwd=bridge_dir,
            creationflags=subprocess.CREATE_NEW_PROCESS_GROUP | 0x08000000,
            stdout=log_f,
            stderr=subprocess.STDOUT,
        )
        print("[onlyoc] bridge.py auto-started (log: " + log_file + ")", file=sys.stderr)
    except Exception as e:
        print("[onlyoc] failed to start bridge: " + str(e), file=sys.stderr)
        return False

    for _ in range(10):
        time.sleep(0.5)
        if is_port_open(8766):
            print("[onlyoc] bridge ready", file=sys.stderr)
            return True

    print("[onlyoc] bridge start timeout (5s), check bridge.log", file=sys.stderr)
    return False


if __name__ == "__main__":
    ensure_bridge_running()
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        pass
