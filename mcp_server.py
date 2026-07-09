"""
onlyoc MCP server - opencode 适配层
stdio MCP server，1 个元工具 onlyoc_call 包 58 个子命令，转发到 HTTP 桥（8766）
让 opencode 原生调用，跨对话持久。懒加载设计：上下文只占 1 个工具 + 极简 description，完整文档在 onlyoc skill 里。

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

# onlyoc_call 的 description --精简版（完整命令文档在 onlyoc skill 里，懒加载省 ~2000 token/轮）
TOOLS_DOC = """
OnlyOffice 文档控制桥。58 命令实时读写 Word/Excel/PPT/PDF 文档。
与 python 文档库（python-docx/python-pptx/openpyxl/PyMuPDF）互补：onlyoc 适合实时协同（用户在 OnlyOffice 编辑时 AI 介入），python 适合创建/批量/读取。详见 onlyoc skill。
调用：onlyoc_call(tool=<命令名>, params={...}, doc_id=<可选>)。不传 doc_id 默认操作最近活跃文档；多文档先调 list_docs 查看。
完整命令参数：opencode 用户用 skill 工具加载 onlyoc skill（name="onlyoc"，路径 ~/.config/opencode/skills/onlyoc/SKILL.md）。当前只适配 opencode，其他客户端请读 README 的「工具列表」段。
"""

# 58 个子工具名（枚举值）
SUB_TOOLS = [
    "list_docs", "get_style_presets",
    "ping", "get_doc_info", "get_full_text", "get_structure",
    "get_context", "ack_events",
    "insert_text", "insert_paragraph_at", "search_text", "replace_text",
    "delete_paragraph", "update_paragraph", "get_paragraph_format", "set_paragraph_format",
    "get_tables", "get_table_data", "insert_table", "update_cell",
    "add_table_row", "add_table_column", "delete_table_row", "delete_table_column",
    "get_sheets", "get_range", "set_range", "get_used_range",
    "set_cell_format", "get_cell_format", "copy_cell_format", "clear_cell_format",
    "set_column_width", "get_column_width", "set_row_height", "get_row_height",
    "auto_fit_column", "auto_fit_all_columns",
    "merge_cells", "unmerge_cells", "get_merged_cells",
    "insert_rows", "delete_rows", "insert_columns", "delete_columns",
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
        bridge_hint = "python " + os.path.join(os.path.dirname(os.path.abspath(__file__)), "bridge.py")
        return [TextContent(type="text", text=json.dumps(
            {"error": "bridge not running at " + BRIDGE_URL + ". Start bridge.py first.",
             "hint": bridge_hint},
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
