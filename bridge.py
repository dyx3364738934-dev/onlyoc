"""
AI Bridge - 本地桥
WebSocket server (8765) 接 OnlyOffice 插件
HTTP server (8766) 接外部 AI agent
指令转发 + id 匹配回传

含 watcher：后台监视文档变化，变化稳定后弹 Windows toast 通知，
让 AI agent 有机会主动介入（Koko 在 opencode 确认后执行）
"""
import asyncio
import json
import time
import uuid
import hashlib
import os
import subprocess

import websockets
from aiohttp import web

from rules import rules

# 当前连接的插件
plugin_ws = None
# id -> future
pending = {}
loop = None

# ===== watcher 配置 =====
WATCHER_INTERVAL = 8       # poll 间隔（秒）
WATCHER_STABLE_TIME = 12   # 变化稳定判定时间（秒）
WATCHER_COOLDOWN = 90      # 通知后冷却（秒）
WATCHER_KEYWORDS = ["@ai", "@小雪", "小雪帮我", "小雪看看", "@AI", "小雪"]
WATCHER_ENABLED = os.environ.get("AI_BRIDGE_WATCHER", "1") == "1"

watcher_state = {
    "last_stable_hash": None,
    "last_stable_len": 0,
    "current_hash": None,
    "changing": False,
    "last_change_time": 0,
    "last_notify_time": 0,
    "keyword_triggered": False,
}


def send_toast(title, msg):
    """弹 Windows toast 通知（非阻塞，用 PowerShell）"""
    try:
        script_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "toast.ps1")
        subprocess.Popen(
            ["powershell", "-ExecutionPolicy", "Bypass", "-File", script_path,
             "-title", title, "-msg", msg],
            creationflags=0x08000000  # CREATE_NO_WINDOW
        )
    except Exception as e:
        print("[watcher] toast failed:", e)


async def _watcher_send(tool, params, timeout=8):
    """watcher 用的轻量发送（直接发 ws，不经过 HTTP）"""
    global plugin_ws
    if not plugin_ws:
        return None
    cmd_id = "watcher_" + uuid.uuid4().hex
    fut = loop.create_future()
    pending[cmd_id] = fut
    try:
        await plugin_ws.send(json.dumps({"id": cmd_id, "tool": tool, "params": params}))
    except Exception:
        pending.pop(cmd_id, None)
        return None
    try:
        return await asyncio.wait_for(fut, timeout=timeout)
    except asyncio.TimeoutError:
        pending.pop(cmd_id, None)
        return None


def _send_plugin_log(msg, level="info"):
    """让插件侧边栏显示日志"""
    global plugin_ws
    if not plugin_ws:
        return
    try:
        asyncio.ensure_future(plugin_ws.send(json.dumps({
            "id": "log_" + uuid.uuid4().hex,
            "tool": "_log",
            "params": {"msg": msg, "level": level}
        })))
    except Exception:
        pass


def _write_snapshot(text, editor_type):
    """写文档快照到 snapshot.json，供 AI agent 读取分析"""
    try:
        snapshot = {
            "timestamp": time.time(),
            "timestamp_str": time.strftime("%Y-%m-%d %H:%M:%S"),
            "editorType": editor_type,
            "textLen": len(text),
            "text": text,
            "hash": hashlib.md5(text.encode("utf-8")).hexdigest()
        }
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "snapshot.json")
        with open(path, "w", encoding="utf-8") as f:
            json.dump(snapshot, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("[watcher] snapshot write failed:", e)


def _detect_patterns(text, delta):
    """轻量模式检测，返回建议字符串列表（复杂的留给 AI 上下文窗口分析）"""
    suggestions = []
    lines = text.split("\n")

    # 大段粘贴（短时间内文本量激增）
    if delta > 200:
        suggestions.append("检测到大段内容粘贴（+" + str(delta) + "字），可能需要整理格式或提取要点")

    # 表格雏形：连续 3+ 行含制表符或竖线分隔
    table_like = 0
    for line in lines:
        if ("\t" in line and line.count("\t") >= 2) or ("|" in line and line.count("|") >= 2):
            table_like += 1
            if table_like >= 3:
                break
        else:
            table_like = 0
    if table_like >= 3:
        suggestions.append("检测到表格雏形（多行制表符/竖线分隔），可以转成正式表格")

    # 重复结构：多行以相同模式开头
    if len(lines) > 5:
        prefixes = {}
        for line in lines:
            if len(line) > 3:
                prefix = line[:3]
                prefixes[prefix] = prefixes.get(prefix, 0) + 1
        for prefix, count in prefixes.items():
            if count >= 4:
                suggestions.append('检测到重复结构（"' + prefix + '..." 出现 ' + str(count) + ' 次），可能可以列表化或表格化')
                break

    # 列表雏形：多行以 - / * / 数字. 开头
    list_like = 0
    for line in lines:
        stripped = line.strip()
        if stripped.startswith("- ") or stripped.startswith("* ") or stripped.startswith("• "):
            list_like += 1
        elif len(stripped) > 2 and stripped[0].isdigit() and stripped[1] == ".":
            list_like += 1
    if list_like >= 3:
        suggestions.append("检测到列表雏形（" + str(list_like) + " 行），可以规范成项目符号列表")

    return suggestions


def _analyze_change(text, editor_type=""):
    """分析文档变化，调用 rules 引擎记录事件 + 决定通知"""
    now = time.time()

    # 关键词检测（立即触发，不用等稳定）
    for kw in WATCHER_KEYWORDS:
        if kw in text:
            rules.record_event(
                "keyword",
                '检测到关键词 "' + kw + '"',
                suggestions=["在 opencode 里说\"处理文档\"我就来"],
            )
            if now - watcher_state["last_notify_time"] > 30:
                msg = '检测到关键词 "' + kw + '"。在 opencode 里说"处理文档"我就来。'
                send_toast("onlyoc · 关键词触发", msg)
                _send_plugin_log(msg, "suggest")
                watcher_state["last_notify_time"] = now
            return

    # 首次初始化
    if watcher_state["current_hash"] is None:
        watcher_state["current_hash"] = rules.doc_state["hash"]
        watcher_state["last_stable_hash"] = rules.doc_state["hash"]
        watcher_state["last_stable_len"] = rules.doc_state["text_len"]
        return

    current_hash = rules.doc_state["hash"]
    text_len = rules.doc_state["text_len"]

    # 检测变化
    if current_hash != watcher_state["current_hash"]:
        watcher_state["current_hash"] = current_hash
        watcher_state["last_change_time"] = now
        watcher_state["changing"] = True
        return

    # hash 没变
    if watcher_state["changing"]:
        if now - watcher_state["last_change_time"] > WATCHER_STABLE_TIME:
            watcher_state["changing"] = False
            if current_hash != watcher_state["last_stable_hash"]:
                delta = text_len - watcher_state["last_stable_len"]
                sign = "+" if delta >= 0 else ""
                # 模式检测
                suggestions = _detect_patterns(text, delta)
                # 记录事件到 rules
                event_type = "paste" if delta > 200 else ("delete" if delta < -50 else "edit")
                rules.record_event(
                    event_type,
                    "文档变化（" + sign + str(delta) + "字，共" + str(text_len) + "字）",
                    delta=delta,
                    suggestions=suggestions,
                )
                if suggestions and now - watcher_state["last_notify_time"] > WATCHER_COOLDOWN:
                    msg = suggestions[0] + '。在 opencode 说"看看"我来处理。'
                    send_toast("onlyoc · 建议", msg)
                    _send_plugin_log("【建议】" + msg, "suggest")
                    watcher_state["last_notify_time"] = now
                elif not suggestions and now - watcher_state["last_notify_time"] > WATCHER_COOLDOWN:
                    msg = '文档有变化（' + sign + str(delta) + '字，共' + str(text_len) + '字）。在 opencode 说"看看文档"我来分析。'
                    send_toast("onlyoc · 文档变化", msg)
                    _send_plugin_log(msg, "suggest")
                    watcher_state["last_notify_time"] = now
                watcher_state["last_stable_hash"] = current_hash
                watcher_state["last_stable_len"] = text_len


async def watcher_loop():
    """后台监视文档变化"""
    await asyncio.sleep(5)
    print("[watcher] started (interval={}s stable={}s cooldown={}s)".format(
        WATCHER_INTERVAL, WATCHER_STABLE_TIME, WATCHER_COOLDOWN))
    while True:
        try:
            if plugin_ws is not None:
                result = await _watcher_send("get_full_text", {}, timeout=8)
                if result and "result" in result:
                    text = result["result"].get("text", "")
                    editor_type = result["result"].get("editorType", "")
                    _write_snapshot(text, editor_type)
                    # 更新 rules 状态（含段落 diff、活跃区域定位）
                    rules.update_doc_state(editor_type, text)
                    _analyze_change(text, editor_type)
        except Exception as e:
            print("[watcher] error:", e)
        await asyncio.sleep(WATCHER_INTERVAL)


# ===== 插件 WebSocket 处理 =====
async def plugin_handler(websocket):
    global plugin_ws
    plugin_ws = websocket
    print("[bridge] plugin connected")
    _send_plugin_log("桥已连接" + ("，watcher 运行中" if WATCHER_ENABLED else ""))
    try:
        async for message in websocket:
            try:
                msg = json.loads(message)
            except json.JSONDecodeError:
                continue
            cmd_id = msg.get("id")
            if cmd_id and cmd_id in pending:
                fut = pending.pop(cmd_id)
                if not fut.done():
                    fut.set_result(msg)
    except websockets.exceptions.ConnectionClosed:
        pass
    finally:
        plugin_ws = None
        for cmd_id, fut in list(pending.items()):
            if not fut.done():
                fut.set_result({"error": "plugin disconnected"})
        pending.clear()
        watcher_state["current_hash"] = None
        watcher_state["changing"] = False
        print("[bridge] plugin disconnected")


async def handle_execute(request):
    global plugin_ws
    try:
        data = await request.json()
    except Exception:
        return web.json_response({"error": "invalid json"}, status=400)

    tool = data.get("tool")
    if not tool:
        return web.json_response({"error": "missing tool"}, status=400)

    # 本地路由：get_context / ack_events 走 rules，不转发插件
    params = data.get("params", {})
    if tool == "get_context":
        return web.json_response({"result": rules.get_context()})
    if tool == "ack_events":
        result = rules.ack_events(
            event_ids=params.get("event_ids"),
            ack_all=params.get("ack_all", False),
        )
        return web.json_response({"result": result})

    if not plugin_ws:
        return web.json_response({"error": "no plugin connected (open a document in OnlyOffice with AI Bridge plugin running)"}, status=503)

    cmd_id = data.get("id") or uuid.uuid4().hex
    params = data.get("params", {})
    timeout = float(data.get("timeout", 30))

    fut = loop.create_future()
    pending[cmd_id] = fut

    try:
        await plugin_ws.send(json.dumps({"id": cmd_id, "tool": tool, "params": params}))
    except Exception as e:
        pending.pop(cmd_id, None)
        return web.json_response({"error": "send to plugin failed: " + str(e)}, status=500)

    try:
        result = await asyncio.wait_for(fut, timeout=timeout)
        return web.json_response(result)
    except asyncio.TimeoutError:
        pending.pop(cmd_id, None)
        return web.json_response({"error": "timeout", "id": cmd_id}, status=504)


async def handle_status(request):
    return web.json_response({
        "bridge": "running",
        "plugin_connected": plugin_ws is not None,
        "pending_commands": len(pending),
        "watcher_enabled": WATCHER_ENABLED,
        "watcher_state": {
            "current_hash": watcher_state["current_hash"],
            "changing": watcher_state["changing"],
            "last_stable_len": watcher_state["last_stable_len"],
        },
        "rules_state": rules.get_state_summary(),
    })


async def main():
    global loop
    loop = asyncio.get_event_loop()

    ws_server = await websockets.serve(plugin_handler, "localhost", 8765)
    print("[bridge] WebSocket (plugin)  : ws://localhost:8765")

    app = web.Application()
    app.router.add_post("/execute", handle_execute)
    app.router.add_get("/status", handle_status)
    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, "localhost", 8766)
    await site.start()
    print("[bridge] HTTP (AI agent)    : http://localhost:8766/execute")
    print("[bridge] watcher enabled    :", WATCHER_ENABLED)
    print("[bridge] waiting for plugin...")

    if WATCHER_ENABLED:
        asyncio.ensure_future(watcher_loop())

    await asyncio.Future()  # run forever


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("\n[bridge] stopped")
