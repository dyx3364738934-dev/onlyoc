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

from rules import Rules, get_rules, remove_rules, _rules_registry

# 多文档连接池：{conn_id: {"ws": ws, "editor_type": et, "connected_at": ts, "last_active": ts}}
plugins = {}
_conn_counter = 0
_active_conn_id = None   # AI 未指定 doc_id 时默认操作的目标
# id -> future（含 conn_id 路由信息）
pending = {}
loop = None

# ===== watcher 配置（参数从 rules_config.json 读，这里只留运行时常量）=====
WATCHER_INTERVAL = 8       # poll 间隔（秒）
WATCHER_STABLE_TIME = 12   # 变化稳定判定时间（秒），到时认为用户停笔
WATCHER_COOLDOWN = 90      # 通知后冷却（秒）
WATCHER_ENABLED = os.environ.get("AI_BRIDGE_WATCHER", "1") == "1"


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


async def _watcher_send(conn_id, tool, params, timeout=8):
    """watcher 用的轻量发送（指定文档 conn_id，直接发 ws）"""
    info = plugins.get(conn_id)
    if not info:
        return None
    ws = info["ws"]
    cmd_id = "watcher_" + uuid.uuid4().hex
    fut = loop.create_future()
    pending[cmd_id] = {"fut": fut, "conn_id": conn_id}
    try:
        await ws.send(json.dumps({"id": cmd_id, "tool": tool, "params": params}))
    except Exception:
        pending.pop(cmd_id, None)
        return None
    try:
        return await asyncio.wait_for(fut, timeout=timeout)
    except asyncio.TimeoutError:
        pending.pop(cmd_id, None)
        return None


def _send_plugin_log(conn_id, msg, level="info"):
    """让指定文档的插件侧边栏显示日志"""
    info = plugins.get(conn_id)
    if not info:
        return
    ws = info["ws"]
    try:
        asyncio.ensure_future(ws.send(json.dumps({
            "id": "log_" + uuid.uuid4().hex,
            "tool": "_log",
            "params": {"msg": msg, "level": level}
        })))
    except Exception:
        pass


def _write_snapshot(conn_id, text, editor_type):
    """写文档快照到 snapshot_<conn_id>.json，供 AI agent 读取分析"""
    try:
        snapshot = {
            "doc_id": conn_id,
            "timestamp": time.time(),
            "timestamp_str": time.strftime("%Y-%m-%d %H:%M:%S"),
            "editorType": editor_type,
            "textLen": len(text),
            "text": text,
            "hash": hashlib.md5(text.encode("utf-8")).hexdigest()
        }
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "snapshot_" + conn_id + ".json")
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


def _analyze_change(conn_id, text, editor_type=""):
    """分析文档变化，调用 rules 引擎记录事件 + 决定通知。
    每文档独立状态，通过 conn_id 路由。"""
    r = get_rules(conn_id)
    rt = r.watcher_runtime  # 每文档独立的 watcher 运行状态
    now = time.time()
    keywords = r.config.get("keywords", [])

    # 关键词检测（立即触发，不用等稳定）
    for kw in keywords:
        if kw in text:
            r.record_event(
                "keyword",
                '检测到关键词 "' + kw + '"',
                suggestions=["在 opencode 里说\"处理文档\"我就来"],
            )
            if now - rt["last_notify_time"] > 30:
                msg = '检测到关键词 "' + kw + '"。在 opencode 里说"处理文档"我就来。'
                send_toast("onlyoc · 关键词触发", msg)
                _send_plugin_log(conn_id, msg, "suggest")
                rt["last_notify_time"] = now
            return

    current_hash = r.doc_state["hash"]
    text_len = r.doc_state["text_len"]
    changing = r.doc_state["changing"]
    last_change = r.doc_state["last_change_time"]

    # 首次初始化
    if rt["last_stable_hash"] is None:
        rt["last_stable_hash"] = current_hash
        rt["last_stable_len"] = text_len
        return

    # rules 已经判了 changing，这里只在"刚进入稳定"时通知
    if not changing and rt["last_stable_hash"] != current_hash:
        if now - last_change >= WATCHER_STABLE_TIME:
            delta = text_len - rt["last_stable_len"]
            sign = "+" if delta >= 0 else ""
            suggestions = _detect_patterns(text, delta)
            event_type = "paste" if delta > 200 else ("delete" if delta < -50 else "edit")
            r.record_event(
                event_type,
                "文档变化（" + sign + str(delta) + "字，共" + str(text_len) + "字）",
                delta=delta,
                suggestions=suggestions,
            )
            if now - rt["last_notify_time"] > WATCHER_COOLDOWN:
                if suggestions:
                    msg = suggestions[0] + '。在 opencode 说"看看"我来处理。'
                    send_toast("onlyoc · 建议", msg)
                    _send_plugin_log(conn_id, "【建议】" + msg, "suggest")
                else:
                    msg = '文档有变化（' + sign + str(delta) + '字，共' + str(text_len) + '字）。在 opencode 说"看看文档"我来分析。'
                    send_toast("onlyoc · 文档变化", msg)
                    _send_plugin_log(conn_id, msg, "suggest")
                rt["last_notify_time"] = now
            rt["last_stable_hash"] = current_hash
            rt["last_stable_len"] = text_len


async def watcher_loop_conn(conn_id):
    """单个文档的监视协程"""
    await asyncio.sleep(5)
    print("[watcher] started for " + conn_id)
    _doc_info_tick = 0  # 每 6 轮刷新一次 doc_info（约 48 秒）
    while conn_id in plugins:
        try:
            # 首次及定期获取 doc_info 缓存（slide_count/paragraph_count 等）
            # 供 list_docs 返回，让 AI 能区分多个文档
            if _doc_info_tick % 6 == 0:
                di_msg = await _watcher_send(conn_id, "get_doc_info", {}, timeout=8)
                if di_msg and "result" in di_msg and conn_id in plugins:
                    plugins[conn_id]["doc_info"] = di_msg["result"]
            _doc_info_tick += 1
            result = await _watcher_send(conn_id, "get_full_text", {}, timeout=8)
            if result and "result" in result:
                text = result["result"].get("text", "")
                editor_type = result["result"].get("editorType", "")
                _write_snapshot(conn_id, text, editor_type)
                r = get_rules(conn_id)
                r.update_doc_state(editor_type, text)
                _analyze_change(conn_id, text, editor_type)
        except Exception as e:
            print("[watcher] error " + conn_id + ":", e)
        await asyncio.sleep(WATCHER_INTERVAL)
    print("[watcher] stopped for " + conn_id)


# ===== 插件 WebSocket 处理 =====
async def plugin_handler(websocket):
    global _conn_counter, _active_conn_id
    _conn_counter += 1
    conn_id = "doc_" + str(_conn_counter)
    plugins[conn_id] = {"ws": websocket, "editor_type": "", "doc_name": "", "connected_at": time.time(), "last_active": time.time(), "doc_info": {}}
    # 活跃文档切换策略：新连接不抢占正在被 AI 频繁操作的文档（60 秒内有活动）
    # 避免"先开目标 PPT 再开参考 PPT，_active 被切到参考 PPT，AI 默认操作错文档"
    now = time.time()
    cur = plugins.get(_active_conn_id) if _active_conn_id else None
    if _active_conn_id is None or cur is None or (now - cur.get("last_active", 0) > 60):
        _active_conn_id = conn_id
    print("[bridge] plugin connected: " + conn_id + " (active=" + str(_active_conn_id) + ")")
    # 启动该文档的 watcher 协程
    if WATCHER_ENABLED:
        asyncio.ensure_future(watcher_loop_conn(conn_id))
    try:
        async for message in websocket:
            try:
                msg = json.loads(message)
            except json.JSONDecodeError:
                continue
            cmd_id = msg.get("id")
            # hello 消息：插件连上后报 editorType + docName（文件名）
            if msg.get("type") == "hello":
                et = msg.get("editorType", "")
                dn = msg.get("docName", "")
                if conn_id in plugins:
                    plugins[conn_id]["editor_type"] = et
                    if dn:
                        plugins[conn_id]["doc_name"] = dn
                _send_plugin_log(conn_id, "桥已连接" + ("，watcher 运行中" if WATCHER_ENABLED else ""))
                continue
            if cmd_id and cmd_id in pending:
                entry = pending.pop(cmd_id)
                fut = entry["fut"] if isinstance(entry, dict) else entry
                if not fut.done():
                    fut.set_result(msg)
    except websockets.exceptions.ConnectionClosed:
        pass
    finally:
        # 清理该文档的连接 + 状态
        plugins.pop(conn_id, None)
        remove_rules(conn_id)
        if _active_conn_id == conn_id:
            # 活跃文档断开，切到其他还连着的
            _active_conn_id = next(iter(plugins), None)
        # 清理该文档的 pending
        for cmd_id, entry in list(pending.items()):
            e_conn = entry.get("conn_id") if isinstance(entry, dict) else None
            if e_conn == conn_id:
                fut = entry["fut"] if isinstance(entry, dict) else entry
                if not fut.done():
                    fut.set_result({"error": "plugin disconnected"})
                pending.pop(cmd_id, None)
        print("[bridge] plugin disconnected: " + conn_id)


async def handle_execute(request):
    try:
        data = await request.json()
    except Exception:
        return web.json_response({"error": "invalid json"}, status=400)

    tool = data.get("tool")
    if not tool:
        return web.json_response({"error": "missing tool"}, status=400)

    params = data.get("params", {})
    doc_id = data.get("doc_id") or _active_conn_id

    # list_docs：列出所有连接的文档
    if tool == "list_docs":
        docs = []
        for cid, info in plugins.items():
            r = _rules_registry.get(cid)
            di = info.get("doc_info") or {}
            docs.append({
                "doc_id": cid,
                "editor_type": info["editor_type"],
                "doc_name": info.get("doc_name", ""),
                "active": cid == _active_conn_id,
                "connected_at": info["connected_at"],
                "text_len": r.doc_state["text_len"] if r else 0,
                "slide_count": di.get("slideCount"),
                "paragraph_count": di.get("paragraphCount"),
                "table_count": di.get("tableCount"),
                "sheet_name": di.get("sheetName"),
                "row_count": di.get("rowCount"),
                "col_count": di.get("colCount"),
            })
        return web.json_response({"result": {"count": len(docs), "docs": docs, "active": _active_conn_id}})

    # 本地路由：get_context / ack_events 走 rules，按 doc_id 路由
    if tool == "get_context":
        if not doc_id or doc_id not in _rules_registry:
            return web.json_response({"error": "no such doc_id: " + str(doc_id), "available": list(_rules_registry.keys())}, status=404)
        return web.json_response({"result": get_rules(doc_id).get_context()})
    if tool == "ack_events":
        if not doc_id or doc_id not in _rules_registry:
            return web.json_response({"error": "no such doc_id: " + str(doc_id)}, status=404)
        result = get_rules(doc_id).ack_events(
            event_ids=params.get("event_ids"),
            ack_all=params.get("ack_all", False),
        )
        return web.json_response({"result": result})

    # 转发到插件：按 doc_id 路由
    if not doc_id or doc_id not in plugins:
        return web.json_response({"error": "no plugin connected for doc_id=" + str(doc_id), "available": list(plugins.keys())}, status=503)

    ws = plugins[doc_id]["ws"]
    plugins[doc_id]["last_active"] = time.time()
    cmd_id = data.get("id") or uuid.uuid4().hex
    timeout = float(data.get("timeout", 30))

    fut = loop.create_future()
    pending[cmd_id] = {"fut": fut, "conn_id": doc_id}

    try:
        await ws.send(json.dumps({"id": cmd_id, "tool": tool, "params": params}))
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
    docs = []
    for cid, info in plugins.items():
        r = _rules_registry.get(cid)
        docs.append({
            "doc_id": cid,
            "editor_type": info["editor_type"],
            "active": cid == _active_conn_id,
            "events_total": len(r.events) if r else 0,
            "unread": (len(r.events) - r._ack_cursor) if r else 0,
        })
    return web.json_response({
        "bridge": "running",
        "plugins_connected": len(plugins),
        "active_doc": _active_conn_id,
        "docs": docs,
        "pending_commands": len(pending),
        "watcher_enabled": WATCHER_ENABLED,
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
    print("[bridge] waiting for plugins... (multi-doc mode)")

    await asyncio.Future()  # run forever


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("\n[bridge] stopped")
