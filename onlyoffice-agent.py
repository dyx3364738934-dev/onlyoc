#!/usr/bin/env python
"""
onlyoffice-agent - 长轮询文档监视工具

工作模式：
  每轮拉 3 次文档快照（间隔 10 秒，总 30 秒），返回 3 次快照的对比摘要。
  AI agent 拿到摘要后思考：要不要动手改？要不要静默继续？
  决定后再调用本工具开始下一轮。

用法：
  python onlyoffice-agent.py [rounds]
    rounds: 本轮拉取次数（默认 3）

输出：JSON 格式的轮询摘要，包含：
  - 每次快照的时间戳/编辑器/文本长度/hash
  - 3 次之间有无变化
  - 变化摘要（新增/删除的行、文本增量）
  - 当前全文（第 3 次的快照）

依赖：无（只用标准库 urllib）
"""
import sys
import json
import time
import urllib.request
import urllib.error

BRIDGE_URL = "http://localhost:8766/execute"
INTERVAL = 10  # 每次拉取间隔（秒）


def fetch_snapshot():
    """拉取一次文档快照"""
    try:
        req = urllib.request.Request(
            BRIDGE_URL,
            data=json.dumps({"tool": "get_full_text"}).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        if "result" in data:
            r = data["result"]
            return {
                "ok": True,
                "timestamp": time.strftime("%H:%M:%S"),
                "editorType": r.get("editorType", ""),
                "text": r.get("text", ""),
                "textLen": r.get("textLength", len(r.get("text", ""))),
                "hash": _hash(r.get("text", "")),
                "paragraphCount": r.get("paragraphCount", 0)
            }
        elif "error" in data:
            return {"ok": False, "error": data["error"]}
        else:
            return {"ok": False, "error": "unknown response"}
    except urllib.error.URLError as e:
        return {"ok": False, "error": "bridge not running: " + str(e.reason)}
    except Exception as e:
        return {"ok": False, "error": str(e)}


def _hash(text):
    import hashlib
    return hashlib.md5(text.encode("utf-8")).hexdigest()[:8]


def _diff_lines(text1, text2):
    """对比两次文本，返回变化摘要"""
    if text1 == text2:
        return {"changed": False}

    lines1 = text1.split("\n")
    lines2 = text2.split("\n")

    added = []
    removed = []
    # 简单逐行对比（不是最优 diff，但够用）
    set2 = set(lines2)
    set1 = set(lines1)
    for line in lines2:
        if line not in set1 and line.strip():
            added.append(line[:80])
    for line in lines1:
        if line not in set2 and line.strip():
            removed.append(line[:80])

    return {
        "changed": True,
        "linesAdded": len(added),
        "linesRemoved": len(removed),
        "addedPreview": added[:5],  # 最多 5 行预览
        "removedPreview": removed[:5],
        "charDelta": len(text2) - len(text1)
    }


def run_round(num_fetches=3):
    """跑一轮：拉 num_fetches 次，返回摘要"""
    snapshots = []
    for i in range(num_fetches):
        snap = fetch_snapshot()
        snapshots.append(snap)
        if i < num_fetches - 1:
            time.sleep(INTERVAL)

    # 检查是否全部成功
    errors = [s for s in snapshots if not s.get("ok")]
    if errors:
        return {
            "round": "failed",
            "error": errors[0].get("error", "unknown"),
            "hint": "检查 bridge.py 是否在跑 + OnlyOffice 插件是否连着"
        }

    # 对比变化
    diffs = []
    any_change = False
    for i in range(1, len(snapshots)):
        d = _diff_lines(snapshots[i - 1]["text"], snapshots[i]["text"])
        diffs.append(d)
        if d["changed"]:
            any_change = True

    # 生成摘要
    last = snapshots[-1]
    summary = {
        "round": "ok",
        "fetchCount": num_fetches,
        "interval": INTERVAL,
        "anyChange": any_change,
        "timestamps": [s["timestamp"] for s in snapshots],
        "editorType": last["editorType"],
        "finalTextLen": last["textLen"],
        "finalHash": last["hash"],
        "diffs": diffs,
        "currentText": last["text"]  # 完整当前文本，供 AI 分析
    }

    # 如果有变化，加变化摘要
    if any_change:
        all_added = []
        all_removed = []
        for d in diffs:
            if d["changed"]:
                all_added.extend(d.get("addedPreview", []))
                all_removed.extend(d.get("removedPreview", []))
        summary["changeSummary"] = {
            "totalLinesAdded": len(all_added),
            "totalLinesRemoved": len(all_removed),
            "addedLines": all_added[:8],
            "removedLines": all_removed[:8]
        }

    return summary


if __name__ == "__main__":
    rounds = int(sys.argv[1]) if len(sys.argv) > 1 else 3
    result = run_round(rounds)
    print(json.dumps(result, ensure_ascii=False, indent=2))
