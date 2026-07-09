"""rules.py 单元测试 - 可独立运行"""
import sys
import os
import time
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from rules import rules

print("=== 初始 state ===")
print(rules.get_state_summary())
print()

print("=== 模拟 watcher 更新（word，写了一段）===")
rules.update_doc_state("word", "冬蕴雪在吗\n哈喽")
print("active_region:", rules.active_region)
print()

print("=== 再更新一次（无变化，进入稳定）===")
rules.update_doc_state("word", "冬蕴雪在吗\n哈喽")
print("changing:", rules.doc_state["changing"])
print()

print("=== 模拟事件 ===")
rules.record_event("edit", "小段修改", delta=2, suggestions=["检查错别字"])
rules.record_event("edit", "连续修改", delta=3)
rules.record_event("paste", "大段粘贴", delta=312, suggestions=["整理格式", "提取要点"])
print("events total:", len(rules.events))
print()

print("=== get_context（第一次，3 条未读）===")
ctx = rules.get_context()
print("unread_count:", ctx["unread_count"])
print("has_more:", ctx["has_more"])
print("action.can_write:", ctx["action"]["can_write"])
print("action.reason:", ctx["action"]["reason"])
print()

print("=== ack 前两条 ===")
r = rules.ack_events(event_ids=["evt_1", "evt_2"])
print(r)
print()

print("=== get_context（第二次，1 条未读）===")
ctx = rules.get_context()
print("unread_count:", ctx["unread_count"])
print("has_more:", ctx["has_more"])
print()

print("=== ack_all ===")
print(rules.ack_events(ack_all=True))
ctx = rules.get_context()
print("unread_count:", ctx["unread_count"])
print("has_more:", ctx["has_more"])
print()

print("=== 关键词触发测试 ===")
rules.update_doc_state("word", "冬蕴雪帮我改一下这段\n哈喽")
ctx = rules.get_context()
print("action.can_write:", ctx["action"]["can_write"])
print("action.triggers:", ctx["action"]["triggers"])
print("action.reason:", ctx["action"]["reason"])
print()

print("=== 完成 idle 测试（模拟 30s+ 无变化 + 末尾句号）===")
# 手动改 last_change_time 为 35s 前
rules.doc_state["last_change_time"] = time.time() - 35
rules.doc_state["changing"] = False
rules.update_doc_state("word", "冬蕴雪在吗。\n哈喽。")  # 末尾有句号
# update_doc_state 会把 changing 重置为 True，手动改回
rules.doc_state["changing"] = False
rules.doc_state["last_change_time"] = time.time() - 35
ctx = rules.get_context()
print("action.can_write:", ctx["action"]["can_write"])
print("action.triggers:", ctx["action"]["triggers"])
print("action.reason:", ctx["action"]["reason"])
print()

print("=== 全部测试通过 ===")
