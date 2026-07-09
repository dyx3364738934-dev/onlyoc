"""
rules.py - onlyoc 规则引擎 + 伪轮询状态管理

职责：
1. 加载 rules_config.json（热加载）
2. 记录文档变化事件（bridge.watcher 调用 record_event）
3. 评估当前文档状态，决定 AI 是否可写、哪些区域安全（evaluate）
4. 伪轮询：维护 ack 游标，AI 调 get_context 拿增量，ack_events 推进游标

不依赖 OnlyOffice、不依赖网络，可独立测试。
"""
import json
import os
import time
import hashlib
import threading


CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "rules_config.json")


def _default_config():
    return {
        "safe_window_seconds": 180,
        "active_region_radius": 2,
        "completion_idle_seconds": 30,
        "keywords": ["@小雪", "冬蕴雪", "小雪帮我", "小雪看看", "@ai", "小雪"],
        "completion_punctuation": ["。", "！", "？", "…", "\n\n"],
        "max_events": 50,
        "event_coalesce_seconds": 5,
    }


class Rules:
    def __init__(self, config_path=CONFIG_PATH):
        self.config_path = config_path
        self.config = _default_config()
        self._config_mtime = 0
        self._load_config()

        # 事件队列
        self.events = []          # [{id, ts, type, summary, delta, suggestions, ...}]
        self._event_seq = 0       # 自增 id
        self._ack_cursor = 0      # AI 已 ack 的事件 index（在 self.events 里的位置）

        # 文档状态（watcher 持续更新）
        self.doc_state = {
            "editor_type": "",
            "text": "",
            "text_len": 0,
            "hash": "",
            "paragraphs": [],         # Word/PPT 用
            "last_change_time": 0,
            "last_stable_time": 0,    # 最后一次进入稳定的时间
            "changing": False,
        }

        # 活跃区域
        self.active_region = None    # {"unit": "paragraph"/"cell"/"slide", "index": int, "radius": int}

        # watcher 运行状态（每文档独立）
        self.watcher_runtime = {
            "last_stable_hash": None,
            "last_stable_len": 0,
            "last_notify_time": 0,
        }

        self._lock = threading.RLock()   # 可重入锁：get_context 调 evaluate，update_doc_state 调 _locate

    # ===== 配置热加载 =====
    def _load_config(self):
        try:
            mtime = os.path.getmtime(self.config_path)
            if mtime != self._config_mtime:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                # 过滤掉 _comment 等非参数字段
                self.config = {k: v for k, v in cfg.items() if not k.startswith("_")}
                self._config_mtime = mtime
        except Exception as e:
            print("[rules] config load failed, using default:", e)

    def reload_config(self):
        self._load_config()

    # ===== 事件记录 =====
    def record_event(self, event_type, summary, delta=0, suggestions=None, extra=None):
        """watcher 调用，记录文档变化事件"""
        self._load_config()
        with self._lock:
            # 合并：最近 event_coalesce_seconds 内的同类型事件合并
            now = time.time()
            if self.events:
                last = self.events[-1]
                if (last["type"] == event_type and
                        now - last["ts"] < self.config.get("event_coalesce_seconds", 5)):
                    last["ts"] = now
                    last["summary"] = summary
                    last["delta"] += delta
                    if suggestions:
                        last["suggestions"] = list(set((last.get("suggestions") or []) + suggestions))
                    return

            self._event_seq += 1
            evt = {
                "id": "evt_" + str(self._event_seq),
                "seq": self._event_seq,
                "ts": now,
                "ts_str": time.strftime("%H:%M:%S"),
                "type": event_type,
                "summary": summary,
                "delta": delta,
                "suggestions": suggestions or [],
            }
            if extra:
                evt.update(extra)
            self.events.append(evt)
            # 截断
            max_events = self.config.get("max_events", 50)
            if len(self.events) > max_events:
                overflow = len(self.events) - max_events
                self.events = self.events[overflow:]
                self._ack_cursor = max(0, self._ack_cursor - overflow)

    # ===== 文档状态更新（watcher 调用）=====
    def update_doc_state(self, editor_type, text):
        """watcher 每次 poll 到新文本时调用"""
        self._load_config()
        with self._lock:
            now = time.time()
            new_hash = hashlib.md5(text.encode("utf-8")).hexdigest()

            # 规范化换行符（OnlyOffice GetText 可能返回带 \r 的文本）
            clean = text.replace("\r\n", "\n").replace("\r", "")
            sep = "\f" if editor_type == "slide" else "\n"
            paragraphs = clean.split(sep) if clean else []

            old_hash = self.doc_state["hash"]
            old_paragraphs = self.doc_state.get("paragraphs", [])

            # 检测变化
            changed = (new_hash != old_hash)

            self.doc_state["editor_type"] = editor_type
            self.doc_state["text"] = text
            self.doc_state["text_len"] = len(text)
            self.doc_state["hash"] = new_hash
            self.doc_state["paragraphs"] = paragraphs

            if changed:
                self.doc_state["last_change_time"] = now
                self.doc_state["changing"] = True
                # 定位活跃区域
                self.active_region = self._locate_active_region(editor_type, old_paragraphs, paragraphs)
            else:
                if self.doc_state["changing"]:
                    # 进入稳定
                    idle_required = self.config.get("completion_idle_seconds", 30)
                    if now - self.doc_state["last_change_time"] >= idle_required:
                        self.doc_state["changing"] = False
                        self.doc_state["last_stable_time"] = now
                self.active_region = None if not self.doc_state["changing"] else self.active_region

    def _locate_active_region(self, editor_type, old_paras, new_paras):
        """对比前后段落，定位活跃区域"""
        radius = self.config.get("active_region_radius", 2)
        if editor_type == "slide":
            # PPT: 找变化的幻灯片 index
            for i, p in enumerate(new_paras):
                if i >= len(old_paras) or old_paras[i] != p:
                    return {"unit": "slide", "index": i, "radius": 0}
            if len(new_paras) > len(old_paras):
                return {"unit": "slide", "index": len(old_paras), "radius": 0}
            return None

        # Word/Excel: 找第一个变化的段落
        for i, p in enumerate(new_paras):
            if i >= len(old_paras) or old_paras[i] != p:
                return {"unit": "paragraph" if editor_type == "word" else "cell",
                        "index": i, "radius": radius}
        if len(new_paras) > len(old_paras):
            return {"unit": "paragraph" if editor_type == "word" else "cell",
                    "index": len(old_paras), "radius": radius}
        return None

    # ===== 评估：决定 AI 能否写、哪些区域安全 =====
    def evaluate(self):
        """评估当前文档状态，返回 Action"""
        self._load_config()
        with self._lock:
            now = time.time()
            cfg = self.config
            editor_type = self.doc_state["editor_type"]
            text = self.doc_state["text"]
            changing = self.doc_state["changing"]
            last_change = self.doc_state["last_change_time"]

            # 触发条件判断
            triggers = []

            # 1. 关键词检测
            keyword_found = None
            for kw in cfg.get("keywords", []):
                if kw in text:
                    keyword_found = kw
                    break
            if keyword_found:
                triggers.append({
                    "type": "keyword",
                    "detail": '关键词 "' + keyword_found + '"',
                    "can_write": True,
                    "safe_all": True,   # 关键词指令默认全文档可写
                })

            # 2. 3 分钟无变化
            safe_window = cfg.get("safe_window_seconds", 180)
            if not changing and last_change > 0 and (now - last_change) >= safe_window:
                triggers.append({
                    "type": "idle",
                    "detail": str(safe_window) + "秒无变化",
                    "can_write": True,
                    "safe_all": True,
                })

            # 3. 完成信号（idle 达到 completion_idle + 末尾有结构标点）
            if not changing and last_change > 0:
                idle = now - last_change
                idle_required = cfg.get("completion_idle_seconds", 30)
                if idle >= idle_required:
                    # 检查最后段落是否有完成标点（\n\n 在 split 后不会出现，过滤掉）
                    paras = [p for p in self.doc_state["paragraphs"] if p.strip()]
                    if paras:
                        last_para = paras[-1]
                        puncts = [p for p in cfg.get("completion_punctuation", []) if p != "\n\n"]
                        has_punct = any(last_para.rstrip().endswith(p) for p in puncts)
                        if has_punct:
                            triggers.append({
                                "type": "completion",
                                "detail": "段落完成信号（" + str(int(idle)) + "s idle + 标点）",
                                "can_write": True,
                                "safe_all": False,  # 只安全完成的那段
                            })

            # 决策
            can_write = any(t["can_write"] for t in triggers)
            reason = "；".join(t["detail"] for t in triggers) if triggers else "无触发条件"

            # 计算安全区域
            safe_regions = []
            if can_write:
                for t in triggers:
                    if t.get("safe_all"):
                        # 全文档安全 - 理论上覆盖所有
                        safe_regions = [{"unit": "all", "index": -1, "radius": -1}]
                        break
                    elif t["type"] == "completion" and self.active_region:
                        # 完成信号 - 只安全完成的段落
                        safe_regions.append({
                            "unit": self.active_region["unit"],
                            "index": self.active_region["index"],
                            "radius": 0,
                        })

            # 保护区（无论能否写，都标注活跃区域供 AI 避开）
            protected = None
            if changing and self.active_region:
                protected = self.active_region

            return {
                "can_write": can_write,
                "reason": reason,
                "triggers": [t["type"] for t in triggers],
                "safe_regions": safe_regions,
                "protected_region": protected,
                "changing": changing,
                "idle_seconds": int(now - last_change) if last_change > 0 else 0,
                "editor_type": editor_type,
            }

    # ===== 伪轮询：get_context / ack_events =====
    def get_context(self):
        """AI 调用，返回增量上下文 + Action。本地处理，不转发插件。"""
        with self._lock:
            unread = self.events[self._ack_cursor:]
            action = self.evaluate()
            return {
                "doc_info": {
                    "editor_type": self.doc_state["editor_type"],
                    "text_len": self.doc_state["text_len"],
                    "paragraph_count": len(self.doc_state["paragraphs"]),
                    "hash": self.doc_state["hash"][:8],
                },
                "unread_events": unread,
                "unread_count": len(unread),
                "action": action,
                "has_more": len(unread) > 0,   # 伪轮询信号
                "ack_cursor": self._ack_cursor,
                "total_events": len(self.events),
            }

    def ack_events(self, event_ids=None, ack_all=False):
        """AI 处理完后 ack，推进游标"""
        with self._lock:
            if ack_all:
                self._ack_cursor = len(self.events)
                return {"acked": "all", "cursor": self._ack_cursor}
            if not event_ids:
                return {"error": "需要 event_ids 或 ack_all=true"}
            # 找到这些事件的最大 seq，推进游标到该位置之后
            acked = []
            max_idx = self._ack_cursor
            for eid in event_ids:
                for i in range(self._ack_cursor, len(self.events)):
                    if self.events[i]["id"] == eid:
                        if i + 1 > max_idx:
                            max_idx = i + 1
                        acked.append(eid)
                        break
            self._ack_cursor = max_idx
            return {"acked": acked, "cursor": self._ack_cursor, "remaining": len(self.events) - max_idx}

    def get_state_summary(self):
        """bridge /status 端点用"""
        with self._lock:
            return {
                "events_total": len(self.events),
                "unread": len(self.events) - self._ack_cursor,
                "changing": self.doc_state["changing"],
                "active_region": self.active_region,
                "editor_type": self.doc_state["editor_type"],
            }


# 单例（兼容旧代码的 bridge 直接 import）
rules = Rules()

# 多文档：每文档一份 Rules 实例
_rules_registry = {}


def get_rules(conn_id):
    """获取指定文档的 Rules 实例，不存在则创建"""
    if conn_id not in _rules_registry:
        _rules_registry[conn_id] = Rules()
    return _rules_registry[conn_id]


def remove_rules(conn_id):
    """文档断开时清理"""
    _rules_registry.pop(conn_id, None)


def all_rules():
    """返回 {conn_id: Rules} 字典"""
    return dict(_rules_registry)
