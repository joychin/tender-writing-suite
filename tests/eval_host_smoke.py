#!/usr/bin/env python3
r"""eval_host_smoke.py — 评测无头宿主客户端（evals/zcode_host.py）的协议配对电池 H01–H06。

不起 app-server：用假进程顶替 stdin，只测「请求—应答怎么配对」与「轮次算不算完成」，
零第三方依赖、不联网、不计费。

2026-12-03 真机事故（2.7.3 发版闸的全量评测）：D05 假红、D04 假绿。成因——请求 id 只扫
最近 200 行取最大值加一，app-server 的通知噪音一场会话几十行，一次全量评测攒几千行，
噪音一多 id 就回到 1、2 这种早先用过的小编号；`_rpc` 发完请求从头扫全部行，拿回了
T01／T02 会话早先的 session/messages 应答（留痕里的 token 数与 T01／T02 一字不差），
`_turn_done` 据此宣布轮次结束：判分落在模型还没开始干活时（假红），或落在上一次超时
尝试留下的产物上（假绿）。备忘里「整轮只回技能名的老抖动」多半同源。
动 zcode_host 的请求配对或轮次完成判定前先补用例。

H01 请求发出之前就在列表里的同 id 应答不被采纳（只认之后新到的）
H02 同一宿主实例内请求 id 只增不减（高噪音下也不回到小编号）
H03 等不到应答：等满 wait 返回 None，不抛
H04 轮次完成判定：中间步骤（finish=tool-calls）不算、下一条 step-start 不算、最后的 stop 文本才算
H05 baseline 之前已有的 assistant 消息不算本次轮次
H06 时限内等不到最终回答抛 TurnTimeout（台架对它不重试：那个会话还在跑，再起一个会抢同一工作区）
"""
import json
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "evals"))
import zcode_host as zh  # noqa: E402

PASS, FAIL = [], []


def check(name, cond, detail=""):
    (PASS if cond else FAIL).append(f"{name}{(' — ' + detail) if detail and not cond else ''}")


class _FakeIn:
    def __init__(self, on_write):
        self.on_write, self.sent = on_write, []

    def write(self, s):
        self.sent.append(json.loads(s))
        if self.on_write:
            self.on_write(self.sent[-1])

    def flush(self):
        pass


class _FakeProc:
    def __init__(self, on_write=None):
        self.stdin = _FakeIn(on_write)


def _host(lines=None, on_write=None):
    """绕过 __init__（它会起 app-server 进程），只装 _rpc 用得到的两个字段。"""
    h = object.__new__(zh.ZcodeHost)
    h.proc, h.lines = _FakeProc(on_write), list(lines or [])
    return h


def _noise(n):
    return [json.dumps({"method": "mcp.server.connect.started", "n": i}) for i in range(n)]


def main() -> int:
    # ---- H01 陈旧同 id 应答 ----
    stale = json.dumps({"id": 7, "result": {"messages": [{"info": {"role": "assistant", "finish": "stop"}}]}})
    fresh = json.dumps({"id": 7, "result": {"messages": [{"info": {"role": "assistant", "finish": "tool-calls"}}]}})
    h = _host([stale], on_write=lambda req: h.lines.append(fresh))  # 新应答在请求发出后到达
    r = h._rpc(7, "session/messages", {"sessionId": "sess-NEW"}, wait=5)
    check("H01 请求之前就在列表里的同 id 应答不被采纳，只认之后新到的",
          bool(r) and r.get("result", {}).get("messages") == [{"info": {"role": "assistant", "finish": "tool-calls"}}],
          f"拿到的是：{json.dumps(r, ensure_ascii=False)[:160]}")
    h2 = _host([stale])  # 新应答永远不到：宁可等满返回 None，也不拿旧的充数
    t0 = time.time()
    r2 = h2._rpc(7, "session/messages", {"sessionId": "sess-NEW"}, wait=1)
    check("H01b 等不到新应答：等满返回 None，不拿旧的充数",
          r2 is None and time.time() - t0 >= 0.9, f"返回 {r2}，用时 {time.time() - t0:.1f}s")

    # ---- H02 id 只增不减 ----
    h3 = _host()
    ids = []
    for i in range(60):
        h3.lines += _noise(5 if i % 2 else 250)  # 一半的轮次最近 200 行全是噪音
        try:
            ids.append(h3._next_id())
        except Exception as exc:  # noqa: BLE001
            ids.append(f"异常 {type(exc).__name__}")
    check("H02 同一宿主内请求 id 只增不减（高噪音下也不回到早先的小编号）",
          all(isinstance(x, int) for x in ids) and len(set(ids)) == len(ids)
          and ids == sorted(ids) and ids[0] == 1, str(ids[:8]))

    # ---- H03 等不到应答不抛（H01b 已证返回 None；这里确认 error 应答原样带回）----
    err = json.dumps({"id": 3, "error": {"code": -32000, "message": "Session not found"}})
    h4 = _host([], on_write=lambda req: h4.lines.append(err))
    r4 = h4._rpc(3, "session/send", {"sessionId": "x"}, wait=5)
    check("H03 error 应答原样带回（由调用方决定怎么处置）",
          bool(r4) and "error" in r4 and r4["error"]["code"] == -32000)

    # ---- H04 轮次完成判定（消息形状取自 2026-12-03 探针：每步一条 assistant 消息）----
    step_tool = {"info": {"role": "assistant", "finish": "tool-calls"},
                 "parts": [{"type": "step-start"}, {"type": "reasoning", "text": "载入技能"},
                           {"type": "tool", "toolName": "Skill"}, {"type": "step-finish"}]}
    step_running = {"info": {"role": "assistant"}, "parts": [{"type": "step-start"}]}
    step_final = {"info": {"role": "assistant", "finish": "stop", "tokens": {"total": 12}},
                  "parts": [{"type": "step-start"}, {"type": "text", "text": "完成"}, {"type": "step-finish"}]}
    user = {"info": {"role": "user"}, "parts": [{"type": "text", "text": "写技术方案"}]}
    done1, _ = zh.ZcodeHost._turn_done([user, step_tool, step_running], 0)
    done2, last2 = zh.ZcodeHost._turn_done([user, step_tool, step_running, step_final], 0)
    check("H04 中间步骤（tool-calls）与进行中的一步都不算完成，最后的 stop 文本才算",
          not done1 and done2 and last2["text"] == "完成" and last2["finish"] == "stop"
          and last2["tokens"] == {"total": 12}, f"{done1} {done2} {last2}")

    # ---- H05 baseline ----
    done5, _ = zh.ZcodeHost._turn_done([user, step_final, user, step_tool, step_running], 1)
    done5b, last5 = zh.ZcodeHost._turn_done([user, step_final, user, step_tool, step_final], 1)
    check("H05 baseline 之前已有的 assistant 消息不算本次轮次",
          not done5 and done5b and last5["text"] == "完成", f"{done5} {done5b}")

    # ---- H06 轮次超时抛 TurnTimeout（台架对它不重试：那个会话还在跑，再起一个会抢工作区）----
    h6 = _host()
    h6._rpc = lambda *a, **k: {"result": {}}
    h6._messages = lambda sid: [user, step_running]  # 永远停在「进行中的一步」
    raised = None
    try:
        h6.run_turn("sess-X", "写技术方案", timeout=0.5)
    except Exception as exc:  # noqa: BLE001
        raised = exc
    check("H06 时限内等不到最终回答抛 TurnTimeout（与断连分开处置）",
          isinstance(raised, zh.TurnTimeout) and "未完成" in str(raised), f"{type(raised).__name__}: {raised}")

    print(f"=== eval_host_smoke：PASS {len(PASS)} / FAIL {len(FAIL)}===")
    for f in FAIL:
        print("  ✗", f)
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
