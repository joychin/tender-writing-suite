#!/usr/bin/env python3
"""zcode_host.py — ZCode app-server 协议客户端（evals 的无头宿主）。

为什么存在：CLI `-p` 无头跑锁定登录计划下发的默认模型。2026-11-29 时 deepseek-flash 的
思考内容回放字段与中转端点要求的 `reasoning_text` 契约不匹配，长工具循环确定性 400
（traceId 952d46ab…），当时按会话 setModel 切到 gpt-flash 避开；**2026-12-04 实测该契约
问题已不存在**（deepseek-flash/low 四步工具迭代干净走完，宿主 app 升级后修复），且用户
指示评测改回 deepseek-flash（＝deepseek-4.1-flash）——现缺省即 deepseek-flash/low
（理由见 MODEL_DEEPSEEK_FLASH 注释；setModel 必须显式给 reasoningLevel，"enabled" 不被
deepseek-flash 接受）。GLM-5.3-Flash 不在 CLI 注册表里，那是桌面侧火山通道的模型，CLI
的模型清单由登录计划下发。

协议未文档化，应答形状是 2026-11-29 用 Zod 报错逐形状试探钉住的（桌面客户端同款
应答）：
- session/create 的 params.workspace = {workspacePath, workspaceKey}；
- 服务端反请求 session/requestRuntimePreferences（runtime-materialization 与
  user-execution 两个 scope 都要答）与 interaction/requestOfficialMcpAuthHeaders，
  应答形状 _PREF 三字段（答错服务端静默重发，会话永远到不了 ready——这是最容易踩的坑）；
- session/setModel 的 params.model = {providerId, modelId, options:{reasoningLevel}}——
  options 缺了注册表键对不上，报「Provider Registry 中不存在 Model」；
- 轮次完成判定：session/messages 里最后一条 assistant 的 info.finish == "stop"，
  文本在 parts[].text（type=="text"），tokens 在 info.tokens。每个模型步骤是一条独立的
  assistant 消息：中间步骤 finish=="tool-calls"、带 tool 部件、没有正文，不算完成
  （2026-12-03 探针实测，形状钉在 tests/eval_host_smoke.py H04）；
- 请求—应答配对：数字 id 由实例内计数器只增不减地发；应答只在请求发出之后新到的行里找。
  2026-12-03 事故：改前 id 只扫最近 200 行取最大值加一，噪音一多就回到早先用过的小编号，
  `_rpc` 又从头扫全部行——拿回了别的会话的同 id 应答，一场全量评测里 D05 假红（判分时
  模型刚载入技能）、D04 假绿（判在上一次超时尝试留下的产物上），留痕的 token 数与 T01／
  T02 一字不差是破案线索。配对规则改动前先跑 tests/eval_host_smoke.py。
宿主 app 升级后协议若漂移，按本 docstring 的探针路径重新钉形状。

用法（台架经 ZcodeHost 类调用；独立冒烟）：
  python3 evals/zcode_host.py "用 Bash 执行 echo hi 然后只回复完成"
"""
import json
import os
import subprocess
import sys
import threading
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BUNDLED_CLI = "/Applications/ZCode.app/Contents/Resources/glm/zcode.cjs"

# 注册表内可用模型（2026-11-29 实测：仅登录计划下发的两个；GLM-5.3-Flash 不在其中）
# deepseek-flash＝deepseek-4.1-flash（用户 2026-12-04 指明；评测用它——2026-12-04 定）。
# 契约要点：deepseek-flash 的 setModel 必须带显式 reasoningLevel，"enabled"（gpt-flash 的
# 取值）不被接受，"low" 实测通过（"off" 也不行；2026-12-04 逐值扫注册表坐实）；
# 2026-11-29 记录的「思考回放 reasoning_text 契约→长工具循环确定性 400」在 2026-12-04
# 实测已不存在（四步工具迭代干净走完，宿主 app 升级后契约修复）。
MODEL_DEEPSEEK_FLASH = {"providerId": "730a25ee-d03f-4eb9-967b-3abb2e866b5a",
                        "modelId": "deepseek-flash", "reasoningLevel": "low"}
MODEL_GPT_FLASH = {"providerId": "730a25ee-d03f-4eb9-967b-3abb2e866b5a",
                   "modelId": "gpt-flash", "reasoningLevel": "enabled"}

# 服务端反请求的应答形状（桌面客户端同款；三字段缺一会话到不了 ready）
_PREF = {"appControlEnabled": False,
         "askUserQuestionAutoResolutionEnabled": True,
         "nativeSearchEnhancementsEnabled": False}


class TurnTimeout(RuntimeError):
    """轮次在时限内没等到最终回答。与断连不同：重试只会多起一个会话抢同一工作区，
    所以台架对它不重试，直接按失败报。"""


class ZcodeHost:
    """一个 app-server 进程管多个会话；每个会话独立 cwd/上下文。"""

    def __init__(self, model=None, env_extra=None):
        cli = os.environ.get("ZCODE_CLI") or BUNDLED_CLI
        if "{node}" in cli or cli.endswith(".cjs"):
            cmd = ["node", cli]
        else:
            cmd = [cli]
        env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1")
        env.update(env_extra or {})
        self.proc = subprocess.Popen(cmd + ["app-server"], stdin=subprocess.PIPE,
                                     stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                                     text=True, env=env)
        self.model = model or dict(MODEL_DEEPSEEK_FLASH)
        self.lines = []
        self._rid = 0  # 请求 id 计数器：实例内只增不减
        self._answered = set()
        self._closed = False
        self._reader = threading.Thread(target=self._read, daemon=True)
        self._reader.start()
        self._answerer = threading.Thread(target=self._auto_answer, daemon=True)
        self._answerer.start()
        time.sleep(2)  # 等协议握手

    # ---- 底层 ----
    def _read(self):
        for ln in self.proc.stdout:
            self.lines.append(ln.strip())

    def _send_raw(self, obj):
        self.proc.stdin.write(json.dumps(obj) + "\n")
        self.proc.stdin.flush()

    def _auto_answer(self):
        """持续应答服务端反请求（按行位置推进——服务端重发同 id 时也要再答；
        未知方法同样先按 PREF 答，形状不符时服务端会重发，可见于日志）。"""
        pos = 0
        while not self._closed:
            for i in range(pos, len(self.lines)):
                ln = self.lines[i]
                if '"id":"server-' not in ln:
                    continue
                try:
                    o = json.loads(ln)
                except Exception:
                    continue
                rid = o.get("id")
                if rid is None or "method" not in o:
                    continue
                self._send_raw({"id": rid, "result": dict(_PREF)})
            pos = len(self.lines)
            time.sleep(0.3)

    def _next_id(self) -> int:
        """请求 id：实例内只增不减。app-server 的反请求 id 是「server-」开头的字符串，
        数字 id 全是我们的——不复用，就不会拿错应答（2026-12-03 事故见文件头）。"""
        self._rid = getattr(self, "_rid", 0) + 1
        return self._rid

    def _rpc(self, rid, method, params, wait=20):
        # 只认请求发出之后新到的行：self.lines 攒着整场评测的全部应答，从头扫会拿回
        # 早先别的会话、同一个 id 的应答——判分落在模型还没干活或上一次尝试的产物上
        start = len(self.lines)
        self._send_raw({"id": rid, "method": method, "params": params})
        end = time.time() + wait
        while time.time() < end:
            for ln in self.lines[start:]:
                try:
                    o = json.loads(ln)
                except Exception:
                    continue
                if o.get("id") == rid and ("result" in o or "error" in o):
                    return o
            time.sleep(0.3)
        return None

    # ---- 会话 ----
    def create_session(self, cwd) -> str:
        """建会话（等 lifecycle 出现即算建好；ready 由 auto_answer 的应答推动）。

        建好即切 yolo 权限模式（对齐 CLI -p 的缺省；否则写文件类工具调用会挂权限
        确认，无头侧没人应答就等于拒绝）。"""
        before = len(self.lines)
        self._rpc(self._next_id(), "session/create",
                  {"workspace": {"workspacePath": str(cwd), "workspaceKey": str(cwd)}}, wait=10)
        end = time.time() + 15
        while time.time() < end:
            for ln in self.lines[before:]:
                if "lifecycle" in ln and "sessionId" in ln:
                    sid = json.loads(ln)["params"]["sessionId"]
                    self._rpc(self._next_id(), "session/setMode",
                              {"sessionId": sid, "mode": "yolo"}, wait=10)
                    return sid
            time.sleep(0.2)
        raise RuntimeError("session/create 未返回 sessionId")

    def run_turn(self, sid, content, timeout=600):
        """发一轮并等到 assistant finish=stop/error。返回 {text, tokens, finish, model}。"""
        baseline = self._assistant_count(sid)
        rid = self._next_id()
        r = self._rpc(rid, "session/send", {"sessionId": sid, "content": content}, wait=20)
        if r is None:
            raise RuntimeError("session/send 无应答")
        if "error" in r:
            raise RuntimeError(f"session/send 被拒: {json.dumps(r['error'], ensure_ascii=False)[:200]}")
        end = time.time() + timeout
        while time.time() < end:
            msgs = self._messages(sid)
            done, last = self._turn_done(msgs, baseline)
            if done:
                return last
            time.sleep(3)
        # 超时是明确的失败，不是可以换会话重来的故障：那个会话还在跑（宿主不会因为客户端
        # 不等了就停掉它），在同一工作区再起一个会话，两个会话抢着改同一批文件
        # （2026-12-03 D03 工作区里出现过「技术方案_更新版.docx」）。时限给够，超了就报。
        raise TurnTimeout(f"轮次 {timeout}s 未完成（模型还在跑或宿主卡住；时限按用例的 timeout 给）")

    def _messages(self, sid):
        r = self._rpc(self._next_id(), "session/messages", {"sessionId": sid}, wait=15)
        if r and "result" in r:
            return r["result"].get("messages", [])
        return []

    def _assistant_count(self, sid):
        return sum(1 for m in self._messages(sid)
                   if (m.get("info") or {}).get("role") == "assistant")

    @staticmethod
    def _turn_done(msgs, baseline):
        """轮次完成 = 第 baseline 条之后出现了 finish 为 stop/error/aborted 的 assistant 消息。"""
        assistants = [m for m in msgs if (m.get("info") or {}).get("role") == "assistant"]
        for m in assistants[baseline:]:
            finish = (m.get("info") or {}).get("finish")
            if finish in ("stop", "error", "aborted"):
                text = "\n".join(p.get("text", "") for p in m.get("parts", [])
                                 if p.get("type") == "text")
                return True, {"text": text, "finish": finish,
                              "tokens": (m.get("info") or {}).get("tokens"),
                              "model": (m.get("info") or {}).get("model"),
                              "error": m.get("info", {}).get("error")}
        return False, None

    def set_model(self, sid):
        m = self.model
        r = self._rpc(self._next_id(), "session/setModel",
                      {"sessionId": sid,
                       "model": {"providerId": m["providerId"], "modelId": m["modelId"],
                                 "options": {"reasoningLevel": m["reasoningLevel"]}}}, wait=15)
        if r and "error" in r:
            raise RuntimeError(f"setModel 失败: {json.dumps(r['error'], ensure_ascii=False)[:200]}")

    def close(self):
        self._closed = True
        try:
            self.proc.kill()
        except Exception:
            pass

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()


def main() -> int:
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    cwd = os.environ.get("ZCODE_EVAL_CWD") or os.getcwd()
    with ZcodeHost() as host:
        sid = host.create_session(cwd)
        host.set_model(sid)
        r = host.run_turn(sid, sys.argv[1], timeout=300)
        print(json.dumps(r, ensure_ascii=False, indent=1)[:2000])
    return 0


if __name__ == "__main__":
    sys.exit(main())
