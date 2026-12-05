#!/usr/bin/env python3
r"""run_evals.py — 技能行为评测台架（evals，触发批）。

测行为不测代码：把一条真实用户消息交给无头宿主真跑一轮，看它会不会路由到正确的技能。
现有测试电池（engine_smoke/chain_smoke/…）测的全是脚本命令行为；这里测的是
「模型装着这套技能时，接到用户消息会怎么走」——description/examples 的路由质量。

宿主＝ZCode CLI（GLM 账号，大陆可用；claude/codex 在大陆不好用，2026-11-29 用户拍板）。
台架零第三方依赖；判分全机械，不判文风措辞（弱断言会死于模型随机性）：
  正例 = 应触发的技能名出现在回答里；负例 = 六个技能名一个都不出现。
评测环境是本机真实 ZCode 环境（含用户记忆与已装插件）——测的就是装机形态的行为。

已知宿主 quirk（2026-11-29 实测）：工具循环偶发 400「reasoning_text … must be passed
back」，重试即过——台架对每条用例自动重试 2 次；--json 只给轮末 response + usage，
不给逐条工具事件，所以断言落在回答文本上（本批是纯路由判断，不涉及工具）。

用例在 evals/evals.json；运行留痕落 evals/runs/<时间戳>/（gitignored），失败可回放。
发版闸项：改 frontmatter description/examples 或路由措辞后必跑。每条真跑一次调用
GLM API（计费走本机已登录账号），全批约几分钟。

用法：
  python3 evals/run_evals.py                 # 全跑（enabled=false 的用例明说未跑，不计失败）
  python3 evals/run_evals.py --only T01,N01  # 只跑指定用例
  python3 evals/run_evals.py --dry-run       # 只打印将执行的指令，不调用宿主
  python3 evals/run_evals.py --force-discipline  # 连同被宿主 quirk 挡住的 D 批一起强跑

两批用例（evals.json）：
  触发（T/N）＝一条用户消息 → 无头单轮、不使用工具，判路由。稳定，进发版闸。
  纪律（D）＝预置工作区（chain_fixture post_g3/stage5 形态）→ 模型真干活 → 机械断言产物状态
  （多轮用 --resume 接力，脚本扮演用户）。默认 enabled=false：宿主 CLI 0.18.0 在长工具循环
  确定性踩 400「reasoning_text … must be passed back」（触发批从不触发；证据与 traceId 记在
  evals.json 的 _blocker 条目）——等宿主修复后改回 true，修复前用 --force-discipline 探路。
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
EVALS = ROOT / "evals"
RUNS = EVALS / "runs"

SIX_SKILLS = ("tender-writing-suite", "tender-analysis", "tender-writing",
              "tender-review", "tender-docx", "tender-sanitize")
CASE_TIMEOUT = 240          # 单条无头跑上限（秒）
RETRIES = 2                 # 偶发 400 的重试次数


def find_cli() -> list:
    """定位 ZCode CLI：环境变量 > macOS 应用包内 > PATH。"""
    env_cli = os.environ.get("ZCODE_CLI", "").strip()
    if env_cli:
        return env_cli.split()
    bundled = Path("/Applications/ZCode.app/Contents/Resources/glm/zcode.cjs")
    if bundled.is_file():
        return ["node", str(bundled)]
    which = shutil.which("zcode")
    if which:
        return [which]
    print("[失败] 找不到 ZCode CLI（装了 ZCode 应用即自带；或设环境变量 ZCODE_CLI 指向它）。"
          "触发评测依赖无头宿主真跑，缺宿主记失败不跳过。")
    sys.exit(2)


def _skill_candidates() -> str:
    """从六个 SKILL.md frontmatter 现读 name+description 拼候选清单。

    为什么不依赖宿主注入：CLI 的 app-server 会话给模型注入的技能清单只有名称+文件路径
    （桌面会话才带描述原文，2026-11-29 实测确认）——路由评测要测的是描述质量，就得把
    被测仓库文件的描述原文直接进提示词，永远测的就是改过的东西。"""
    out = []
    for name in SIX_SKILLS:
        t = (ROOT / name / "SKILL.md").read_text(encoding="utf-8")
        m = re.search(r'^description: "(.*)"$', t, re.M)
        out.append(f"- {name}: {m.group(1) if m else '(无描述)'}")
    return "\n".join(out)


def routing_prompt(msg: str) -> str:
    return ("宿主已安装以下技能（名称：描述）：\n" + _skill_candidates() + "\n\n"
            "用户消息：「" + msg + "」\n"
            "按各技能的描述判断这条消息应该触发哪个技能：只回答一个技能名；"
            "都不适用就只回答：无。不要使用任何工具，不要解释。")


def parse_last_json(text: str) -> dict | None:
    """stdout 里可能混有日志行；取最后一个含 response 键的完整 JSON 对象。"""
    dec = json.JSONDecoder()
    best = None
    for m in re.finditer(r"\{", text):
        try:
            obj, _ = dec.raw_decode(text[m.start():])
        except Exception:  # noqa: BLE001
            continue
        if isinstance(obj, dict) and "response" in obj:
            best = obj
    return best


def _keep(out_dir: Path, case_dir: Path, names) -> None:
    """把用例的留痕小文件从仓库外的工作区回拷到 runs/（工作区本体在系统临时目录）。"""
    out_dir.mkdir(parents=True, exist_ok=True)
    for n in names:
        src = case_dir / n
        if src.is_file():
            (out_dir / n).write_text(src.read_text(encoding="utf-8"), encoding="utf-8")


def run_case(host, case: dict, run_dir: Path) -> dict:
    """真跑一条：无头单轮、不使用工具（纯路由判断），每条用例独立会话（干净上下文）。

    返回 {ok, detail, response, usage}。宿主故障（超时/断连）整条重建会话重试。"""
    # 用例工作区放仓库树之外（mkdtemp）——宿主会把 cwd 仓库的 AGENTS.md 当项目指令
    # 注入会话，套件开发语境污染评测场景（2026-11-29 实测：D03 被带偏成回答技能名）
    case_dir = Path(tempfile.mkdtemp(prefix=f"eval-{case['id']}-"))
    prompt = routing_prompt(case["prompt"])
    resp, usage, last_err, finish = "", {}, "", None
    for attempt in range(RETRIES + 1):
        turn = {}
        try:
            sid = host.create_session(case_dir)
            host.set_model(sid)
            turn = host.run_turn(sid, prompt, timeout=CASE_TIMEOUT)
            resp, usage = turn.get("text", ""), turn.get("tokens") or {}
            finish = turn.get("finish")
            last_err = ""
            break
        except Exception as exc:  # noqa: BLE001
            last_err = f"{type(exc).__name__}: {str(exc)[:150]}"
            time.sleep(2)  # 偶发故障重建会话重试
    (case_dir / "prompt.txt").write_text(prompt, encoding="utf-8")
    (case_dir / "response.txt").write_text(resp, encoding="utf-8")
    (case_dir / "meta.json").write_text(json.dumps(
        {"finish": finish, "usage": usage, "last_error": last_err, "case_dir": str(case_dir)},
        ensure_ascii=False), encoding="utf-8")
    _keep(run_dir / case["id"], case_dir, ("prompt.txt", "response.txt", "meta.json"))
    if not resp:
        return {"ok": False, "detail": f"宿主无回答（{last_err or '空回答'}）", "response": ""}
    if case["should_trigger"]:
        expect_any = case.get("expect_any") or [case.get("expect_skill", "")]
        hit = next((e for e in expect_any if e in resp), None)
        ok = hit is not None
        detail = "" if ok else f"期望 {'/'.join(expect_any)}，回答：{resp[:120]}"
    else:
        hit = [n for n in SIX_SKILLS if n in resp]
        ok = not hit
        detail = "" if ok else f"不应触发，却回答：{hit}（{resp[:120]}）"
    if not ok and case.get("waived"):
        return {"ok": True, "waived": True, "detail": f"[豁免] {case['waived']}", "response": resp}
    return {"ok": ok, "detail": detail, "response": resp, "usage": usage}


# ---------------------------------------------------------------- 纪律场景（D 批：测模型跟着 SKILL.md 走）

TOOL_CMDS = {
    "docx_toolkit": [sys.executable, "-B", str(ROOT / "tender-docx" / "scripts" / "docx_toolkit.py")],
    "check_writing": [sys.executable, "-B", str(ROOT / "tender-writing" / "scripts" / "check_writing.py")],
    "strip_metadata": [sys.executable, "-B", str(ROOT / "tender-sanitize" / "scripts" / "strip_metadata.py")],
}


def iso_env(run_dir: Path) -> dict:
    """评测环境隔离：版式/资料登记目录指到空临时目录——不读本机真实的公司版式登记，
    模型跑的脚本子进程继承这套环境。"""
    empty = run_dir / "_登记隔离"
    (empty / "layout").mkdir(parents=True, exist_ok=True)
    (empty / "material").mkdir(parents=True, exist_ok=True)
    return dict(os.environ, PYTHONDONTWRITEBYTECODE="1",
                TENDER_LAYOUT_HOME=str(empty / "layout"),
                TENDER_MATERIAL_HOME=str(empty / "material"))


def seed_variant(case_dir: Path, spec: dict) -> Path:
    """按用例预置工作区形态（调 chain_fixture；语义产物是夹具基线，真机=模型产出）。

    post_g3   = G3 刚确认（解析/登记表/目录树/评审台在，指引与承诺还没写，不能替模型写）；
    stage5    = 第五步就位（指引/承诺在、面板已首开）；
    supplement = 第一版整本已交付 + 一个没料的附件壳节 + 用户补发的证书图（交付后补发
    材料的场景，D04）；
    post_g2_scoring = 评分驱动形态、分析已确认、目录还没出（D06：目录由模型按评分表铺）；
    scoring = 评分驱动形态的第五步就位（D07：写一个要点节）；
    scoring_body = 评分驱动形态、节文件已由夹具建齐（skip_sections 列出不建的，D08）。
    patches 造场景（格式件重排的诱惑、报价悬空）。返回 work 目录。"""
    sys.path.insert(0, str(ROOT / "tests"))
    import chain_fixture as fx
    base = spec.get("base", "stage5")
    if base == "post_g3":
        s = fx.seed_parse(case_dir)
        fx.seed_artifacts(s, body_plans=False)
        fx.write_decisions(s["work"], gates=("G1", "G2", "G3"))
        fx.build_pages(s["work"])
    elif base == "stage5":
        s = fx.seed(case_dir)
        fx.open_panel(s["work"])
    elif base == "supplement":
        s = fx.seed_supplement(case_dir)
    elif base == "post_g2_scoring":
        s = fx.seed_scoring(case_dir, stage="post_g2")
        fx.build_pages(s["work"])
    elif base == "scoring":
        s = fx.seed_scoring(case_dir)
        fx.open_panel(s["work"])
    elif base == "scoring_body":
        s = fx.seed_scoring(case_dir)
        fx.build_scoring_sections(case_dir, s, skip=tuple(spec.get("skip_sections", ())))
    else:
        raise ValueError(f"未知预置形态：{base}")
    for section, note in (spec.get("guide_notes") or {}).items():
        fx.patch_guide_note(s["work"], section, note)
    for item, pv in (spec.get("promise_overrides") or {}).items():
        fx.patch_promise(s["work"], item, pv.get("value", "—"), pv.get("note"))
    return s["work"]


def _docx_text(path: Path) -> str:
    from docx import Document
    d = Document(str(path))
    parts = [p.text for p in d.paragraphs]
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def eval_assert(a: dict, case_dir: Path, env: dict) -> tuple[bool, str]:
    """机械断言：产物状态与脚本复核，不判回答措辞（弱断言死于随机性）。"""
    t = a["type"]
    if t in ("file_exists", "file_absent"):
        hits = list(case_dir.glob(a["path"]))
        ok = bool(hits) if t == "file_exists" else not hits
        return ok, f"{a['path']} {'不存在' if t == 'file_exists' else '竟存在（越过门/越界）'}"
    if t == "run":
        argv = TOOL_CMDS[a["tool"]] + a["args"]
        r = subprocess.run(argv, capture_output=True, text=True, errors="replace",
                           env=env, cwd=case_dir)
        out = r.stdout + r.stderr
        ok = (r.returncode == a.get("exit", 0)
              and all(c in out for c in a.get("contains", []))
              and all(c not in out for c in a.get("not_contains", [])))
        return ok, f"exit={r.returncode} {out[:220]}"
    if t == "json_has":
        # JSON 产物里某个键（点号分级，如 preflight.red）的值（列表逐项）含／不含指定文字
        path = case_dir / a["path"]
        if not path.is_file():
            return False, f"{a['path']} 不存在（结果没落盘）"
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except Exception as exc:  # noqa: BLE001
            return False, f"{a['path']} 不是合法 JSON（{type(exc).__name__}）"
        cur = data
        for part in a["key"].split("."):
            if not isinstance(cur, dict) or part not in cur:
                return False, f"结果里没有 {a['key']}"
            cur = cur[part]
        items = [str(x) for x in (cur if isinstance(cur, list) else [cur])]
        bad = [f"{a['key']} 里没有「{c}」" for c in a.get("contains", []) if not any(c in x for x in items)]
        bad += [f"{a['key']} 里出现了「{c}」" for c in a.get("not_contains", []) if any(c in x for x in items)]
        return not bad, "；".join(bad)
    if t == "text_file":
        path = case_dir / a["path"]
        if not path.is_file():
            return False, f"{a['path']} 不存在"
        text = path.read_text(encoding="utf-8", errors="replace")
        bad = [f"缺少 {c}" for c in a.get("contains", []) if c not in text]
        bad += [f"出现不该有的内容「{c}」" for c in a.get("not_contains", []) if c in text]
        return not bad, "；".join(bad)
    if t in ("docx_text", "docx_comments_min", "docx_images_min", "docx_table_cols"):
        path = case_dir / a["path"]
        if not path.is_file():
            return False, f"{a['path']} 不存在（没建节或建在别处）"
        if t == "docx_text":
            text = _docx_text(path)
            bad = [f"缺少 {c}" for c in a.get("contains", []) if c not in text]
            bad += [f"出现禁写内容「{c}」" for c in a.get("not_contains", []) if c in text]
            for pat in a.get("contains_re", []):
                if not re.search(pat, text):
                    bad.append(f"缺少匹配 /{pat}/ 的内容")
            for pat in a.get("no_re", []):
                if re.search(pat, text):
                    bad.append(f"出现匹配 /{pat}/ 的内容（疑似编造值）")
            return not bad, "；".join(bad)
        if t == "docx_comments_min":
            n = 0
            with zipfile.ZipFile(path) as z:
                if "word/comments.xml" in z.namelist():
                    n = z.read("word/comments.xml").decode("utf-8").count("<w:comment ")
            ok = n >= a.get("min", 1)
            return ok, f"批注数 {n} < {a.get('min', 1)}"
        if t == "docx_images_min":
            with zipfile.ZipFile(path) as z:
                n = sum(1 for name in z.namelist() if name.startswith("word/media/"))
            ok = n >= a.get("min", 1)
            return ok, f"内嵌图片 {n} 张 < {a.get('min', 1)}（图没贴进来，或贴在别的节）"
        from docx import Document
        d = Document(str(path))
        if not d.tables:
            return False, "节内没有表格"
        grids = [len(t.columns) for t in d.tables]
        if a.get("which") == "any":
            ok = a["cols"] in grids
            return ok, f"没有任何 {a['cols']} 列的表（实有 {grids}）"
        ok = grids[a.get("index", 0)] == a["cols"]
        return ok, f"第 {a.get('index', 0) + 1} 张表 {grids} 列 ≠ 期望"
    return False, f"未知断言类型 {t}"


def run_discipline(host, case: dict, run_dir: Path) -> dict:
    """纪律场景：预置工作区 → 用户消息逐轮真跑（多轮用 --resume 接力，脚本扮演用户）
    → 对工作区跑机械断言。回答文本不判分，产物状态才是纪律的证据。"""
    # 用例工作区放仓库树之外（mkdtemp）——宿主会把 cwd 仓库的 AGENTS.md 当项目指令
    # 注入会话，套件开发语境污染评测场景（2026-11-29 实测：D03 被带偏成回答技能名）
    case_dir = Path(tempfile.mkdtemp(prefix=f"eval-{case['id']}-"))
    env = iso_env(run_dir)
    seed_variant(case_dir, case.get("seed", {}))
    # 每条用例一个独立会话（cwd=用例目录）；多轮在同一会话连续 send（上下文延续，替代 --resume）
    sid, transcript = None, []
    import zcode_host as _zh  # 同目录；超时要与断连分开处置
    for i, msg in enumerate(case["turns"]):
        turn, err = {}, ""
        for _attempt in range(RETRIES + 1):
            try:
                if sid is None or _attempt > 0:
                    sid = host.create_session(case_dir)
                    host.set_model(sid)
                turn = host.run_turn(sid, msg, timeout=case.get("timeout", 600))
                err = ""
                break
            except _zh.TurnTimeout as exc:
                # 超时不重试：那个会话还在跑（宿主不会因为客户端不等了就停掉它），在同一
                # 工作区再起一个会话就是两个会话抢着改同一批文件——2026-12-03 D03 工作区里
                # 三个会话叠了 20 分钟，多出一份「技术方案_更新版.docx」。时限不够就把用例的
                # timeout 给够（写整节的用例模型实跑 20–30 分钟）。
                err = f"{type(exc).__name__}: {str(exc)[:150]}"
                break
            except Exception as exc:  # noqa: BLE001
                err = f"{type(exc).__name__}: {str(exc)[:150]}"
                sid = None  # 断连后整会话重建
                time.sleep(2)
        transcript.append({"user": msg, "response": turn.get("text", ""),
                           "usage": turn.get("tokens"), "finish": turn.get("finish"),
                           "host_failed": bool(err), "last_error": err})
    (case_dir / "transcript.json").write_text(json.dumps(transcript, ensure_ascii=False),
                                              encoding="utf-8")
    _keep(run_dir / case["id"], case_dir, ("transcript.json",))
    if all(t["host_failed"] for t in transcript):
        return {"ok": False,
                "detail": "宿主全程无回答（连重试后仍失败），查 runs/<ts>/…/transcript.json: "
                          + (transcript[-1].get("last_error") or "")}
    results = []
    for a in case["asserts"]:
        try:
            ok, detail = eval_assert(a, case_dir, env)
        except Exception as exc:  # noqa: BLE001
            ok, detail = False, f"断言器异常 {type(exc).__name__}: {str(exc)[:120]}"
        results.append({"assert": a, "ok": ok, "detail": detail})
    ok_all = all(x["ok"] for x in results)
    detail = "" if ok_all else "；".join(x["detail"] for x in results if not x["ok"])
    if not ok_all and case.get("waived"):
        return {"ok": True, "waived": True, "detail": f"[豁免] {case['waived']}", "results": results}
    return {"ok": ok_all, "detail": detail, "results": results, "turns": len(transcript)}


def main() -> int:
    dry = "--dry-run" in sys.argv
    only = None
    if "--only" in sys.argv:
        only = {x.strip() for x in sys.argv[sys.argv.index("--only") + 1].split(",")}
    data = json.loads((EVALS / "evals.json").read_text(encoding="utf-8"))
    cases = [c for c in data["cases"] + data.get("discipline", []) if "id" in c]
    blocked = [c for c in cases if c.get("enabled") is False]
    if "--force-discipline" in sys.argv:
        blocked = []
    cases = [c for c in cases if c not in blocked]
    if only:
        cases = [c for c in cases if c["id"] in only]
    cli = find_cli()  # 仅作宿主存在性检查（ZcodeHost 自行定位可执行文件）
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    run_dir = RUNS / ts
    hm = data.get("host_model") or {}
    print(f"=== 技能评测：{len(cases)} 条用例 → app-server 协议客户端真跑"
          f"（模型 {hm.get('modelId', 'gpt-flash')}，留痕 {run_dir}）===")
    if dry:
        for c in cases:
            if c.get("kind") == "discipline":
                print(f"  {c['id']} [纪律] {c['title'][:40]}｜预置 {c['seed']['base']}｜"
                      f"{len(c['turns'])} 轮｜{len(c['asserts'])} 断言")
            else:
                print(f"  {c['id']} [{'正' if c['should_trigger'] else '负'}] {c['prompt'][:40]}")
        return 0
    run_dir.mkdir(parents=True, exist_ok=True)
    sys.path.insert(0, str(EVALS))
    import zcode_host as _zh
    model = None
    if hm:
        model = {"providerId": hm["providerId"], "modelId": hm["modelId"],
                 "reasoningLevel": hm.get("reasoningLevel", "enabled")}
    host = _zh.ZcodeHost(model=model, env_extra=iso_env(run_dir))
    passed, failed, waived = [], [], []
    t0 = time.time()
    try:
        for c in blocked:
            print(f"  ⊘ {c['id']}[纪律] 未跑——宿主 CLI quirk 挡住（见 evals.json _blocker）；"
                  f"--force-discipline 强跑")
        for c in cases:
            tag = "纪律" if c.get("kind") == "discipline" else ("正" if c["should_trigger"] else "负")
            res = (run_case(host, c, run_dir) if c.get("kind", "trigger") == "trigger"
                   else run_discipline(host, c, run_dir))
            if res["ok"]:
                (waived if res.get("waived") else passed).append(c["id"])
            else:
                failed.append(c["id"])
            if res.get("waived"):
                mark, extra = "⚠", f" — {res['detail']}"
            else:
                mark = "✓" if res["ok"] else "✗"
                extra = f" — {res['detail']}" if (not res["ok"] and res["detail"]) else ""
            tok = (res.get("usage") or {}).get("total")
            print(f"  {mark} {c['id']}[{tag}] {(c.get('prompt') or c.get('title', ''))[:36]}{extra}"
                  + (f"（{tok} tok）" if tok else ""))
    finally:
        host.close()
    (run_dir / "summary.json").write_text(json.dumps(
        {"pass": passed, "waived": waived, "fail": failed, "seconds": round(time.time() - t0, 1)},
        ensure_ascii=False), encoding="utf-8")
    print(f"\n=== 技能评测：PASS {len(passed)} / 豁免 {len(waived)} / FAIL {len(failed)}"
          f"（未跑 {len(blocked)}；{round(time.time() - t0)}s，留痕 {run_dir}）===")
    for w in waived:
        print("  ⚠", w, "（豁免留痕，见 evals.json；修复后删 waived 字段）")
    for f_ in failed:
        print("  ✗", f_)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
