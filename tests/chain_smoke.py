#!/usr/bin/env python3
r"""chain_smoke.py — 写作主链路电池（C 批）：按入口 SKILL.md 规定的动作序列把整条链真跑一遍。

测的是「交接面」——不是单条命令的行为（那是 engine_smoke 的事），而是「按文档规定的
顺序把整条链跑下来，下游读得上游」：解析产物 → 来源确认 → 门闸顺序（目录未建禁合册、
面板未首开禁写节）→ copy-from 行号交接 → 承诺对账 → 合册（指纹/明文排版要求）→
目录页码实测 → 整本检查 → 脱敏 → 评审台服务起停 → 整本指纹对账 → 附件后补收尾
→ 用户要求复印（agent 写、agent 读的那份文件，脚本抄到两个必经位置）。

模型产出的语义件（登记表/目录树/指引/承诺清单）由 chain_fixture 出合格基线
（真机=模型写，电池=夹具顶上，同 evals 台架共用）；其余每步走真实命令行
（同模型使用方式）。发版前随 engine_smoke 一起跑；增删环节交接面时先补这里。

C01 解析产物落在约定位置                C02 上游缺失即停（目录未建禁合册）
C03 写节闸：面板未首开拒写              C04 首开进度面板（第五步首动作）
C05 闸后建节放行                        C06 格式件 copy-from 正路 + 单节自查
C07 其余格式件节（合并格填空/方框）     C08 自建节（明文排版要求 + 报价表）
C09 全局校验（承诺对账 + JSON 落盘）    C10 承诺值漏落被拦（红线 1 事后闸）
C11 合册（成品落工作目录根目录＋指纹落盘）   C12 整本读回（明文排版生效/内容齐/编号）
C13 目录页码实测（缺 LibreOffice 优雅跳过，本机有则断言实测页码）
C14 明文排版对照（format-check 只读）   C15 整本检查零发现
C16 脱敏交接（保存即无痕 + 清理副本）   C17 评审台刷新 + 服务起停（交付前必停）
C18 整本被手工改 → 检查点名（指纹对账跨环节成立）
C19 附件后补收尾（交付后补发证书：壳节贴图→删贴入位行→重新合册→检查不再点名）
C20 用户要求复印（五种校验结论前印一遍＋批次提示词内联；无这份文件时输出不变）
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import chain_fixture as fx  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
TK = [sys.executable, "-B", str(ROOT / "tender-docx" / "scripts" / "docx_toolkit.py")]
CW = [sys.executable, "-B", str(ROOT / "tender-writing" / "scripts" / "check_writing.py")]
BR = [sys.executable, "-B", str(ROOT / "tender-review" / "scripts" / "build_review.py")]
SV = [sys.executable, "-B", str(ROOT / "tender-review" / "scripts" / "serve_review.py")]
SP = [sys.executable, "-B", str(ROOT / "tender-sanitize" / "scripts" / "strip_metadata.py")]
BD = [sys.executable, "-B", str(ROOT / "tender-writing" / "scripts" / "build_dispatch.py")]

PASS, FAIL = [], []
WORK = Path(tempfile.mkdtemp(prefix="chain-smoke-"))
NO_LAYOUT = WORK / "版式登记"   # 版式/资料登记目录的隔离值：不读本机真实登记（与 engine_smoke 同口径）
NO_MATERIAL = WORK / "资料库"


def check(name, cond, detail=""):
    (PASS if cond else FAIL).append(f"{name}{(' — ' + detail) if detail and not cond else ''}")


def _env():
    return dict(os.environ, PYTHONDONTWRITEBYTECODE="1",
                TENDER_LAYOUT_HOME=str(NO_LAYOUT), TENDER_MATERIAL_HOME=str(NO_MATERIAL))


def _run(cmd, *a):
    r = subprocess.run(cmd + [str(x) for x in a], capture_output=True, text=True,
                       errors="replace", env=_env())
    return r.returncode, (r.stdout + r.stderr).strip()


def tk(*a):
    return _run(TK, *a)


def cw(*a):
    return _run(CW, *a)


def body(name, blocks) -> Path:
    p = WORK / f"{name}.json"
    p.write_text(json.dumps(blocks, ensure_ascii=False), encoding="utf-8")
    return p


def media_count(docx_path: Path) -> int:
    """节/整本里内嵌图片的张数（word/media/ 条目数）。"""
    with zipfile.ZipFile(docx_path) as z:
        return sum(1 for n in z.namelist() if n.startswith("word/media/"))


def comment_count(docx_path: Path) -> int:
    """comments 部件里的批注体条数（没有该部件=0）。"""
    with zipfile.ZipFile(docx_path) as z:
        if "word/comments.xml" not in z.namelist():
            return 0
        return z.read("word/comments.xml").decode("utf-8").count("<w:comment ")


def get(url):
    """环回请求不走系统代理（Windows 兼容清单口径）。"""
    op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    with op.open(url, timeout=5) as r:
        return r.read().decode("utf-8"), r.status


def rezip_add_para(docx_path: Path, text: str) -> None:
    """把整本 docx 重写 zip 并在正文尾部追加一段（模拟用户拿到整本后手工改动）。"""
    with zipfile.ZipFile(docx_path) as z:
        items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(docx_path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in items:
            if name == "word/document.xml":
                data = data.decode("utf-8").replace(
                    "</w:body>", f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body>").encode("utf-8")
            z.writestr(name, data)


def main() -> int:
    base = WORK / "w-chain"
    s = fx.seed_parse(base)
    work, tender, parse = s["work"], s["tender"], s["parse"]

    # ---- C01 解析产物落在约定位置（work/parse/<文件名>/ 四件套）----
    arts = ["招标文件.md", "招标文件.outline.json", "招标文件.meta.json", "招标文件.elements.json"]
    check("C01 解析产物四件套落在 parse/<文件名>/", all((parse / a).is_file() for a in arts),
          str(sorted(p.name for p in parse.iterdir())))
    check("C01b 解析 md 带项目名称标签行", fx.PROJECT in fx.read_parsed_md(work, tender))
    sources = json.loads((work / "parse" / "sources.json").read_text(encoding="utf-8"))
    check("C01c 来源确认单主文件正确", sources.get("main") == "招标文件.docx")

    # ---- C02 上游缺失即停：目录树没写就合册（步序锁定）----
    code, out = tk("assemble", "--work", work)
    check("C02 目录未建禁合册（点破先完成目录树）",
          code == 1 and "目录文件不存在" in out, f"exit={code} out={out[:200]}")

    # ---- C03 写节闸两段：评审台未建 → 先补 G3；评审台在、面板未首开 → 给首开命令 ----
    code, out = tk("create", work / "body" / "封面.docx", "--title", "封面")
    check("C03 评审台未建禁建节（退出码 2、指回 G3 不抛栈）",
          code == 2 and "[写节被拦]" in out and "评审台未首建" in out and "Traceback" not in out,
          f"exit={code} out={out[:200]}")
    (work / "review" / "评审台.html").write_text("<html></html>", encoding="utf-8")
    code, out = tk("create", work / "body" / "封面.docx", "--title", "封面")
    check("C03b 评审台在、面板未首开：给首开命令", code == 2 and "--open-progress" in out,
          f"exit={code} out={out[:200]}")
    (work / "review" / "评审台.html").unlink()  # 撤掉假评审台，让 C04 走真构建

    # ---- （夹具顶上模型语义产物）----
    fx.seed_artifacts(s)

    # ---- C04 首开进度面板（第五步首动作：build_review --open-progress）----
    code, out = _run(BR, "--work", work, "--open-progress")
    check("C04 首开面板落评审台/首开标记/面板链接回显",
          code == 0 and (work / "review" / "评审台.html").is_file()
          and (work / "review" / ".progress-opened").is_file() and "面板" in out,
          f"exit={code} out={out[:200]}")

    # ---- C05 闸后建节放行（封面）----
    code, out = tk("create", work / "body" / "封面.docx", "--title", "封面", "--body",
                   body("b-cover", [{"text": fx.PROJECT, "style": "cover-title"},
                                    {"text": f"投标人：{fx.VENDOR}", "style": "cover-sub"}]))
    check("C05 面板首开后建节放行", code == 0 and (work / "body" / "封面.docx").is_file(),
          f"exit={code} out={out[:200]}")

    # ---- C06 格式件 copy-from 正路：评分索引表（拷原件→填页码→插行→单节自查）----
    r1, r2 = s["ranges"]["评分"]
    sec = work / "body" / "评分索引表.docx"
    code, out = tk("create", sec, "--title", "评分索引表", "--body",
                   body("b-score", [{"text": "本表按评审细则逐项标注响应位置。"}]))
    check("C06a 建节", code == 0, out[:200])
    code, out = tk("copy-from", tender, sec, "--lines", f"L{r1}-L{r2}", "--parse", parse)
    check("C06b 按动态行号拷入格式件", code == 0 and "已拷贝" in out, f"exit={code} out={out[:200]}")
    fills = [("T1R3C2", "技术方案"), ("T1R3C3", "5")]
    codes = [tk("revise", sec, "--cell", c, "--text", t)[0] for c, t in fills]
    codes.append(tk("revise", sec, "--cell", "T1R3C1", "--mode", "insert_after")[0])
    codes += [tk("revise", sec, "--cell", c, "--text", t)[0]
              for c, t in (("T1R4C1", "2"), ("T1R4C2", "服务方案"), ("T1R4C3", "9"))]
    check("C06c 格式件只填不改（填空/插行全放行）", all(c == 0 for c in codes), str(codes))
    code, out = cw("--work", work, "--section", sec)
    check("C06d 拷原件填空的节通过单节自查", code == 0 and "[校验通过]" in out,
          f"exit={code} out={out[:300]}")

    # ---- C07 其余格式件节：其他资信资料（合并格填空）、授权委托书（方框）----
    r1, r2 = s["ranges"]["资信"]
    sec2 = work / "body" / "其他资信资料.docx"
    ok = tk("create", sec2, "--title", "其他资信资料")[0] == 0 \
        and tk("copy-from", tender, sec2, "--lines", f"L{r1}-L{r2}", "--parse", parse)[0] == 0 \
        and tk("revise", sec2, "--cell", "T1R1C2", "--text", fx.VENDOR)[0] == 0 \
        and tk("revise", sec2, "--cell", "T1R2C3", "--text", "91440300MA0000000X")[0] == 0 \
        and tk("revise", sec2, "--cell", "T1R3C3", "--text", "共 12 人")[0] == 0
    r1, r2 = s["ranges"]["授权"]
    sec3 = work / "body" / "授权委托书.docx"
    ok = ok and tk("create", sec3, "--title", "授权委托书")[0] == 0 \
        and tk("copy-from", tender, sec3, "--lines", f"L{r1}-L{r2}", "--parse", parse)[0] == 0
    check("C07 合并格填空与方框拷贝全链通过", ok)
    code, out = cw("--work", work, "--section", sec2)
    check("C07b 其他资信资料单节自查通过", code == 0 and "[校验通过]" in out,
          f"exit={code} out={out[:300]}")

    # ---- C08 自建节（技术方案）：明文排版要求接线 + 承诺数字 + 报价表 ----
    code, out = tk("create", work / "body" / "技术方案.docx", "--title", "技术方案",
                   "--tender-format", s["reqfmt"],
                   "--body", body("b-tech", [
                       {"text": "本项目工期为 90 日历天，自合同签订之日起算，投入项目团队 12 人，"
                                "覆盖数据标注、质检校验与交付验收全过程。"},
                       {"text": "投标报价 1980000 元（含税），包含数据标注服务与实施与验收服务两部分"
                                "费用，报价明细如下表所示。"},
                       {"text": "实施计划", "style": "h2"},
                       {"text": "项目按三个阶段推进：准备阶段完成数据规范对接与标注规范评审，标注阶段"
                                "完成批量标注与双人交叉质检，验收阶段配合采购人完成成果验收。"},
                       {"type": "table", "caption": "报价一览表",
                        "header": ["项目", "单价", "数量", "合价"],
                        "rows": [["数据标注服务", "900 元", "2000", "1800000 元"],
                                 ["实施与验收服务", "180000 元", "1", "180000 元"],
                                 ["合计", "—", "—", "1980000 元"]]}]))
    check("C08 自建节带明文排版要求通过", code == 0, f"exit={code} out={out[:300]}")

    # ---- C09 全局校验（第六步）：承诺对账 + 查重 + 格式件比对 + JSON 落盘 ----
    code, out = cw("--work", work)
    check("C09 全局校验通过", code == 0 and "[校验通过]" in out, f"exit={code} out={out[:500]}")
    code, out = cw("--work", work, "--json", work / "review" / "check-result.json")
    j = json.loads((work / "review" / "check-result.json").read_text(encoding="utf-8")) \
        if (work / "review" / "check-result.json").is_file() else {}
    check("C09b 校验结果 JSON 落盘（进度面板读它）",
          code == 0 and bool(j), f"exit={code} keys={list(j)[:6] if isinstance(j, dict) else type(j)}")

    # ---- C10 承诺值漏落被拦（红线 1 的事后闸：清单值没落进任何正文）----
    promise = work / "body" / "关键事实与承诺.md"
    orig = promise.read_text(encoding="utf-8")
    promise.write_text(orig.replace("90 日历天", "120 日历天"), encoding="utf-8")
    code, out = cw("--work", work)
    check("C10 承诺值没落进正文被拦下（退出码 1、点名事项）",
          code == 1 and "承诺值未落进任何正文" in out, f"exit={code} out={out[:400]}")
    promise.write_text(orig, encoding="utf-8")
    code, out = cw("--work", work)
    check("C10b 恢复清单后校验回到通过", code == 0, f"exit={code} out={out[:300]}")

    # ---- C11 合册（第七步）：成品落工作目录根目录 + 指纹落盘 ----
    code, out = tk("assemble", "--work", work, "--tender-format", s["reqfmt"])
    root = work.parent                       # 成品落工作目录根目录（work/ 的上一级，与 work/ 并排）
    book = next(iter(root.glob("投标文件-*.docx")), None)
    fp = next(iter(root.glob("投标文件-*.docx.fingerprint.json")), None)
    check("C11 合册产整本并落指纹", code == 0 and book is not None and fp is not None,
          f"exit={code} out={out[:300]}")
    want = f"投标文件-{fx.PROJECT}-{fx.VENDOR}.docx"
    check("C11b 成品落工作目录根目录、文件名「投标文件-<项目>-<公司>」（取登记表项目名称与承诺清单"
          "投标主体），body/ 里不放整本",
          book is not None and book.name == want and not list((work / "body").glob("整本-*.docx"))
          and not list((work / "body").glob("投标文件*.docx")),
          f"book={book.name if book else None} want={want}")
    tail = out.strip().splitlines()[-2:]
    check("C11c 回显末尾给 [交付文件] 绝对路径与「按可点击的文件链接发给用户」（tail 截不掉）",
          book is not None and len(tail) == 2 and tail[0] == f"[交付文件] {book}"
          and "可点击的文件链接" in tail[1], f"tail={tail}")

    # ---- C12 整本读回：明文排版生效、内容齐、章编号 ----
    if book is not None:
        from docx import Document
        d = Document(str(book))
        h1 = d.styles["Heading 1"]
        ea = h1.element.rPr.rFonts.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia") \
            if (h1.element.rPr is not None and h1.element.rPr.rFonts is not None) else None
        text = "\n".join(p.text for p in d.paragraphs)
        check("C12a 明文排版要求生效（标题一级黑体 18 磅）",
              ea == "黑体" and h1.font.size is not None and h1.font.size.pt == 18,
              f"ea={ea} size={h1.font.size}")
        check("C12b 整本含全部节内容", "评分索引表" in text and "技术方案" in text
              and fx.PROJECT in text, text[:200])
        check("C12c 章编号由合册生成（前置区不编号，正文第一章起）",
              "第一章" in text and "第四章" in text, text[:200])

    # ---- C13 目录页码实测（LibreOffice；缺了优雅跳过——本机有则断言实测页码）----
    map_path = WORK / "toc-map.json"
    code, out = tk("toc-pages", book, "--map", map_path) if book is not None else (1, "无整本")
    entries = json.loads(map_path.read_text(encoding="utf-8")) if map_path.is_file() else {}
    if entries:
        ok = all(isinstance(v, int) and v >= 1 for v in entries.values())
        check("C13 目录页码实测落图（标题→页码映射全为正整数）", ok and len(entries) >= 2,
              str(dict(list(entries.items())[:4])))
    else:
        check("C13 目录页码实测（缺 LibreOffice 记失败不跳过）", False, f"exit={code} out={out[:200]}")

    # ---- C14 明文排版对照（format-check 只读不拦）：招标明说的项没有一项不满足、一项读不出 ----
    code, out = tk("format-check", book, "--tender", s["reqfmt"]) if book is not None else (1, "无整本")
    check("C14 明文排版对照全满足（不满足 0、读不出 0）",
          code == 0 and "不满足 0" in out and "读不出 0" in out, f"exit={code} out={out[:400]}")

    # ---- C15 整本检查零发现（只读；金额验算/版式/占位全过）----
    code, out = tk("inspect", "--work", work) if book is not None else (1, "无整本")
    check("C15 整本检查零发现", code == 0 and "未发现" in out, f"exit={code} out={out[:500]}")

    # ---- C16 脱敏交接：引擎保存即无痕（core/app/custom/缩略图零残留），只剩 rsid 类
    #      低危——rsid 本来就归 tender-sanitize 管（分工见 AGENTS.md）；清理副本复扫零痕迹 ----
    code, out = _run(SP, "--check", book) if book is not None else (1, "无整本")
    # 只看发现项：报告首行印文件名，成品名「投标文件-<项目>-<公司>」本身就带「公司」两个字
    found = "\n".join(ln for ln in out.splitlines() if book is None or book.name not in ln)
    check("C16a 整本体检只剩 rsid 类低危（元数据已清零）",
          code == 1 and "rsid" in out and "作者" not in found and "公司" not in found,
          f"exit={code} out={out[:300]}")
    outdir = work / "导出"
    code, out = _run(SP, book, "-o", outdir) if book is not None else (1, "无整本")
    cleaned = next(iter(outdir.glob("*_cleaned.docx")), None) if outdir.is_dir() else None
    check("C16b 脱敏副本落盘", code == 0 and cleaned is not None,
          f"exit={code} out={out[:300]} files={sorted(p.name for p in outdir.iterdir()) if outdir.is_dir() else '无'}")
    code, out = _run(SP, "--check", cleaned) if cleaned is not None else (1, "无副本")
    check("C16c 副本复扫零痕迹", code == 0, f"exit={code} out={out[:300]}")

    # ---- C17 评审台刷新 + 服务起停（交付前必停服务）----
    code, out = _run(BR, "--work", work, "--pages", "all")
    check("C17a 写作完成后评审台刷新", code == 0, f"exit={code} out={out[:200]}")
    proc = subprocess.Popen(SV + ["--work", str(work), "--idle-timeout", "0"],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        sj = work / "review" / "serve.json"
        base_url = None
        for _ in range(40):
            if sj.is_file():
                meta = json.loads(sj.read_text(encoding="utf-8"))
                base_url = f"http://127.0.0.1:{meta['port']}/{meta['token']}/"
                break
            time.sleep(0.25)
        check("C17b 服务起、探活拿指纹", bool(base_url)
              and len(json.loads(get(base_url + "healthz")[0]).get("fp", "")) == 16,
              "serve.json 未出现" if not base_url else "healthz 无指纹")
        code, out = _run(SV, "--work", work, "--stop")
        time.sleep(0.5)
        check("C17c 收尾停服（serve.json 清掉）", code == 0 and not sj.is_file(),
              f"exit={code} exists={sj.is_file()}")
    finally:
        if proc.poll() is None:
            proc.terminate()

    # ---- C18 整本被手工改 → 检查点名（指纹对账跨环节成立）----
    if book is not None:
        rezip_add_para(book, "手工追加：交付前改动的一行。")
        code, out = tk("inspect", "--work", work)
        check("C18 整本被手工改被检查点名（退出码 0 只读不拦）",
              code == 0 and "手工" in out, f"exit={code} out={out[:400]}")

    # ---- C19 附件后补收尾：第一版已交付后用户补发证书图——壳节贴图 → 删贴入位行 →
    #      缺口列对账 → 单节自查 → 重新合册 → 整本检查不再点名（section-writing「物理
    #      附件」后补收尾清单的真跑；evals D04 万一红了靠它分清是模型没照做还是链路不通）----
    sp = fx.seed_supplement(WORK / "w-supplement")
    w2, attach, book2 = sp["work"], sp["attach"], sp["book"]
    check("C19a 预置壳节：贴入位行在、待补批注 1 条、节内无图、整本已生成且无图",
          "此处贴入" in tk("read", attach)[1] and comment_count(attach) == 1
          and media_count(attach) == 0 and book2.is_file() and media_count(book2) == 0)
    code, out = tk("image", attach, "--img", sp["png"])
    code_r, view = tk("read", attach)
    m = re.search(r"\[P(\d+)\][^\n]*此处贴入", view)
    check("C19b 贴图后重新 read 能定位到贴入位行（图落在节末、行还在）",
          code == 0 and code_r == 0 and media_count(attach) == 1 and bool(m), view[:300])
    code, out = (tk("revise", attach, "--para", f"P{m.group(1)}", "--mode", "delete")
                 if m else (1, "没定位到贴入位行"))
    check("C19c 删贴入位行：行没了，挂在行上的批注随行清掉（不留孤儿体）",
          code == 0 and "此处贴入" not in tk("read", attach)[1] and comment_count(attach) == 0,
          f"exit={code} out={out[:300]}")
    guide = w2 / "body" / "写作指引.md"
    fx.patch_guide_note(w2, fx.ATTACH_SECTION,
                        f"物理附件：【资料】{fx.CERT_NAME}（用户提供的图片 iso9001.png），已贴图")
    good = guide.read_text(encoding="utf-8")
    # 阴性对照（D04 首跑回放坐实的偏差）：把证书信息写进素材列——缺口列看着干净，
    # 单节自查也过，但指引格式契约不过（素材列只认带行号区间的 docx 素材）
    lines = good.splitlines()
    i = next(k for k, ln in enumerate(lines) if ln.startswith(f"| {fx.ATTACH_SECTION} |"))
    cells = lines[i].split("|")
    cells[4] = f" iso9001.png（{fx.CERT_NAME}原件图片，已贴入） "
    lines[i] = "|".join(cells)
    guide.write_text("\n".join(lines) + "\n", encoding="utf-8")
    code, out = cw("--work", w2, "--guide")
    check("C19d 阴性对照：证书信息写进素材列，指引校验拦下「素材列记法非法」",
          code == 1 and "素材列记法非法" in out, f"exit={code} out={out[:300]}")
    guide.write_text(good, encoding="utf-8")
    code, out = cw("--work", w2, "--guide")
    code_s, out_s = cw("--work", w2, "--section", attach)
    check("C19e 缺口列改成已贴图、素材列保持「—」：指引校验与单节自查都通过",
          code == 0 and "[校验通过]" in out and code_s == 0 and "[校验通过]" in out_s,
          f"guide exit={code} {out[:200]} | section exit={code_s} {out_s[:200]}")
    t = time.time()
    os.utime(book2, (t - 10, t - 10))  # 整本拨早 10 秒：坐实「节文件在整本之后改过」
    code, out = tk("inspect", "--work", w2)
    check("C19f 没重新合册：整本检查点名「整本比节文件旧」与「贴入位还在」",
          code == 0 and "整本比节文件旧" in out and "贴入位还在" in out, f"exit={code} out={out[:400]}")
    code, out = tk("assemble", "--work", w2)
    code_i, out_i = tk("inspect", "--work", w2)
    check("C19g 重新合册后整本带上证书图、检查不再点名",
          code == 0 and media_count(book2) == 1 and "整本比节文件旧" not in out_i
          and "贴入位还在" not in out_i, f"exit={code} {out[-200:]} | {out_i[:300]}")

    # ---- C20 用户要求复印（work/用户要求.md：agent 写、agent 读，脚本只负责抄到两个 agent
    #      一定会看到的地方）——①五种校验在结论行之前印一遍，结论仍是末行（长跑压缩、中断
    #      续写之后每节自查都重看一遍）；②批次提示词在写作纪律之前内联（子任务只拿这份说明书，
    #      看不到对话）。文件带 BOM、编号条目、续行，读取要容错；没有这份文件时所有输出与改前
    #      逐字相同（阴性对照）----
    BLOCK_HEAD = "用户要求（用户对这次标书怎么读、怎么分析、怎么写提的要求"
    rules = work / "用户要求.md"
    rules.write_text(
        "\ufeff# 用户要求\n\n投标方对这次标书怎么读、怎么分析、怎么写提的要求，一条一行。\n\n"
        "## 写作\n- [全篇] 别堆形容词，句子到事实为止\n- 第 3 章：压缩一半篇幅\n\n"
        "## 读取\n1. 公司主信息以「供应商准入材料」文件夹为准\n   （以文件夹里的营业执照为准）\n\n"
        "## 分析\n- 评审时对照招标文件逐项过\n", encoding="utf-8")
    sec20 = work / "body" / "评分索引表.docx"
    modes = {"guide": ("--guide",), "analysis": ("--analysis",), "outline": ("--outline",),
             "section": ("--section", sec20), "global": ()}

    def _block_before_verdict(out: str, n: int) -> bool:
        i, j = out.find("〔用户要求〕"), out.rfind("[校验")
        return i >= 0 and j > i and f"〔用户要求〕{n} 条" in out

    outs = {k: cw("--work", work, *a) for k, a in modes.items()}
    for k, (code, out) in outs.items():
        last = out.rstrip().splitlines()[-1] if out.strip() else ""
        # 「结论仍是末行」只对通过路径断言：未通过路径结论行后面照旧跟问题条目
        check(f"C20a {k}：结论前印出 4 条、块在结论行之前"
              + ("、通过时结论仍是末行" if k != "global" else ""),
              _block_before_verdict(out, 4)
              and all(t in out for t in ("别堆形容词", "第 3 章", "营业执照为准", "逐项过"))
              and (k == "global" or "[校验通过]" not in out or last.startswith("[校验通过]")),
              f"exit={code} tail={out[-300:]}")
    check("C20b 容错：BOM 文件照常读出、编号条目算一条、续行并入上一条、标题前的说明不印",
          all(t in outs["guide"][1] for t in (
              "别堆形容词，句子到事实为止", "第 3 章：压缩一半篇幅",
              "公司主信息以「供应商准入材料」文件夹为准 （以文件夹里的营业执照为准）",
              "[分析] 评审时对照招标文件逐项过"))
          and "投标方对这次标书怎么读" not in outs["guide"][1], outs["guide"][1][-400:])
    # 记事本「Unicode」另存＝带 BOM 的 UTF-16：按 UTF-8 硬解会「成功」但字符间夹空字节，
    # 一条都认不出——必须按 UTF-16 读（Windows 兼容清单「读外部文本先去 BOM」的同族形态）
    rules.write_text("# 用户要求\n\n## 写作\n- [全篇] 称「招标人」，不写「甲方」\n", encoding="utf-16")
    code, out = cw("--work", work, "--guide")
    check("C20b2 记事本另存的 UTF-16（带 BOM）照常读出",
          _block_before_verdict(out, 1) and "称「招标人」" in out, out[-300:])
    rules.write_text(
        "\ufeff# 用户要求\n\n投标方对这次标书怎么读、怎么分析、怎么写提的要求，一条一行。\n\n"
        "## 写作\n- [全篇] 别堆形容词，句子到事实为止\n- 第 3 章：压缩一半篇幅\n\n"
        "## 读取\n1. 公司主信息以「供应商准入材料」文件夹为准\n   （以文件夹里的营业执照为准）\n\n"
        "## 分析\n- 评审时对照招标文件逐项过\n", encoding="utf-8")
    disp, disp2 = WORK / "dispatch-c20", WORK / "dispatch-c20-neg"
    code, out = _run(BD, "--work", work, "--sections", "评分索引表,其他资信资料", "--out", disp)
    batch = next(disp.glob("批次-*.md"), None)
    btxt = batch.read_text(encoding="utf-8") if batch else ""
    check("C20c 批次提示词内联用户要求：在写作纪律之前、条目齐、控制台报条数",
          code == 0 and "〔用户要求〕4 条已内联" in out and BLOCK_HEAD in btxt
          and btxt.find(BLOCK_HEAD) < btxt.find("写作纪律（完整方法论已内联")
          and "第 3 章：压缩一半篇幅" in btxt,
          f"exit={code} out={out[:300]} head={btxt[:200]}")
    js20 = WORK / "c20-result.json"
    cw("--work", work, "--section", sec20, "--json", js20)
    got = (json.loads(js20.read_text(encoding="utf-8")).get("user_rules") if js20.is_file() else None) or []
    check("C20d --json 结果带 user_rules（小节＋条目原文）",
          len(got) == 4 and {g.get("group") for g in got} == {"写作", "读取", "分析"}
          and got[0].get("text") == "[全篇] 别堆形容词，句子到事实为止", str(got)[:300])
    rules.write_text("# 用户要求\n\n## 写作\n" + "".join(f"- 第 {i} 条要求\n" for i in range(1, 32)),
                     encoding="utf-8")
    code, out = cw("--work", work, "--guide")
    check("C20e 超过 30 条提醒合并（经验值，不拦）",
          "〔用户要求〕31 条" in out and "超过 30 条" in out and out.rstrip().splitlines()[-1].startswith("[校验"),
          out[-300:])
    # 阴性对照：没有这份文件——五种校验、批次提示词、--json 都不出现这块
    rules.unlink()
    outs0 = {k: cw("--work", work, *a) for k, a in modes.items()}
    check("C20f 阴性对照：没有这份文件，五种校验都不印这块",
          all("〔用户要求〕" not in o for _, o in outs0.values()),
          " | ".join(f"{k}:{o[-120:]}" for k, (_, o) in outs0.items() if "〔用户要求〕" in o))
    code, out = _run(BD, "--work", work, "--sections", "评分索引表,其他资信资料", "--out", disp2)
    batch2 = next(disp2.glob("批次-*.md"), None)
    btxt2 = batch2.read_text(encoding="utf-8") if batch2 else ""
    check("C20g 阴性对照：批次提示词与控制台回显都没有这块",
          code == 0 and "〔用户要求〕" not in out and BLOCK_HEAD not in btxt2,
          f"exit={code} out={out[:300]}")
    js0 = WORK / "c20-result-neg.json"
    cw("--work", work, "--section", sec20, "--json", js0)
    check("C20h 阴性对照：--json 的 user_rules 为空表",
          js0.is_file() and json.loads(js0.read_text(encoding="utf-8")).get("user_rules") == [],
          js0.read_text(encoding="utf-8")[:200] if js0.is_file() else "没落盘")

    print(f"\n=== chain_smoke：PASS {len(PASS)} / FAIL {len(FAIL)}（工作区 {WORK}）===")
    for f in FAIL:
        print("  ✗", f)
    return 1 if FAIL else 0


if __name__ == "__main__":
    sys.exit(main())
