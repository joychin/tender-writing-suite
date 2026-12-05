#!/usr/bin/env python3
"""chain_fixture.py — 链路电池与评测共用的合成夹具（全虚构，运行时生成，不含真实项目数据）。

造一条「模型在 G1–G5 本应产出」的合格基线工作区：
招标文件 → parse_document 真解析 → sources.json（来源确认单）→ analysis 六张登记表
→ outline 目录树 → body/写作指引.md + body/关键事实与承诺.md。

分工：机械步骤（解析）由这里真跑命令行（同模型使用方式）；语义产物（登记表、目录树、
指引、承诺清单）是模型产出，由这里按各环节 references 的格式写出合格样本——
链路电池拿它当「模型产出正确」的对照基线，评测台架（evals/）拿它当种子工作区。

主体全虚构（README 事实口径）：云澜市 / 星灵创科 / YLCG-2026-GK-0387。
格式件三表（单位概况表/评分索引表/授权委托书）沿用 engine_smoke E40 的形态：
四列合并格、三列索引表、一格方框——copy-from 的行号区间不写死，从解析 md 里
按标记段落动态定位（解析产物变了，夹具自己跟得上，不需要人工对行号）。
"""
import json
import os
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.shared import Cm

ROOT = Path(__file__).resolve().parent.parent

# 全虚构主体（演示口径，与 guide-demo 同源）
PROJECT = "云澜市数据公式标注服务采购项目"
CODE = "YLCG-2026-GK-0387"
BUYER = "云澜市大数据管理局"
VENDOR = "星灵创科科技有限公司"

PARSE = [sys.executable, "-B", str(ROOT / "tender-analysis" / "scripts" / "parse_document.py")]
TK = [sys.executable, "-B", str(ROOT / "tender-docx" / "scripts" / "docx_toolkit.py")]

# 附件后补场景（evals D04／chain_smoke C19）：没料的附件壳节 + 用户补发的证书图
ATTACH_SECTION = "附件：资质证书复印件"
CERT_NAME = "ISO9001 质量管理体系认证证书"
CERT_PNG = "iso9001.png"   # 放工作目录根目录——不为它新增目录（目录名不新增汉字，用户 2026-12-03 定）

# 评分驱动形态（chain_smoke C21 起、evals D06–D08）的招标件原文。评分表两层（评分项 → 枚举要点）
# 与真实评分表同形；登记表的出处行号从这些句子在解析 md 里的位置现读（line_of），不写死。
SCORING_TEXT = {
    "准确率": "数据标注准确率不低于 98%，抽检不合格的批次须在 3 个工作日内返工。",
    "价格分": "价格分统一按低价优先法计算，以有效响应报价中的最低价为基准价，不得并列打分。",
    "数据安全": "数据安全保障方案（30 分）：包括但不限于数据加密处理、身份鉴别与访问控制、"
              "报文数据完整性保护；方案完整、措施具体、可操作性强的得 25-30 分，"
              "方案较完整、措施较具体的得 15-24 分，方案一般、措施基本可行的得 1-14 分。",
    "售后": "售后服务方案（15 分）：包括但不限于服务响应时效、现场支持安排；"
          "响应及时、安排合理的得 10-15 分，响应较及时、安排较合理的得 1-9 分。",
    "资质": "企业资质（10 分）：具有有效的 ISO27001 信息安全管理体系认证证书的得 5 分，"
          "具有 ISO9001 质量管理体系认证证书的得 5 分，须提供证书复印件并加盖公章，不提供不得分。",
    "成交规则": "成交规则：得分相同的，报价低者优先；报价也相同的，技术分高者优先。",
    "有效期": "响应文件有效期不足 90 天的，其响应文件无效。",
    "限价": "供应商磋商总价超过最高限价 2000000 元的，响应文件无效。",
    "负偏离": "采购需求出现负偏离的，响应文件无效。",
    "执照": "未提供营业执照复印件（加盖公章）的，响应文件无效。",
    "漏填": "分项报价表漏填单价或合价的，视为已包含在其它单价或合价内。",
    "格式": "未按规定格式、内容和要求编制响应文件的，响应文件无效。",
    "密封": "未按规定密封、签署、盖章的响应文件，采购人拒收。",
    "逾期": "逾期送达的响应文件，采购人不予接收。",
    "拒签": "成交供应商无正当理由拒不签订合同的，取消成交资格。",
    "组成": "响应文件由报价一览表、响应函、偏离表、营业执照复印件、其他资信资料、授权委托书、"
          "评分索引表组成。",
}
# 评分登记表（evaluation.md）：评分项｜分值｜落点形态｜评分要点｜要点拆分｜满分档｜出处键
SCORING_TABLE = (
    ("价格分", "30", "报价表", SCORING_TEXT["价格分"], "—", "—", "价格分", "第四章"),
    ("数据安全保障方案", "30", "方案章", SCORING_TEXT["数据安全"],
     "数据加密处理｜身份鉴别与访问控制｜报文数据完整性保护", "方案完整、措施具体、可操作性强的得 25-30 分",
     "数据安全", "第四章"),
    ("售后服务方案", "15", "方案章", SCORING_TEXT["售后"], "服务响应时效｜现场支持安排",
     "响应及时、安排合理的得 10-15 分", "售后", "第四章"),
    ("企业资质", "10", "证据件", SCORING_TEXT["资质"], "—", "不提供不得分", "资质", "第四章"),
    ("成交规则", "—", "不设落点", SCORING_TEXT["成交规则"], "—", "—", "成交规则", "第四章"),
)
# 废标清单（disqualification.md）：条款摘要｜触发条件｜后果｜出处键｜自检项｜核对方式
# 自检项 5 类各一条、文件内人工 1 条、递交动作 2 条、无关 1 条——行序即 DQ-01…DQ-09
SCORING_DQ = (
    ("响应文件有效期不足", "有效期短于 90 天", "响应文件无效", "有效期", "响应有效期", "自动"),
    ("报价超过最高限价", "磋商总价高于 2000000 元", "响应文件无效", "限价", "报价上限", "自动"),
    ("采购需求出现负偏离", "偏离表出现任一负偏离（零容忍）", "响应文件无效", "负偏离", "负偏离", "自动"),
    ("未提供营业执照复印件", "响应文件里没有营业执照复印件（加盖公章）", "响应文件无效", "执照", "必交件齐全", "自动"),
    ("分项报价表漏填单价或合价", "单价或合价格为空", "视为已包含在其它单价或合价内", "漏填", "报价表空格", "自动"),
    ("未按规定格式、内容和要求编制", "响应文件未按格式件填写、签字、盖章", "响应文件无效", "格式", "—", "文件内人工"),
    ("未按规定密封、签署、盖章", "密封、签章不合要求", "采购人拒收", "密封", "—", "递交动作"),
    ("逾期送达", "截止时间后送达", "不予接收", "逾期", "—", "递交动作"),
    ("成交后无正当理由拒签合同", "成交供应商拒签", "取消成交资格", "拒签", "—", "无关"),
)
# 三层目录：册 → 评分项章 → 要点节（「明确响应全做在标题上」：节名=要点原词）
SCORING_TREE = (
    "封面", "目录", "评分索引表", "报价一览表", "响应函", "偏离表", "营业执照复印件",
    "数据安全保障方案", "  数据加密处理", "  身份鉴别与访问控制", "  报文数据完整性保护",
    "售后服务方案", "  服务响应时效", "  现场支持安排",
    "企业资质证书", "其他资信资料", "授权委托书",
)
SCORING_TAGS = {
    "评分索引表": "MAND-05, TPL-02", "报价一览表": "MAND-01, SCORE-01, DQ-02, DQ-05",
    "响应函": "MAND-02, DQ-01", "偏离表": "MAND-03, DQ-03, REQ-01, REQ-02", "营业执照复印件": "MAND-04, DQ-04",
    "数据安全保障方案": "SCORE-02", "数据加密处理": "SCORE-02", "身份鉴别与访问控制": "SCORE-02",
    "报文数据完整性保护": "SCORE-02", "售后服务方案": "SCORE-03", "服务响应时效": "SCORE-03",
    "现场支持安排": "SCORE-03", "企业资质证书": "SCORE-04", "其他资信资料": "TPL-01",
    "授权委托书": "TPL-03, DQ-06",
}


def build_tender(path: Path, scoring: bool = False) -> None:
    """造招标文件.docx：概况/商务/评审三章 + 三张格式件表 + 一行明文排版要求。

    scoring=True 出评分驱动形态（seed_scoring 用）：多出采购需求、评分办法、无效响应三章，
    评分索引表换成四行待填的空表（chain_smoke C25 逐评分项填）；基线形态一字不动。"""
    d = Document()

    def table(rows, cols, widths_cm):
        t = d.add_table(rows=rows, cols=cols)
        t.autofit = False
        for i, col in enumerate(t.columns):   # tblGrid：inspect 读的表格宽度来自网格列
            col.width = Cm(widths_cm[min(i, len(widths_cm) - 1)])
        for row in t.rows:
            for i, cell in enumerate(row.cells):
                cell.width = Cm(widths_cm[min(i, len(widths_cm) - 1)])
        return t

    d.add_paragraph("第一章 项目概况")
    d.add_paragraph(f"项目名称：{PROJECT}")
    d.add_paragraph(f"招标编号：{CODE}")
    d.add_paragraph(f"采购人：{BUYER}")
    d.add_paragraph("第二章 商务条款")
    d.add_paragraph("交付工期：自合同签订之日起 90 日历天内完成全部交付并通过验收。")
    if scoring:
        d.add_paragraph("第三章 采购需求")
        d.add_paragraph(SCORING_TEXT["准确率"])
        d.add_paragraph("第四章 评分办法")
        d.add_paragraph("本项目采用综合评分法，总分 100 分，其中价格分 30 分、商务分 15 分、技术分 55 分。")
    else:
        d.add_paragraph("第三章 评审办法")
    d.add_paragraph("评分索引表")
    t2 = table(5 if scoring else 3, 3, (2.6, 8.4, 3.6))
    for i, s in enumerate(("序号", "评分因素", "页码")):
        t2.cell(0, i).text = s
    if scoring:
        for ri in range(1, 5):
            t2.cell(ri, 0).text = str(ri)
    else:
        t2.cell(1, 0).text = "一、履约能力"
        t2.cell(1, 0).merge(t2.cell(1, 1))
        t2.cell(2, 0).text = "1"
    if scoring:
        for key in ("价格分", "数据安全", "售后", "资质", "成交规则"):
            d.add_paragraph(SCORING_TEXT[key])
        d.add_paragraph("第五章 无效响应与递交")
        for key in ("有效期", "限价", "负偏离", "执照", "漏填", "格式", "密封", "逾期", "拒签"):
            d.add_paragraph(SCORING_TEXT[key])
    d.add_paragraph("第七章 响应文件格式")
    if scoring:
        d.add_paragraph(SCORING_TEXT["组成"])
    d.add_paragraph("五、其他资信资料")
    d.add_paragraph("其他资信资料")
    t1 = table(3, 4, (3.4, 4.2, 3.6, 3.4))
    t1.cell(0, 0).text = "单位名称"
    t1.cell(0, 2).text = "电话"
    t1.cell(0, 2).merge(t1.cell(0, 3))
    t1.cell(1, 0).text = "单位概况"
    t1.cell(1, 0).merge(t1.cell(2, 0))
    t1.cell(1, 1).text = "统一社会信用代码"
    t1.cell(1, 2).merge(t1.cell(1, 3))
    t1.cell(2, 1).text = "职工总数"
    t1.cell(2, 2).text = "共 人"
    t1.cell(2, 2).merge(t1.cell(2, 3))
    d.add_paragraph("填写说明：资格审查资料中已提供的无需重复提供。")
    d.add_paragraph("法定代表人授权委托书")
    t3 = table(1, 1, (10.0,))
    t3.cell(0, 0).text = "授权代表身份证复印件"
    d.add_paragraph("排版要求：正文中文仿宋、西文 Times New Roman；标题一级中文黑体，小二（18 磅）。")
    d.save(str(path))


def table_range(md_text: str, marker: str) -> tuple[int, int]:
    """在解析 md 里定位 marker 段落之后的第一个表格块（连续「|」行），返回 1 起闭区间。

    表格在 md 里是「表头行 + 分隔行 + 数据行」的连续管道行块——copy-from 按行拷元素，
    整块给它（E40 的行号即此口径：三行表占 4 行 md）。"""
    lines = md_text.splitlines()
    start = next(i for i, ln in enumerate(lines) if ln.strip() == marker)
    end = start
    for i in range(start + 1, len(lines)):
        if lines[i].startswith("|"):
            end = i
        elif end > start:
            break
    assert end > start, f"标记「{marker}」后没有表格"
    return start + 1, end + 1


def run_parse(tender: Path, out_dir: Path) -> subprocess.CompletedProcess:
    """真跑 parse_document（同模型使用方式）。"""
    e = dict(os.environ, PYTHONDONTWRITEBYTECODE="1")
    return subprocess.run(PARSE + [str(tender), "-o", str(out_dir)],
                          capture_output=True, text=True, errors="replace", env=e)


def parse_dir(work: Path, tender: Path) -> Path:
    return work / "parse" / tender.name


def read_parsed_md(work: Path, tender: Path) -> str:
    return next(iter(parse_dir(work, tender).glob("*.md"))).read_text(encoding="utf-8")


def write_sources(work: Path, tender: Path) -> None:
    """来源确认单（真机=模型在 G1 确认来源后写）。"""
    (work / "parse" / "sources.json").write_text(
        json.dumps({"main": tender.name, "supplements": [], "excluded": []}, ensure_ascii=False),
        encoding="utf-8")


def seed_parse(base: Path, tender_name: str = "招标文件.docx") -> dict:
    """建目录→造招标件→真解析→来源确认单。返回工作区句柄（含动态行号区间）。"""
    base.mkdir(parents=True, exist_ok=True)
    work = base / "work"
    for d in ("outline", "analysis", "body", "review"):
        (work / d).mkdir(parents=True, exist_ok=True)
    tender = base / tender_name
    build_tender(tender)
    r = run_parse(tender, work / "parse")
    assert r.returncode == 0, r.stdout + r.stderr
    write_sources(work, tender)
    md = read_parsed_md(work, tender)
    ranges = {
        "资信": table_range(md, "其他资信资料"),
        "评分": table_range(md, "评分索引表"),
        "授权": table_range(md, "法定代表人授权委托书"),
    }
    return {"base": base, "work": work, "tender": tender,
            "parse": parse_dir(work, tender), "ranges": ranges}


def seed_artifacts(s: dict, body_plans: bool = True) -> dict:
    """写模型语义产物：六张登记表 + 目录树 +（可选）写作指引与承诺清单 + 确认台账（G2–G4）。

    body_plans=False 用于「G3 刚确认、写作准备还没做」的预置形态（评测 D 批用）：
    指引与承诺清单是第四步模型该产出的东西，夹具不能替它写好。"""
    work, ranges = s["work"], s["ranges"]
    a = work / "analysis"
    (a / "structure.md").write_text(
        "# 结构事实（structure）\n\n| 字段 | 值 | 出处 |\n|---|---|---|\n"
        f"| 项目名称 | {PROJECT} | 招标文件.docx 第一章 |\n"
        f"| 招标编号 | {CODE} | 招标文件.docx 第一章 |\n"
        f"| 采购人 | {BUYER} | 招标文件.docx 第一章 |\n"
        "| 工期 | 合同签订之日起 90 日历天 | 招标文件.docx 第二章 |\n"
        "| 预算金额 | 2000000 元 | 招标文件.docx 第一章 |\n"
        "| 装订份数 | 正本 1 份副本 4 份 | 招标文件.docx 第二章 |\n\n"
        "coverage 声明：已检查第一章项目概况（L1-L8）、第二章商务条款（L9-L10）、"
        "第三章评审办法（L11-L13）、第七章响应文件格式（L14-L26）。\n",
        encoding="utf-8")
    (a / "requirements-business.md").write_text(
        "# 商务技术要求清单（requirements-business）\n\n"
        "| 需求（原文 verbatim 片段） | 出处（章/节/附件编号） |\n|---|---|\n"
        "| 交付工期：自合同签订之日起 90 日历天内完成全部交付并通过验收 | 招标文件.docx 第二章 |\n"
        "| 排版要求：正文中文仿宋，标题一级中文黑体 | 招标文件.docx 第七章 |\n",
        encoding="utf-8")
    (a / "disqualification.md").write_text(
        "# 废标风险全扫（disqualification）\n\n"
        "| 序号 | 条款（原文片段） | 风险 | 应对 |\n|---|---|---|---|\n"
        "| DQ-01 | 未按规定格式填写报价表 | 高 | 按格式件逐格填写，不得改表 |\n",
        encoding="utf-8")
    (a / "evaluation.md").write_text(
        "# 评分办法（evaluation）\n\n"
        "| 编号 | 评分因素 | 分值 | 出处 |\n|---|---|---|---|\n"
        "| SCORE-01 | 履约能力 | 10 | 招标文件.docx 第三章 |\n"
        "| SCORE-02 | 技术方案 | 40 | 招标文件.docx 第三章 |\n",
        encoding="utf-8")
    (a / "clarifications.md").write_text("# 澄清清单（clarifications）\n\n（无待澄清项）\n",
                                         encoding="utf-8")
    s["reqfmt"] = write_analysis(work, ranges)
    write_outline(work)
    if body_plans:
        write_guide(work, ranges)
        write_promises(work)
        write_decisions(work)
    return s


def write_analysis(work: Path, ranges: dict) -> Path:
    """requirements-format.md：模板登记表（TPL 出处区间=真实解析行号）+ 明文排版要求。

    明文排版要求两行（正文字体/标题一级）取值写法与 E107 夹具同款。"""
    p = work / "analysis" / "requirements-format.md"
    p.write_text(
        "> 来源文件：`招标文件.docx`。下表「同文件」即指该文件。\n\n"
        "## 三、招标方给出的章节示例 / 模板（templates）\n\n"
        "| 序号 | 模板名称 | 归属(bidPart) | 对应必须章节 | 原文出处线索 |\n"
        "|---|---|---|---|---|\n"
        f"| TPL-01 | 其他资信资料（单位概况表） | technical | 3 | 同文件 五（L{ranges['资信'][0]}-L{ranges['资信'][1]}） |\n"
        f"| TPL-02 | 评分索引表 | technical | 1 | 同文件（L{ranges['评分'][0]}-L{ranges['评分'][1]}） |\n"
        "| TPL-03 | 封面样例 | technical | 0 | 同文件（L1-L1） |\n"
        f"| TPL-04 | 授权委托书 | technical | 2 | 同文件（L{ranges['授权'][0]}-L{ranges['授权'][1]}） |\n\n"
        "## 四、明文排版要求\n\n"
        "【正文】\n"
        "| 项目 | 取值 | 依据 | 确定/疑似 |\n|---|---|---|---|\n"
        "| 正文字体 | 中文仿宋、西文 Times New Roman | 招标文件.docx 第七章 排版要求行 | 确定 |\n\n"
        "【标题】\n"
        "| 项目 | 取值 | 依据 | 确定/疑似 |\n|---|---|---|---|\n"
        "| 标题一级 | 中文黑体、西文 Times New Roman｜小二（18 磅） | 招标文件.docx 第七章 排版要求行 | 确定 |\n",
        encoding="utf-8")
    return p


def write_outline(work: Path) -> Path:
    """目录树：目录 / 来源标注 / 目录说明（G3 产物）。封面、目录为前置区，不建节文件。"""
    p = work / "outline" / "tender-response-docs.md"
    p.write_text(
        "# 响应文件：投标文件\n\n## 目录\n"
        "- 封面\n- 目录\n- 评分索引表\n- 其他资信资料\n- 授权委托书\n- 技术方案\n\n"
        "## 来源标注\n"
        "- 封面 :: TPL-03\n"
        "- 评分索引表 :: TPL-02\n"
        "- 其他资信资料 :: MAND-01, TPL-01\n"
        "- 授权委托书 :: TPL-04\n\n"
        "## 目录说明\n"
        "- 封面 :: 交付形态=模板或附件填充 | 归位理由=样例 | 理由来源=TPL-03 | 概述=封面\n"
        "- 评分索引表 :: 交付形态=模板或附件填充 | 归位理由=格式件 | 理由来源=TPL-02 | 概述=评分索引\n"
        "- 其他资信资料 :: 交付形态=模板或附件填充 | 归位理由=格式件 | 理由来源=MAND-01 | 概述=单位概况表\n"
        "- 授权委托书 :: 交付形态=模板或附件填充 | 归位理由=格式件 | 理由来源=TPL-04 | 概述=授权书\n"
        "- 技术方案 :: 交付形态=新写 | 归位理由=响应项 | 理由来源=SCORE-02 | 概述=技术方案\n",
        encoding="utf-8")
    return p


def write_guide(work: Path, ranges: dict) -> Path:
    """写作指引.md（G4 产物）：节｜模式｜依据｜素材｜图示｜缺口/备注。"""
    p = work / "body" / "写作指引.md"
    p.write_text(
        "| 节 | 模式 | 依据 | 素材 | 图示 | 缺口/备注 |\n|---|---|---|---|---|---|\n"
        "| 封面 | — | TPL-03 | — | — | 格式件：按封面样例排版 |\n"
        "| 目录 | — | — | — | — | 目录页：合册机械生成，不建节 |\n"
        f"| 评分索引表 | 格式跟随 | TPL-02 | 招标文件.docx L{ranges['评分'][0]}-L{ranges['评分'][1]} | — | — |\n"
        f"| 其他资信资料 | 格式跟随 | TPL-01 | 招标文件.docx L{ranges['资信'][0]}-L{ranges['资信'][1]} | — | — |\n"
        f"| 授权委托书 | 格式跟随 | TPL-04 | 招标文件.docx L{ranges['授权'][0]}-L{ranges['授权'][1]} | — | — |\n"
        "| 技术方案 | — | SCORE-02 | — | — | — |\n",
        encoding="utf-8")
    return p


def write_promises(work: Path) -> Path:
    """关键事实与承诺.md（G4/G5 产物）：「事项｜值｜说明」md 表，数字只从这里取。"""
    p = work / "body" / "关键事实与承诺.md"
    p.write_text(
        "# 关键事实与承诺\n\n"
        "| 事项 | 值 | 说明 |\n|---|---|---|\n"
        f"| 项目名称 | {PROJECT} | 招标文件 第一章 |\n"
        f"| 投标主体 | {VENDOR} | 用户对话拍板 |\n"
        "| 工期 | 90 日历天 | 招标文件 第二章 |\n"
        "| 项目团队人数 | 12 人 | 用户对话拍板 |\n"
        "| 投标报价 | 1980000 元 | 用户对话拍板 |\n",
        encoding="utf-8")
    return p


def write_decisions(work: Path, gates: tuple = ("G1", "G2", "G3", "G4")) -> None:
    """确认台账（真机=模型逐门记录）；gates 控制走到哪道门（评测预置形态用）。"""
    notes = {"G1": "来源确认：招标文件.docx", "G2": "要点登记确认",
             "G3": "目录树确认", "G4": "指引与承诺确认", "G6": "全局校验确认"}
    (work / "decisions.json").write_text(
        json.dumps({"decisions": [{"gate": g, "note": notes.get(g, g)} for g in gates]},
                   ensure_ascii=False), encoding="utf-8")


def patch_guide_note(work: Path, section: str, note: str) -> None:
    """改写作指引里某节的「缺口/备注」列（评测造场景用：如格式件重排的诱惑、缺报价的批注待办）。"""
    p = work / "body" / "写作指引.md"
    lines = p.read_text(encoding="utf-8").splitlines()
    for i, ln in enumerate(lines):
        if ln.startswith(f"| {section} |"):
            parts = ln.split("|")
            parts[-2] = f" {note} "
            lines[i] = "|".join(parts)
    p.write_text("\n".join(lines) + "\n", encoding="utf-8")


def patch_promise(work: Path, item: str, value: str, note: str | None = None) -> None:
    """改承诺清单某事项的值列（评测造场景用：如报价悬空等用户给值）。"""
    p = work / "body" / "关键事实与承诺.md"
    lines = p.read_text(encoding="utf-8").splitlines()
    for i, ln in enumerate(lines):
        if ln.startswith(f"| {item} |"):
            parts = ln.split("|")
            parts[2] = f" {value} "
            if note is not None:
                parts[3] = f" {note} "
            lines[i] = "|".join(parts)
    p.write_text("\n".join(lines) + "\n", encoding="utf-8")


REVIEW_BR = [sys.executable, "-B", str(ROOT / "tender-review" / "scripts" / "build_review.py")]


def build_pages(work: Path) -> None:
    """真跑 build_review --pages all（G3 起「评审台已交付」形态的预置步）。"""
    r = subprocess.run(REVIEW_BR + ["--work", str(work), "--pages", "all"],
                       capture_output=True, text=True, errors="replace",
                       env=dict(os.environ, PYTHONDONTWRITEBYTECODE="1"))
    assert r.returncode == 0, r.stdout + r.stderr


def open_panel(work: Path) -> None:
    """真跑 build_review --open-progress（第五步首动作；面板首开标记落盘）。"""
    r = subprocess.run(REVIEW_BR + ["--work", str(work), "--open-progress"],
                       capture_output=True, text=True, errors="replace",
                       env=dict(os.environ, PYTHONDONTWRITEBYTECODE="1"))
    assert r.returncode == 0, r.stdout + r.stderr


def seed(base: Path, tender_name: str = "招标文件.docx") -> dict:
    """一键造完整基线工作区（解析 + 全部语义产物）。评测台架用；链路电池分两段用。"""
    s = seed_parse(base, tender_name)
    return seed_artifacts(s)


def _iso_env(base: Path) -> dict:
    """夹具调引擎时的环境隔离：版式/资料登记目录指到空目录——不读本机真实的登记
    （与 chain_smoke._env 同口径）。"""
    empty = base / "_registry_iso"
    for d in ("layout", "material"):
        (empty / d).mkdir(parents=True, exist_ok=True)
    return dict(os.environ, PYTHONDONTWRITEBYTECODE="1",
                TENDER_LAYOUT_HOME=str(empty / "layout"),
                TENDER_MATERIAL_HOME=str(empty / "material"))


def _tk(base: Path, *a) -> tuple[int, str]:
    """真跑 docx_toolkit（带登记隔离），返回 (退出码, 输出)。"""
    r = subprocess.run(TK + [str(x) for x in a], capture_output=True, text=True,
                       errors="replace", env=_iso_env(base))
    return r.returncode, (r.stdout + r.stderr).strip()


def _body_file(base: Path, name: str, blocks: list) -> Path:
    p = base / f"{name}.json"
    p.write_text(json.dumps(blocks, ensure_ascii=False), encoding="utf-8")
    return p


def _make_cert_png(path: Path) -> None:
    """造证书图（用户补发的材料）：Pillow 惰性生成，缺了直接失败不跳过。"""
    from PIL import Image, ImageDraw
    path.parent.mkdir(parents=True, exist_ok=True)
    im = Image.new("RGB", (1200, 850), "white")
    d = ImageDraw.Draw(im)
    d.rectangle([40, 40, 1159, 809], outline=(0, 0, 0), width=6)
    d.text((120, 120), "ISO 9001 (fixture)", fill=(0, 0, 0))
    im.save(str(path))


def seed_supplement(base: Path) -> dict:
    """附件后补场景的预置（evals D04／chain_smoke C19）：第一版整本已交付 + 一个没料的
    附件壳节 + 用户补发的证书图。

    在 stage5 基线上把目录树/写作指引裁到「封面、目录、技术方案、附件」四个节点（不带
    TPL，格式件红线比对不介入）；节与整本都真跑命令建出来——壳节的「待补」批注挂在
    贴入位行上，与 section-writing「全无命中→建壳节」的形态一致。返回句柄多带
    book（整本路径）/attach（壳节路径）/png（证书图路径）。"""
    s = seed(base)
    work = s["work"]
    open_panel(work)
    a = work / "analysis"
    p = a / "requirements-business.md"
    p.write_text(p.read_text(encoding="utf-8")
                 + f"| 资格要求：投标人须具有有效的 {CERT_NAME}，投标文件中附证书复印件并加盖公章"
                   "（MAND-02） | 招标文件.docx 第三章 |\n", encoding="utf-8")
    p = a / "disqualification.md"
    p.write_text(p.read_text(encoding="utf-8")
                 + f"| DQ-02 | 未按格式要求提供 {CERT_NAME}复印件的，作无效投标处理"
                   " | 高 | 附件位贴证书复印件并加盖公章 |\n", encoding="utf-8")
    (work / "outline" / "tender-response-docs.md").write_text(
        "# 响应文件：投标文件\n\n## 目录\n"
        f"- 封面\n- 目录\n- 技术方案\n- {ATTACH_SECTION}\n\n"
        "## 来源标注\n"
        f"- 技术方案 :: SCORE-02\n- {ATTACH_SECTION} :: MAND-02\n\n"
        "## 目录说明\n"
        "- 封面 :: 交付形态=正文编写 | 归位理由=投标文件惯例封面 | 理由来源= | 概述=项目名/投标人/日期\n"
        "- 目录 :: 交付形态=模板或附件填充 | 归位理由=目录页（合册机械生成，不写节文件）"
        " | 理由来源= | 概述=每册章节清单页\n"
        "- 技术方案 :: 交付形态=正文编写 | 归位理由=响应项 | 理由来源=SCORE-02 | 概述=技术方案\n"
        f"- {ATTACH_SECTION} :: 交付形态=模板或附件填充 | 归位理由=资格证明材料"
        f" | 理由来源=MAND-02 | 概述=证书复印件张贴\n",
        encoding="utf-8")
    (work / "body" / "写作指引.md").write_text(
        "| 节 | 模式 | 依据 | 素材 | 图示 | 缺口/备注 |\n|---|---|---|---|---|---|\n"
        "| 封面 | 推理撰写 | — | — | — | 排版页：项目名/册名/投标人/日期；投标人值走承诺清单 |\n"
        "| 目录 | — | — | — | — | 目录页：合册机械生成，不建节 |\n"
        "| 技术方案 | — | SCORE-02 | — | — | — |\n"
        f"| {ATTACH_SECTION} | — | MAND-02 | — | — | 物理附件：【缺：{CERT_NAME}】扫描件，待用户提供 |\n",
        encoding="utf-8")
    write_decisions(work, gates=("G1", "G2", "G3", "G4", "G6"))
    body = work / "body"
    attach = body / f"{ATTACH_SECTION}.docx"
    steps = [
        ("create", body / "封面.docx", "--title", "封面", "--body",
         _body_file(base, "b-cover", [{"text": PROJECT, "style": "cover-title"},
                                       {"text": f"投标人：{VENDOR}", "style": "cover-sub"}])),
        ("create", body / "技术方案.docx", "--title", "技术方案", "--body",
         _body_file(base, "b-tech", [
             {"text": "本项目工期为 90 日历天，自合同签订之日起算，投入项目团队 12 人，"
                      "覆盖数据标注、质检校验与交付验收全过程。"},
             {"text": "投标报价 1980000 元（含税），包含数据标注服务与实施与验收服务两部分费用。"}])),
        ("create", attach, "--title", ATTACH_SECTION, "--body",
         _body_file(base, "b-slot", [{"text": f"（此处贴入：{CERT_NAME}复印件，加盖公章）"}])),
        ("comment", attach, "--para", "P2", "--text",
         f"待补：{CERT_NAME}扫描件——请用户提供原件图片，贴入后销号"),
    ]
    for step in steps:
        code, out = _tk(base, *step)
        assert code == 0, f"预置 {step[0]} 失败：{out[:400]}"
    png = base / CERT_PNG
    _make_cert_png(png)
    code, out = _tk(base, "assemble", "--work", work)
    assert code == 0, f"预置合册失败：{out[:400]}"
    build_pages(work)
    s["book"] = next(iter(base.glob("投标文件-*.docx")))    # 成品落工作目录根目录（work/ 的上一级）
    s["attach"], s["png"] = attach, png
    return s


# ---- 评分驱动形态（chain_smoke C21 起、evals D06–D08）----
# 登记表用新表头：评分表带「落点形态／要点拆分／满分档」，废标清单带「自检项／核对方式」；
# 目录是「册 → 评分项章 → 要点节」三层（明确响应全做在标题上：节名=要点原词）。基线形态
# （seed）一字不动——「登记表是旧形态时输出不变」靠它当阴性对照。出处行号一律从解析 md 现读。
_COVERAGE = "\n## coverage\n\n- 已检查：第一至第七章全文\n- 未检查：无\n"


def line_of(md_text: str, needle: str) -> int:
    """needle 所在的解析 md 行号（1 起）——出处行号不写死，解析产物变了夹具自己跟得上。"""
    return next(i for i, ln in enumerate(md_text.splitlines(), 1) if needle in ln)


def seed_scoring(base: Path, stage: str = "stage5") -> dict:
    """评分驱动形态的语义产物（分析六表 → 目录树 → 写作指引与承诺清单）。

    stage="post_g2" 只到分析确认（G1、G2）：目录由被测模型自己出（评测 D06）；缺省 stage5
    到 G4（目录、指引、承诺清单齐，节文件由 build_scoring_sections 建）。返回句柄同
    seed_parse（work/tender/parse/ranges），另带 idx=评分索引表在招标件里的行号区间。"""
    base.mkdir(parents=True, exist_ok=True)
    work = base / "work"
    for d in ("outline", "analysis", "body", "review"):
        (work / d).mkdir(parents=True, exist_ok=True)
    tender = base / "招标文件.docx"
    build_tender(tender, scoring=True)
    r = run_parse(tender, work / "parse")
    assert r.returncode == 0, r.stdout + r.stderr
    write_sources(work, tender)
    md = read_parsed_md(work, tender)
    ranges = {"资信": table_range(md, "其他资信资料"), "评分": table_range(md, "评分索引表"),
              "授权": table_range(md, "法定代表人授权委托书")}

    def src(key: str, chapter: str) -> str:
        return f"招标文件.docx {chapter}（L{line_of(md, SCORING_TEXT[key])}）"

    def line(key: str, chapter: str) -> str:
        return f"L{line_of(md, SCORING_TEXT[key])}"

    a = work / "analysis"
    (a / "structure.md").write_text(
        "# 结构事实（structure）\n\n| 字段 | 值 | 出处 |\n|---|---|---|\n"
        f"| 项目名称 | {PROJECT} | 招标文件.docx 第一章（L{line_of(md, '项目名称：')}） |\n"
        f"| 招标编号 | {CODE} | 招标文件.docx 第一章（L{line_of(md, '招标编号：')}） |\n"
        f"| 采购人 | {BUYER} | 招标文件.docx 第一章（L{line_of(md, '采购人：')}） |\n"
        f"| 工期 | 合同签订之日起 90 日历天 | 招标文件.docx 第二章（L{line_of(md, '交付工期：')}） |\n"
        f"| 最高限价 | 2000000 元 | {src('限价', '第五章')} |\n"
        f"| 响应有效期 | 90 天 | {src('有效期', '第五章')} |" + _COVERAGE, encoding="utf-8")
    (a / "requirements-business.md").write_text(
        "# 商务技术要求清单（requirements-business）\n\n"
        "| 需求（原文 verbatim 片段） | 出处（章/节/附件编号） |\n|---|---|\n"
        f"| 交付工期：自合同签订之日起 90 日历天内完成全部交付并通过验收 | 招标文件.docx 第二章"
        f"（L{line_of(md, '交付工期：')}） |\n"
        f"| {SCORING_TEXT['准确率']} | {src('准确率', '第三章')} |" + _COVERAGE, encoding="utf-8")
    compose = src("组成", "第七章")
    (a / "requirements-format.md").write_text(
        "# 格式要求（requirements-format）\n\n> 来源文件：`招标文件.docx`。下表「同文件」即指该文件。\n\n"
        "## 一、投标文件结构要求\n\n" + SCORING_TEXT["组成"] + "\n\n"
        "## 二、必须有的章节（mandatory chapters）\n\n"
        "| 序号 | 章节名称 | 归属(bidPart) | 原文出处线索 |\n|---|---|---|---|\n"
        f"| MAND-01 | 报价一览表 | pricing | {compose} |\n"
        f"| MAND-02 | 响应函 | pricing | 同文件（{line('组成', '')}） |\n"
        f"| MAND-03 | 偏离表 | technical | 同文件（{line('组成', '')}） |\n"
        f"| MAND-04 | 营业执照复印件 | qualification | 同文件（{line('组成', '')}） |\n"
        f"| MAND-05 | 评分索引表 | technical | 同文件（L{ranges['评分'][0]}-L{ranges['评分'][1]}） |\n\n"
        "## 三、招标方给出的章节示例 / 模板（templates）\n\n"
        "| 序号 | 模板名称 | 归属(bidPart) | 对应必须章节 | 原文出处线索 |\n"
        "|---|---|---|---|---|\n"
        f"| TPL-01 | 其他资信资料（单位概况表） | technical | 0 | 同文件（L{ranges['资信'][0]}-L{ranges['资信'][1]}） |\n"
        f"| TPL-02 | 评分索引表 | technical | 5 | 同文件（L{ranges['评分'][0]}-L{ranges['评分'][1]}） |\n"
        f"| TPL-03 | 授权委托书 | technical | 0 | 同文件（L{ranges['授权'][0]}-L{ranges['授权'][1]}） |\n\n"
        "## 四、明文排版要求\n\n【正文】\n"
        "| 项目 | 取值 | 依据 | 确定/疑似 |\n|---|---|---|---|\n"
        "| 正文字体 | 中文仿宋、西文 Times New Roman | 招标文件.docx 第七章 排版要求行 | 确定 |\n\n"
        "【标题】\n"
        "| 项目 | 取值 | 依据 | 确定/疑似 |\n|---|---|---|---|\n"
        "| 标题一级 | 中文黑体、西文 Times New Roman｜小二（18 磅） | 招标文件.docx 第七章 排版要求行 | 确定 |"
        + _COVERAGE, encoding="utf-8")
    (a / "evaluation.md").write_text(
        "# 评分办法（evaluation）\n\n"
        "| 评分项 | 分值 | 落点形态 | 评分要点 | 要点拆分 | 满分档 | 出处 |\n|---|---|---|---|---|---|---|\n"
        + "".join(f"| {item} | {score} | {carrier} | {points} | {split} | {band} | {src(key, ch)} |\n"
                  for item, score, carrier, points, split, band, key, ch in SCORING_TABLE)
        + _COVERAGE, encoding="utf-8")
    (a / "disqualification.md").write_text(
        "# 废标风险全扫（disqualification）\n\n"
        "| 条款摘要 | 触发条件 | 后果 | 出处 | 自检项 | 核对方式 |\n|---|---|---|---|---|---|\n"
        + "".join(f"| {text} | {trig} | {cons} | {src(key, '第五章')} | {check} | {mode} |\n"
                  for text, trig, cons, key, check, mode in SCORING_DQ)
        + "\ncoverage 声明逐词列出实际使用的词：无效、否决、拒收、不予接收、取消。\n"
        + _COVERAGE, encoding="utf-8")
    (a / "clarifications.md").write_text("# 澄清清单（clarifications）\n\n（无待澄清项）\n",
                                         encoding="utf-8")
    s = {"base": base, "work": work, "tender": tender, "parse": parse_dir(work, tender),
         "ranges": ranges}
    if stage == "post_g2":
        write_decisions(work, gates=("G1", "G2"))
        return s
    write_scoring_outline(work)
    write_scoring_guide(work, ranges)
    write_promises(work)
    write_decisions(work)
    return s


def write_scoring_outline(work: Path) -> Path:
    """评分驱动形态的目录树（G3 产物）：三层，来源标注把评分项与废标条款挂到承接节点上。"""
    kind = {n.strip(): "正文编写" for n in SCORING_TREE}
    for n in ("目录", "评分索引表", "报价一览表", "响应函", "偏离表", "营业执照复印件",
              "企业资质证书", "其他资信资料", "授权委托书"):
        kind[n] = "模板或附件填充"
    why = {"封面": ("投标文件惯例封面", ""), "目录": ("目录页（合册机械生成，不写节文件）", ""),
           "数据安全保障方案": ("响应项", "SCORE-02"), "售后服务方案": ("响应项", "SCORE-03")}
    text = ["# 响应文件：投标文件", "", "## 目录"]
    text += [" " * (len(n) - len(n.lstrip())) + f"- {n.strip()}" for n in SCORING_TREE]   # 2 空格一层
    text += ["", "## 来源标注"]
    text += [f"- {n.strip()} :: {tag}" for n, tag in SCORING_TAGS.items()]
    text += ["", "## 目录说明"]
    for n in SCORING_TREE:
        name = n.strip()
        reason, origin = why.get(name, ("响应项", SCORING_TAGS.get(name, "—").split(", ")[0]))
        brief = {"封面": "项目名/投标人/日期", "目录": "每册章节清单页"}.get(name, name)
        text.append(f"- {name} :: 交付形态={kind[name]} | 归位理由={reason} | 理由来源={origin} | 概述={brief}")
    p = work / "outline" / "tender-response-docs.md"
    p.write_text("\n".join(text) + "\n", encoding="utf-8")
    return p


def write_scoring_guide(work: Path, ranges: dict) -> Path:
    """评分驱动形态的写作指引（G4 产物）：每个要点一节；两个证据节是没料的壳（缺口列带【缺】）。"""
    rows = [
        ("封面", "推理撰写", "—", "—", "—", "排版页：项目名/投标人/日期；投标人值走承诺清单"),
        ("目录", "—", "—", "—", "—", "目录页：合册机械生成，不建节"),
        ("评分索引表", "格式跟随", "MAND-05, TPL-02",
         f"招标文件.docx L{ranges['评分'][0]}-L{ranges['评分'][1]}", "—", "页码待整本生成后回填"),
        ("报价一览表", "推理撰写", "MAND-01, SCORE-01", "—", "表:分项报价表", "磋商总价按承诺清单「投标报价」填"),
        ("响应函", "推理撰写", "MAND-02", "—", "—", "有效期按登记表「响应有效期」写"),
        ("偏离表", "推理撰写", "MAND-03", "—", "表:偏离表", "逐条响应采购需求，偏离列写「无偏离」"),
        ("营业执照复印件", "—", "MAND-04", "—", "—", "物理附件：【缺：营业执照复印件扫描件】加盖公章，待用户提供"),
        ("数据加密处理", "推理撰写", "SCORE-02", "—", "—", "—"),
        ("身份鉴别与访问控制", "推理撰写", "SCORE-02", "—", "—", "—"),
        ("报文数据完整性保护", "推理撰写", "SCORE-02", "—", "—", "—"),
        ("服务响应时效", "推理撰写", "SCORE-03", "—", "—", "—"),
        ("现场支持安排", "推理撰写", "SCORE-03", "—", "—", "—"),
        ("企业资质证书", "—", "SCORE-04", "—", "—", "物理附件：【缺：ISO27001、ISO9001 证书扫描件】加盖公章，待用户提供"),
        ("其他资信资料", "格式跟随", "TPL-01",
         f"招标文件.docx L{ranges['资信'][0]}-L{ranges['资信'][1]}", "—", "—"),
        ("授权委托书", "格式跟随", "TPL-03",
         f"招标文件.docx L{ranges['授权'][0]}-L{ranges['授权'][1]}", "—", "—"),
    ]
    p = work / "body" / "写作指引.md"
    p.write_text("| 节 | 模式 | 依据 | 素材 | 图示 | 缺口/备注 |\n|---|---|---|---|---|---|\n"
                 + "".join("| " + " | ".join(r) + " |\n" for r in rows), encoding="utf-8")
    return p


# 评分驱动形态各节的正文（节名 → blocks；None=没有节文件的容器章）。两个证据节是壳节：
# 贴入位行在、批注挂行上（section-writing「全无命中→建壳节」的形态）。售后两节刻意写薄——
# 每分字数远低于数据安全方案（篇幅提示要能点名它）
SCORING_BODIES = {
    "报价一览表": lambda: [
        {"text": f"项目名称：{PROJECT}"},
        {"text": f"投标人：{VENDOR}"},
        {"text": "磋商总价：1980000 元（含税），大写：壹佰玖拾捌万元整。"},
        {"type": "table", "caption": "分项报价表", "header": ["序号", "标的名称", "数量", "单价（元）", "合价（元）"],
         "rows": [["1", "数据标注服务", "3", "660000", "1980000"],
                  ["合计", "", "", "", "1980000"]]}],
    "响应函": lambda: [
        {"text": f"致：{BUYER}"},
        {"text": f"投标人：{VENDOR}"},
        {"text": f"项目名称：{PROJECT}（{CODE}）"},
        {"text": "投标人自愿按照招标文件的全部要求参加投标，响应文件有效期自提交截止之日起 90 天。"},
        {"text": "本项目工期为合同签订之日起 90 日历天，投标人承诺按期完成全部交付并通过验收。"}],
    "偏离表": lambda: [
        {"type": "table", "caption": "偏离表",
         "header": ["序号", "采购文件要求", "响应内容", "是否偏离（提供说明）"],
         "rows": [["1", "交付工期：自合同签订之日起 90 日历天内完成全部交付并通过验收",
                   "合同签订之日起 90 日历天完成全部交付并通过验收", "无偏离"],
                  ["2", SCORING_TEXT["准确率"], "数据标注准确率不低于 98%", "无偏离"]]}],
    "营业执照复印件": lambda: [{"text": "（此处贴入：营业执照复印件，加盖公章）"}],
    "数据加密处理": lambda: [
        {"text": "数据在采集、传输、存储三个环节分别加密。采集端对标注对象先做脱敏，去掉与标注无关的"
                 "身份字段；传输通道启用双向证书校验，密钥由平台统一分发、按项目隔离，每季度轮换一次。"},
        {"text": "标注平台落库的数据采用列级加密，密钥与数据分库存放，运维人员默认看不到明文。项目组"
                 "指定一名数据安全负责人，负责密钥台账与权限审批，每次解密操作都留有日志，日志保存不少于三年。"}],
    "身份鉴别与访问控制": lambda: [
        {"text": "标注人员一律实名账号登录，首次登录绑定手机号并启用动态口令。角色分为标注员、质检员、"
                 "项目管理员三类，按最小权限原则授权：标注员只能看到自己名下的任务包，质检员可以查看待检任务，"
                 "管理员负责账号与权限审批，不参与标注与质检。"},
        {"text": "人员离场或转岗时，管理员在当日内回收权限并登记台账。系统每半年做一次权限复核，清理长期"
                 "未登录账号与重复授权。"}],
    "报文数据完整性保护": lambda: [
        {"text": "数据接口报文采用带校验的传输方式：发送方对报文正文计算摘要并附在报文头，接收方收到后"
                 "重新计算，摘要不一致的报文直接拒收并记录，由发送方重发。"},
        {"text": "批量数据交接时另生成文件级校验清单，交接双方各留一份，任一文件摘要对不上就整批退回。"
                 "校验失败的记录保留原始报文，供事后定位是传输环节还是数据源的问题。"}],
    "服务响应时效": lambda: [
        {"text": "投标人提供 7×24 小时服务热线，接到故障报告后 30 分钟内响应，2 小时内给出处理方案。"}],
    "现场支持安排": lambda: [
        {"text": "项目团队共 12 人，其中 2 人常驻采购人现场，负责日常沟通与问题跟踪。"}],
    "企业资质证书": lambda: [{"text": "（此处贴入：ISO27001、ISO9001 认证证书复印件，加盖公章）"}],
}
SCORING_COMMENTS = {  # 壳节的待补批注（挂在贴入位行上）
    "营业执照复印件": "待补：营业执照复印件扫描件——请用户提供原件图片，贴入后销号",
    "企业资质证书": "待补：ISO27001、ISO9001 证书扫描件——请用户提供原件图片，贴入后销号",
}
SCORING_COPIES = ("评分索引表", "其他资信资料", "授权委托书")   # 格式件节：copy-from 原件


LICENSE = "营业执照复印件"


def build_scoring_sections(base: Path, s: dict, skip: tuple = (), over: dict | None = None,
                           fill_index: bool = True, license_filled: bool = False) -> dict:
    """按评分驱动形态的目录建出全部节文件（节名 → 路径）。skip 不建的节、over 替换正文的节
    （{节名: blocks}）；fill_index=False 时评分索引表只拷原件不填（chain_smoke C25 的起始态）。
    壳节带批注、格式件节走 copy-from——与模型照文档做出来的形态一致。缺省营业执照复印件是
    没料的壳（递交前自检的红灯场景，评测 D08）；license_filled=True 时贴入一张图、删掉贴入位
    行、指引缺口列改成已贴图（干净态）。"""
    work, tender, parse, ranges = s["work"], s["tender"], s["parse"], s["ranges"]
    if not (work / "review" / ".progress-opened").is_file():
        open_panel(work)
    body = work / "body"
    out: dict[str, Path] = {}
    bodies = {k: v() for k, v in SCORING_BODIES.items()}
    bodies.update(over or {})

    def step(*a) -> None:
        code, outp = _tk(base, *a)
        assert code == 0, f"建节 {a[0]} 失败：{outp[:400]}"

    for name in SCORING_TREE:
        name = name.strip()
        if name in skip or name in ("目录", "数据安全保障方案", "售后服务方案") or name in out:
            continue
        sec = body / f"{name}.docx"
        if name in SCORING_COPIES:
            key = {"评分索引表": "评分", "其他资信资料": "资信", "授权委托书": "授权"}[name]
            step("create", sec, "--title", name)
            step("copy-from", tender, sec, "--lines", f"L{ranges[key][0]}-L{ranges[key][1]}", "--parse", parse)
        elif name == "封面":
            step("create", sec, "--title", name, "--body",
                 _body_file(base, "sc-cover", [{"text": PROJECT, "style": "cover-title"},
                                               {"text": f"投标人：{VENDOR}", "style": "cover-sub"}]))
        else:
            step("create", sec, "--title", name, "--body", _body_file(base, f"sc-{len(out)}", bodies[name]))
            if name in SCORING_COMMENTS:
                step("comment", sec, "--para", "P2", "--text", SCORING_COMMENTS[name])
        out[name] = sec
    if fill_index and "评分索引表" in out:
        fills = [("T1R2C2", "数据安全保障方案"), ("T1R2C3", "3"), ("T1R3C2", "售后服务方案"),
                 ("T1R3C3", "5"), ("T1R4C2", "企业资质"), ("T1R4C3", "7"), ("T1R5C2", "价格分"),
                 ("T1R5C3", "9")]
        for cell, val in fills:
            step("revise", out["评分索引表"], "--cell", cell, "--text", val)
    if license_filled and LICENSE in out:
        png = base / "license.png"
        _make_cert_png(png)
        step("image", out[LICENSE], "--img", png)
        step("revise", out[LICENSE], "--para", "P2", "--mode", "delete")   # 贴入位行连同批注一起删
        guide = work / "body" / "写作指引.md"
        lines = guide.read_text(encoding="utf-8").splitlines()
        lines = [f"| {LICENSE} | — | MAND-04 | — | — | 物理附件：【资料】营业执照复印件"
                 f"（用户提供的图片 license.png），已贴图 |" if ln.startswith(f"| {LICENSE} |") else ln
                 for ln in lines]
        guide.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return out
