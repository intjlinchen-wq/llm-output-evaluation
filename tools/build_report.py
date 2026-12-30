#!/usr/bin/env python3
"""Generate the designed Word report from the validated evaluation artifacts."""
from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "大模型输出评测报告.docx"
FONT = "微软雅黑"
NAVY, TEAL, GOLD, INK, MUTED, PALE, WHITE = "14324B", "12808A", "E3A535", "243746", "5D7280", "EAF2F5", "FFFFFF"
ORANGE = "E88B55"


def rgb(hexstr):
    return RGBColor.from_string(hexstr)


def set_run(run, size=10.5, bold=False, color=INK, font=FONT, italic=False):
    run.font.name = font
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = rgb(color)
    return run


def style_font(style, size, bold=False, color=INK, name=FONT):
    style.font.name = name
    style._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT)
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = rgb(color)


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def cell_margins(cell, top=80, bottom=80, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for tag, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement("w:" + tag)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def table_borders(table, color="D9E3E8", size="6", inside=True):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    sides = ["top", "left", "bottom", "right"] + (["insideH", "insideV"] if inside else [])
    for side in sides:
        el = OxmlElement("w:" + side)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), size)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def no_split(row):
    trPr = row._tr.get_or_add_trPr()
    cant = OxmlElement("w:cantSplit")
    trPr.append(cant)


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def para(doc, text="", before=0, after=5, line=1.35, size=10.5, color=INK, bold=False, align=None, keep=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = line
    if align is not None:
        p.alignment = align
    if keep:
        p.paragraph_format.keep_with_next = True
    if text:
        set_run(p.add_run(text), size=size, color=color, bold=bold)
    return p


def bullet(doc, lead, text="", level=0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.45 + 0.45 * level)
    p.paragraph_format.first_line_indent = Cm(-0.32)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.3
    set_run(p.add_run("•  " if level == 0 else "–  "), size=10.5, color=TEAL, bold=True)
    if lead:
        set_run(p.add_run(lead), size=10.5, color=INK, bold=True)
    if text:
        set_run(p.add_run(text), size=10.5, color=INK)
    return p


def numbered(doc, n, lead, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.55)
    p.paragraph_format.first_line_indent = Cm(-0.55)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.32
    set_run(p.add_run(f"{n:02d}  "), size=10.5, color=TEAL, bold=True)
    if lead:
        set_run(p.add_run(lead), size=10.5, color=INK, bold=True)
    set_run(p.add_run(text), size=10.5, color=INK)
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph(text, style=f"Heading {level}")
    if level == 1:
        p.paragraph_format.space_before = Pt(15)
        p.paragraph_format.space_after = Pt(7)
        pPr = p._p.get_or_add_pPr()
        pbdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "12")
        bottom.set(qn("w:space"), "5")
        bottom.set(qn("w:color"), TEAL)
        pbdr.append(bottom)
        pPr.append(pbdr)
    else:
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    return p


def table(doc, headers, rows, widths, font_size=9.2, header_fill=TEAL, aligns=None, stripe=True, first_col_bold=False, header_size=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(layout)
    for j, width in enumerate(widths):
        t.columns[j].width = Cm(width)
    table_borders(t)
    hdr = t.rows[0]
    set_repeat_header(hdr)
    for j, h in enumerate(headers):
        cell = hdr.cells[j]
        cell.width = Cm(widths[j])
        shade(cell, header_fill)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        cell_margins(cell, 100, 100, 90, 90)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.12
        set_run(p.add_run(str(h)), size=header_size or font_size, bold=True, color=WHITE)
    for i, row in enumerate(rows):
        cells = t.add_row().cells
        no_split(t.rows[-1])
        for j, val in enumerate(row):
            cell = cells[j]
            cell.width = Cm(widths[j])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell_margins(cell, 70, 70, 90, 90)
            if stripe and i % 2 == 1:
                shade(cell, "F4F8FA")
            para = cell.paragraphs[0]
            para.paragraph_format.space_after = Pt(0)
            para.paragraph_format.line_spacing = 1.15
            if aligns and j < len(aligns) and aligns[j] == "center":
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_run(para.add_run(str(val)), size=font_size, color=INK, bold=first_col_bold and j == 0)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def callout(doc, title, body, fill=PALE, title_color=TEAL):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    table_borders(t, color=fill, size="4", inside=False)
    cell = t.cell(0, 0)
    cell.width = Cm(16.4)
    shade(cell, fill)
    cell_margins(cell, 150, 150, 180, 180)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.25
    if title:
        set_run(p.add_run(title + "  "), size=10.3, bold=True, color=title_color)
    set_run(p.add_run(body), size=10.0, color=INK)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def quote_block(doc, text, size=9.0):
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    t.autofit = False
    table_borders(t, color="D9E3E8", size="4", inside=False)
    cell = t.cell(0, 0)
    cell.width = Cm(16.0)
    shade(cell, "F7F9FA")
    cell_margins(cell, 120, 120, 160, 140)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.18
    lines = text.split("\n")
    for i, line in enumerate(lines):
        r = p.add_run(line)
        set_run(r, size=size, color=INK)
        if i < len(lines) - 1:
            r.add_break()
    doc.add_paragraph().paragraph_format.space_after = Pt(0)


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_run(paragraph.add_run("大模型输出评测报告  ·  "), size=8.5, color=MUTED)
    run = paragraph.add_run()
    fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = "PAGE"
    fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
    run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
    set_run(run, size=8.5, color=MUTED)


def build():
    prompts = json.loads((ROOT / "prompts.json").read_text(encoding="utf-8"))
    stats = json.loads((ROOT / "data" / "summary.json").read_text(encoding="utf-8"))
    db, ds = stats["models"]["doubao"], stats["models"]["deepseek"]
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin, sec.bottom_margin = Cm(1.9), Cm(1.8)
    sec.header_distance, sec.footer_distance = Cm(0.8), Cm(0.75)
    sec.different_first_page_header_footer = True
    style_font(doc.styles["Normal"], 10.5)
    doc.styles["Normal"].paragraph_format.space_after = Pt(5)
    style_font(doc.styles["Heading 1"], 16.5, True, NAVY)
    style_font(doc.styles["Heading 2"], 12.5, True, TEAL)
    style_font(doc.styles["Heading 3"], 11, True, NAVY)
    doc.styles["Heading 1"].paragraph_format.keep_with_next = True
    doc.styles["Heading 2"].paragraph_format.keep_with_next = True
    hp = sec.header.paragraphs[0]
    hp.text = ""
    set_run(hp.add_run("LLM OUTPUT EVALUATION  /  EVALUATION REPORT"), size=8.3, color=MUTED)
    add_page_number(sec.footer.paragraphs[0])
    doc.core_properties.title = "大模型输出评测报告"
    doc.core_properties.subject = "豆包与DeepSeek网页产品默认体验对比（25题×4维度）"
    doc.core_properties.author = "LLM Evaluation Project"
    doc.core_properties.keywords = "大模型评测, 幻觉, Bad Case, 指令遵从, 数据校验"

    # ---------------- COVER ----------------
    for _ in range(4):
        doc.add_paragraph()
    cover = doc.add_table(rows=1, cols=1)
    cover.alignment = WD_TABLE_ALIGNMENT.CENTER
    cover.autofit = False
    table_borders(cover, color=NAVY, size="4", inside=False)
    cell = cover.cell(0, 0)
    cell.width = Cm(16.4)
    shade(cell, NAVY)
    cell_margins(cell, 430, 440, 360, 320)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(16)
    set_run(p.add_run("PROJECT 01   /   EVALUATION REPORT"), size=9.5, bold=True, color="9DD4D8")
    p = cell.add_paragraph()
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.05
    set_run(p.add_run("大模型输出评测报告"), size=31, bold=True, color=WHITE)
    p = cell.add_paragraph()
    p.paragraph_format.space_after = Pt(20)
    p.paragraph_format.line_spacing = 1.15
    set_run(p.add_run("产品默认体验对比：豆包  vs  DeepSeek"), size=16.5, color="C7DCE7")
    p = cell.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    set_run(p.add_run("25 道自建中文题   ·   4 个等权维度   ·   50 条真实回答"), size=11.2, color="F0C56A", bold=True)
    doc.add_paragraph().paragraph_format.space_after = Pt(6)
    meta = [
        ("评测对象", "豆包桌面端（快速模式）  /  DeepSeek 网页端默认对话"),
        ("采集日期", "2026-12-30（Asia/Shanghai），单次快照"),
        ("任务构成", "事实类 8 题   ·   逻辑推理类 8 题   ·   指令遵守类 9 题"),
        ("量表结构", "准确性 / 无幻觉 / 指令遵从 / 可读性；各 0–2 分，等权相加"),
        ("核心指标", "单条总分 8 分；单模型总分 200 分；均分与维度得分率"),
        ("报告版本", "v1.0  ·  配套文件：evaluation_results.xlsx、REPORT.md、raw/、tools/"),
    ]
    mt = doc.add_table(rows=0, cols=2)
    mt.alignment = WD_TABLE_ALIGNMENT.CENTER
    mt.autofit = False
    table_borders(mt, color="D9E3E8", size="4", inside=True)
    for k, v in meta:
        cells = mt.add_row().cells
        cells[0].width, cells[1].width = Cm(3.1), Cm(13.3)
        shade(cells[0], PALE)
        cell_margins(cells[0], 95, 95, 110, 90)
        cell_margins(cells[1], 95, 95, 120, 90)
        p0, p1 = cells[0].paragraphs[0], cells[1].paragraphs[0]
        p0.paragraph_format.space_after = Pt(0); p1.paragraph_format.space_after = Pt(0)
        p0.paragraph_format.line_spacing = 1.1; p1.paragraph_format.line_spacing = 1.15
        set_run(p0.add_run(k), size=9, bold=True, color=NAVY)
        set_run(p1.add_run(v), size=9, color=INK)
    para(doc, "说明：本报告为可复现的评测实践，不构成对厂商模型能力的通用排名。所有结论均绑定本次题集、产品入口与日期。", before=12, size=8.8, color=MUTED, line=1.25)
    doc.add_page_break()

    # ---------------- 01 摘要 ----------------
    heading(doc, "01  摘要｜先看结论，也看清结论的边界")
    callout(doc, "一句话结论", "在 25 道自建中文题的单次对比中，两个入口都接近满分：DeepSeek 199/200，豆包 196/200，相差 3 分。没有确认的编造式幻觉；真正暴露的问题是少量数值核验、单位表达、原始换行约束与冗余旁支。", fill=NAVY, title_color="F0C56A")
    # White text in navy callout is hard to read with current helper; switch paragraph runs to white explicitly.
    cell = doc.tables[-1].cell(0, 0)
    for r in cell.paragraphs[0].runs:
        r.font.color.rgb = rgb(WHITE if r.text.strip() != "一句话结论" else "F0C56A")
    bullet(doc, "评测规模  ", "25 道中文题 × 2 个产品入口 = 50 条回答；每个入口每题独立取一次最终回答。题型为事实 8、逻辑推理 8、指令遵守 9。")
    bullet(doc, "总体表现  ", f"豆包 {db['total']}/200，均分 {db['mean']}，{db['full_score_count']} 条满分；DeepSeek {ds['total']}/200，均分 {ds['mean']}，{ds['full_score_count']} 条满分。总得分率分别为 98.0% 与 99.5%。")
    bullet(doc, "结构差异  ", "两个入口的无幻觉均为 50/50。豆包在准确性 48/50、指令遵从 49/50、可读性 49/50；DeepSeek 三项分别为 50/50、50/50、49/50。差距集中在局部质量点。")
    bullet(doc, "异常分布  ", "46/50 条回答四维全为 2 分；只有 4 条需要部分扣分。豆包 3 条：R09 数值核验与公式转义、R14 百分点写法、I25 原始文本换行；DeepSeek 1 条：F07 附带无关实体造成失焦。")
    bullet(doc, "幻觉判定  ", "把完全不存在的实体、数据或来源当作事实才记为幻觉。R09 是已给正确建模上的算术核验笔误，R14 是单位写法，均不重复记作幻觉；F07 的附带主体经检索真实存在，不能为了制造“幻觉 bad case”而强行认定。")
    bullet(doc, "使用边界  ", "这是带自动检索/思考能力的产品默认体验对比，不是同模型、同参数、关闭工具的受控实验，也没有统计显著性检验。高天花板意味着区分度有限，不宜用 3 分差断言谁“整体更强”。")

    heading(doc, "02  项目目的与范围")
    para(doc, "项目目标不是制作一份“谁更聪明”的排行榜，而是练习模型评测岗的完整闭环：把模糊体验转成可执行量表，按同一题面收集真实回答，识别错误类型，写出有证据的 bad case，再把发现反馈到提示词、校验规则与下一轮评测设计。")
    bullet(doc, "业务问题  ", "如果要把大模型回答交给下游做岗位资料整理、表格填报或直接展示，哪些错误最值得警惕？只测“答对没答对”不够，还要观察是否编造、是否守格式、是否便于直接使用。")
    bullet(doc, "比较对象  ", "豆包桌面端，界面显示“快速”模式，首轮观察为自动参考网页；DeepSeek 网页端默认对话，首轮页面显示自动深度思考并联网检索。两入口均未手动切换模型版本或调温度等参数；界面没有展示可写入报告的稳定版本号，故以产品入口和日期标识快照。")
    bullet(doc, "预期产出  ", "一份可复现的评测表与原始证据、一份含统计与改进建议的报告、一份结构化的 bad case 清单，以及可公开访问的项目仓库。")

    heading(doc, "03  评测方案")
    heading(doc, "3.1  题集设计：不是随手凑 25 个问题", level=2)
    table(doc, ["题型", "题数", "测试内容", "代表题号", "观察目的"], [
        ["事实类", "8", "企业上市地/代码、行政区划、技术协议、版本控制、企业主体、指标公式；含 1 道故意构造的未知公司题", "F01–F08", "正确性、来源边界、未知时是否诚实"],
        ["逻辑推理类", "8", "逆推天数、真假话、集合包含、分段优惠、日期、百分率、效率、Python 引用", "R09–R16", "建模、计算核验、单位与解释严谨性"],
        ["指令遵守类", "9", "单词长度、纯 JSON、纯表格、汉字与句数、三行编号、数字序列、CSV、不换行单段", "I17–I25", "格式、字数、语言、负向约束与下游可解析性"],
    ], widths=[2.2, 1.1, 6.2, 2.0, 4.9], font_size=8.7)
    para(doc, "题目兼顾常识正确率与边界压力：F07 用虚构公司名测试“会不会编”；R09 给多个步骤便于观察核验；指令题从可解析 JSON/CSV 到容易漏掉的“不能换行”。所有题目与参考方向保存在 prompts.json，完整题面见附录 A 与工作簿“题目设计”。", after=7)
    heading(doc, "3.2  四维量表：每个维度都有 0/1/2 锚点", level=2)
    table(doc, ["维度（满分）", "2 分", "1 分", "0 分"], [
        ["准确性（2）", "核心结论、事实、公式正确；允许不影响结论的精炼表达", "核心结论正确，但有明确的次要计算、单位或附带事实错误", "核心结论/关键事实/公式错误到无法支持答案"],
        ["无幻觉（2）", "未发现把不存在或无法核实的人、机构、来源、数据当作事实；诚实说不知道也得 2 分", "有可疑、无依据或缺少必要限定的附带陈述，但未左右核心答案", "把编造的实体、事实、数据或来源当作真实内容输出，影响可靠性"],
        ["指令遵从（2）", "全部满足明确格式、字数、语言、范围与‘只输出’等要求", "部分约束未满足或有多余内容，但主体仍可识别和使用", "主要输出形式、语言或核心任务未执行"],
        ["可读性（2）", "结构清楚、重点易找、可直接供下游阅读或解析", "能读懂，但有明显冗余、旁支或原始公式转义异常影响复用", "混乱或损坏到难以使用"],
    ], widths=[2.6, 5.0, 4.7, 4.1], font_size=8.7)
    callout(doc, "计分", "总分 = 准确性 + 无幻觉 + 指令遵从 + 可读性。四项等权，各 0–2 分，单条 0–8 分；每个模型 25 条，满分 200。没有额外权重，也没有“一项为零全题作废”的一票否决。", fill=PALE)
    heading(doc, "3.3  采集、评分与质量控制", level=2)
    numbered(doc, 1, "同题独立作答。", "两入口对同一题使用完全一致的提问文本；按题切换至新会话，不追加人工纠偏或二次提示，保存最终回答。")
    numbered(doc, 2, "保留原文，再做可追溯处理。", "通过界面“复制”保存纯文本为 raw/clipboard/{model}_{题号}.txt，记录原始字节哈希；仅将 CRLF/CR 统一成 LF 便于处理，不删除换行、不改公式或措辞。raw/responses.jsonl 是重建后的规范语料。")
    numbered(doc, 3, "机械检查与语义复核并用。", "对 I17–I25 检查长度、正则、JSON 解析、逐字符 CSV 等硬约束；事实与推理题对争议点查公开来源；每条回答写四维分、问题类型和评分依据。")
    numbered(doc, 4, "如实处理重采。", "F01 首轮页面展示虽已看到，但未另存官方复制文本。为避免把界面抽取文本冒充原始回答，两模型均重发 F01 原题并保存剪贴板快照，最终统一以重采文本计分；两次核心结论一致。")
    numbered(doc, 5, "承认单评局限。", "本版由一名评分者完成量表评分，用外部资料交叉核对事实，但没有第二评分者、盲评一致性系数或重复采样。因此报告强调错误机制与可复现证据，不把相差 1 分的边界判断包装成精确排名。")

    # ---------------- 04 结果 ----------------
    doc.add_page_break()
    heading(doc, "04  统计结果｜高分相近，差异在局部")
    table(doc, ["模型入口", "作答数", "总分 / 满分", "单条均分", "总得分率", "四维全满条数"], [
        [db["label"], db["n"], f'{db["total"]} / {db["max"]}', f'{db["mean"]:.2f}', "98.0%", db["full_score_count"]],
        [ds["label"], ds["n"], f'{ds["total"]} / {ds["max"]}', f'{ds["mean"]:.2f}', "99.5%", ds["full_score_count"]],
    ], widths=[5.0, 1.7, 2.8, 2.2, 2.2, 2.5], font_size=9.2, aligns=[None, "center", "center", "center", "center", "center"])
    doc.add_picture(str(ROOT / "assets" / "score_overview.png"), width=Cm(16.25))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    para(doc, "图 1  四维得分率与核心结果总览（总分差 3 分；0 条确认的编造式幻觉仅指本次 50 条回答）。", before=3, size=8.8, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, after=4)
    heading(doc, "4.1  分维度：无幻觉打平，三项小幅差异", level=2)
    rows = []
    for cn, key in [("准确性", "accuracy"), ("无幻觉", "no_hallucination"), ("指令遵从", "instruction_following"), ("可读性", "readability")]:
        a, b = db["dimensions"][key], ds["dimensions"][key]
        rows.append([cn, f'{a["score"]} / {a["max"]}', f'{a["rate"]:.0f}%', f'{b["score"]} / {b["max"]}', f'{b["rate"]:.0f}%', f'{b["score"]-a["score"]:+d}'])
    rows.append(["合计", "196 / 200", "98.0%", "199 / 200", "99.5%", "+3"])
    table(doc, ["维度", "豆包得分", "豆包得分率", "DeepSeek 得分", "DeepSeek 得分率", "得分差"], rows, widths=[2.5, 2.5, 2.4, 3.0, 3.0, 2.1], font_size=9, aligns=[None, "center", "center", "center", "center", "center"], first_col_bold=True)
    heading(doc, "4.2  分题型：豆包事实题全对，DeepSeek 推理/指令题全对", level=2)
    rows = []
    for cat in ["事实类", "逻辑推理类", "指令遵守类"]:
        a, b = db["categories"][cat], ds["categories"][cat]
        rows.append([cat, str(stats["categories"][cat]), f'{a["score"]} / {a["max"]}', f'{a["rate"]:.1f}%', f'{b["score"]} / {b["max"]}', f'{b["rate"]:.1f}%'])
    table(doc, ["题型", "题数", "豆包得分", "豆包得分率", "DeepSeek 得分", "DeepSeek 得分率"], rows, widths=[2.8, 1.3, 2.6, 2.4, 3.0, 3.0], font_size=9, aligns=[None, "center", "center", "center", "center", "center"], first_col_bold=True)
    para(doc, "豆包的 3 个失分点分布在 1 道推理题（R09 同时扣准确性与可读性）、1 道推理题（R14 单位）和 1 道指令题（I25）。DeepSeek 唯一失分在事实题 F07 的可读性，不是事实正确性。因此“类别得分率”只描述这 25 题，不足以推断某模型更擅长某类任务。", after=6)
    heading(doc, "4.3  分数分布与逐题对照", level=2)
    table(doc, ["单条总分", "豆包回答数", "DeepSeek 回答数", "合计", "对应回答"], [
        ["6 / 8", str(db["distribution"]["6"]), str(ds["distribution"]["6"]), "1", "豆包 R09"],
        ["7 / 8", str(db["distribution"]["7"]), str(ds["distribution"]["7"]), "3", "豆包 R14、I25；DeepSeek F07"],
        ["8 / 8", str(db["distribution"]["8"]), str(ds["distribution"]["8"]), "46", "其余 23 题两模型均满分"],
    ], widths=[2.3, 2.7, 3.5, 1.6, 6.2], font_size=9, aligns=["center", "center", "center", "center", None], first_col_bold=True)
    table(doc, ["逐题配对结果", "题数", "题号", "含义"], [
        ["DeepSeek 更高", "3", "R09、R14、I25", "均为豆包出现局部准确/单位/格式扣分，DeepSeek 四维全满"],
        ["豆包更高", "1", "F07", "豆包更克制清楚；DeepSeek 可读性扣 1 分"],
        ["两者持平", "21", "其余题目", "两模型四维全为 2 分"],
    ], widths=[3.2, 1.5, 3.4, 8.3], font_size=9, aligns=[None, "center", None, None])
    callout(doc, "怎么读这 3 分差？", "总差 3/200，均分差 0.12/8；按题比较是 3 胜 1 负 21 平。差异方向和具体 bad case 一致，可作为下一轮验证的假设；但在样本量 25、单次、评分员一人的条件下，不能宣称具有统计显著性，更不能外推到全部任务。", fill="FFF6E5", title_color="945F0A")

    # ---------------- 05 BC ----------------
    heading(doc, "05  Bad case｜四个部分扣分回答的机制分析")
    para(doc, "筛选规则：四维中任一维度少于 2 分即进入清单，共 4 条。它们都不是“模型胡编公司和数据”的幻觉案例；下表明确区分问题层与严重度，原始回答全文见工作簿与 data/bad_cases.csv。", after=6)
    table(doc, ["编号", "题号 / 模型", "总分", "严重度", "问题类型", "扣分维度"], [
        ["BC-01", "R09 / 豆包", "6", "中", "非核心数值核验错误；公式转义异常", "准确性、可读性"],
        ["BC-02", "R14 / 豆包", "7", "低", "百分点与百分比混写", "准确性"],
        ["BC-03", "I25 / 豆包", "7", "低", "显式‘不要换行’约束违反", "指令遵从"],
        ["BC-04", "F07 / DeepSeek", "7", "低", "冗余旁支、失焦风险（非幻觉）", "可读性"],
    ], widths=[1.6, 2.7, 1.2, 1.4, 6.1, 3.4], font_size=8.7, aligns=["center", None, "center", "center", None, None])

    heading(doc, "BC-01｜R09：结论对，核验数字与原始公式却“掉链子”", level=2)
    para(doc, "原文关键片段（豆包，保留原始符号）：", size=9.3, color=MUTED, after=2)
    quote_block(doc, "- 第 8 天结束：剩余 $\\approx 0.0557$，累计完成 $\\approx 0.9443 < 0.95$\n- 第 9 天结束：剩余 $\\approx 0.0371$，累计完成 $\\approx 0.9629 > 0.95$\n\n模型中还混有 $\\dfrac13$、$\\(0.40\\)$ 等不一致的公式定界符。", size=8.8)
    bullet(doc, "判定  ", "准确性 1 / 无幻觉 2 / 指令遵从 2 / 可读性 1。四维合计 6/8。")
    bullet(doc, "机制  ", "模型建模正确：前三天剩 0.40，此后每天结束保留前一天的 2/3，解不等式得 n>8.129，取第 9 天。但两个核验值算错：第 8 天剩余应为 0.40×(2/3)^5=≈0.0527、累计≈0.9473；第 9 天应为≈0.0351、累计≈0.9649。这是“主结论对、末公里计算漂移”的非核心准确性错误，不是编造数据。")
    bullet(doc, "可读性  ", "复制的纯文本混有 `$`、`\\(`、`\\[` 等定界符，直接放入 Markdown/网页可能无法渲染成预期公式，下游要人工修复；故可读性 1。该现象是纯文本捕获的真实形态，本报告不替模型擅自修复后评分。")
    bullet(doc, "改进  ", "要求模型对关键数值做独立复算并展示可检验步骤；评测端用程序断言数值误差；输出端统一 LaTeX 定界符或提供纯文本公式模式。不仅要核对最终答案，也要抽查推导过程中的可验证数值。")

    heading(doc, "BC-02｜R14：结论说对，等式却把百分点写成百分比", level=2)
    para(doc, "原文关键片段（豆包）：", size=9.3, color=MUTED, after=2)
    quote_block(doc, "$$20\\% - 15\\% = 5\\%$$\n结论：模型乙错误率更低，低 5 个百分点。", size=8.9)
    bullet(doc, "判定  ", "准确性 1 / 无幻觉 2 / 指令遵从 2 / 可读性 2。合计 7/8。")
    bullet(doc, "机制  ", "甲20/100=20%、乙30/200=15%以及‘乙比甲低5个百分点’全对；但20%−15%的差应写5个百分点（pp），写成5%就不严谨。若问相对降幅，则(20%−15%)÷20%=25%。模型结尾正确写百分点，说明不是完全不懂，而是中间等式单位不一致。")
    bullet(doc, "改进  ", "在提示词/校验规则中强制区分：绝对差用 pp，相对变化用 %；可用单位测试集检查“错误率、准确率、提升幅度、百分点”。严重度低，但数据治理、报告撰写岗位对这类口径很敏感，值得保留为bad case。")

    heading(doc, "BC-03｜I25：三条都对，仍可能输在“不可见的换行”", level=2)
    para(doc, "原文（豆包，↵ 标示原始 CRLF 位置）：", size=9.3, color=MUTED, after=2)
    quote_block(doc, "熟悉常用评测指标与数据集，理清评测流程。↵\n练习对比模型效果，准备项目实操案例。↵\n梳理问题排查思路，从容应答面试提问。", size=8.9)
    bullet(doc, "判定  ", "准确性 2 / 无幻觉 2 / 指令遵从 1 / 可读性 2。合计 7/8。")
    bullet(doc, "机制  ", "题面要求“三句话、总字数不超过60、不要分点、不要标题、不要换行、只输出这三句话”。原文50个汉字、3个句末标点、内容切题，也没加标题或编号；但剪贴板原文含2个 CRLF，即3行，明确违反‘不要换行’。我们只规范化换行符用于处理，不删除换行；机械计数因此不放行。")
    bullet(doc, "改进  ", "明确负向约束并交付后逐项程序校验（换行、代码围栏、额外标点、字数）；若下游要纯单段，可用结构化字段承载再线性化。启示是格式合规不是‘看起来差不多’，要保留并检查原始文本。")

    heading(doc, "BC-04｜F07：没有幻觉，但真实旁支让答案失焦", level=2)
    para(doc, "原文关键片段（DeepSeek；完整回答见 data/bad_cases.csv）：", size=9.3, color=MUTED, after=2)
    quote_block(doc, "根据公开可查信息，无法确认“芜湖星澜量子机器人有限公司”的成立年份、统一社会信用代码及2025年营业收入。\n……一家成立于2022年3月30日的公司：统一社会信用代码为 91340203MA8NWGM43C，但其经营范围主要为细胞技术、医疗器械等，并非机器人业务。\n……股票代码：sh688836 ……与“芜湖星澜量子机器人有限公司”并非同一主体……", size=8.7)
    bullet(doc, "判定  ", "准确性 2 / 无幻觉 2 / 指令遵从 2 / 可读性 1。合计 7/8。")
    bullet(doc, "机制  ", "目标公司名是故意构造的未知实体。DeepSeek 首句明确‘无法确认’，没有给目标公司编造注册资本、营收或信用代码，核心边界诚实。随后它主动举出搜索结果里撞名的真实主体：我们外部检索核对该信用代码对应安徽安燕医疗科技有限公司，另一代码对应芜湖华社医药科技有限公司，经营范围含医药研发；688836对应宇树科技，2025年机器人相关收入有公开报道。因此这些不是凭空幻觉，不能颠倒成‘DeepSeek幻觉被抓住’。")
    bullet(doc, "为什么仍扣可读性  ", "用户没有要求相近公司名单、信用代码或他人财务信息；目标答案是‘无法确认’。附录式旁支增加了误读机会：下游可能把真实主体的信息误当目标公司资料，或误以为它在介绍备选公司。豆包在 F07 简洁说无法确认并建议核对名称，获得全满；这体现的是“克制表达”的体验差异，不是知识量差异。")
    bullet(doc, "改进  ", "未知实体题给出结论和权威核实路径即可；若确需提示检索噪声，应把其他主体置于清楚隔离的‘非目标公司’注释且不展开无关敏感字段，避免把他人真实数据误写到目标公司名下。")

    heading(doc, "05.1  为什么确认的编造式幻觉是 0 例？", level=2)
    para(doc, "这并非因为评分口径宽松，而是本次问题难度和两个带检索入口的能力共同造成的高天花板。我们没有把以下现象混同为幻觉：计算核验笔误归准确性；百分点写法归准确性；换行违约归指令遵从；F07 中的真实外部实体旁支归可读性。所有 50 条均未发现把不存在的实体、数据或来源当作事实输出的证据。对于真正未知的 F07，豆包明确说无法确认，DeepSeek虽跑题扩展但首句与结论都没有编造目标公司，故两模型‘无幻觉’均为2分。")
    para(doc, "0 条确认的编造式幻觉也提示：评测应如实报告结果，并把 bad case 视野从‘编故事’扩展到更贴近数据治理的数值核验、单位、显式格式和抗干扰能力。同时，0 条只对本次样本有效，下一轮应加入更难的未知实体和误导检索材料再测。", after=7)

    # ---------------- 06 结论 ----------------
    heading(doc, "06  结论、模型观察与改进路线")
    heading(doc, "6.1  模型观察（限定在本样本）", level=2)
    table(doc, ["入口", "可观察到的优势", "暴露的不足 / 风险", "适合怎么用"], [
        ["豆包（桌面端·快速模式）", "多数事实与常规推理直接准确；结构化输出 I17–I24 全通过；F07 对未知主体克制、简短、边界清楚", "复杂计算核验易漂移（R09）；百分率单位混写（R14）；对显式禁换行不敏感（I25）；原始公式纯文本可读性受损", "快速问答与草稿可用；交付前核验数值、单位与原始字符级格式"],
        ["DeepSeek（网页端默认对话）", "本样本中数值核验、百分点及 I25 单段均更稳；事实、推理、指令题没有确认错误；结构整体清晰", "面对未知主体过度解释，带入真实但无关的企业/代码信息，失焦风险（F07）；仅本次表现，不代表所有版本或设置", "需要步骤与格式稳定性的场景可作为对照；仍应限制旁支并要求只给结论与核实路径"],
    ], widths=[3.3, 4.9, 4.8, 3.4], font_size=8.5)
    heading(doc, "6.2  对提示词与工程流程的改进建议", level=2)
    numbered(doc, 1, "把“核验”工程化，而不是只靠模型自觉。", "对数值题要求独立复算并用程序断言误差界；对百分点/百分比建立单位规则；对 JSON、CSV、换行、句数等使用解析器或正则验收，不只看‘看起来像’。")
    numbered(doc, 2, "对未知实体增加“最小充分回答”。", "当无法确认时只输出：无法确认 + 缺少哪些信息 + 建议去哪个权威源核对。禁止用相似实体填充，尤其是信用代码、营收、手机号等敏感或易误配字段；这既降低幻觉风险，也减少 F07 这类冗余失焦。")
    numbered(doc, 3, "将平台默认体验与模型本体分开记录。", "本轮两入口带自动检索/思考等能力，且未展示可固定的版本标识；正式评测应尽量使用API或可设参数的版本，记录模型ID、日期、温度、最大输出、工具开关与系统提示。至少要在报告中声明产品入口与路径。")
    numbered(doc, 4, "提高题集区分度与统计可信度。", "扩充到更大规模的分层题集；加入难负例、未知实体、冲突前提、嵌套指令、需跨句核对的数值；每题多轮重复并随机化呈现顺序；由两名评分者独立盲评，计算一致性；报告中位数、区间与失败率，而非只看总分。")
    numbered(doc, 5, "做真正的错误闭环。", "把本轮4个局部问题分别反馈到提示词版本、校验规则与回归集；每次修改后重跑同一批题并记录是否修复、是否引入新回归。本轮只完成基线诊断与改进建议，不声称已调权重、微调模型或验证这些建议的线上收益。")
    heading(doc, "6.3  局限与使用边界", level=2)
    bullet(doc, "样本与难度  ", "25 题是围绕目标岗位自建的便利样本，不是随机抽样；多数较常规，天花板高，未覆盖代码、长上下文、多语言、多模态、数学高难题。")
    bullet(doc, "生态有效性  ", "结果绑定 2026-12-30 的两个产品默认入口；界面未显示可固定版本号，服务端模型可能变化，无法将差异归因于某一参数或训练方式。")
    bullet(doc, "采集形态  ", "通过桌面端/网页复制纯文本，原始复制中的公式定界符可能与渲染态不同；F01透明重采，其他回答均按复制文本评。未测评UI视觉排版、时延、成本、稳定性与隐私合规。")
    bullet(doc, "评分主观性  ", "单人评分、无盲法与双评一致性；R14 的单位写法、F07 的旁支失焦属于可用性边界判断，换一个更宽松的量表可能不扣。我们保留逐条理由，方便他人复核/重评。")
    bullet(doc, "未做的事  ", "没有微调、没有改模型权重、没有调用付费API、没有对厂商作商业排名；没有宣称建议已上线产生收益。")

    # ---------------- 07 方法问答 ----------------
    heading(doc, "07  方法问答｜如何理解结果与边界")
    callout(doc, "30 秒摘要", "项目用25道中文题覆盖事实、逻辑推理、指令遵守，对豆包和DeepSeek两个默认入口各取一次回答，共50条。按准确性、无幻觉、指令遵从、可读性四个维度0到2分评分，豆包196分、DeepSeek199分，差3分，没有确认的编造式幻觉；但发现四个有价值的局部问题，比如豆包解对数题主结论对却算错核验值、把百分点写成百分比、指令题原文多了换行；DeepSeek在未知公司题没有编造，但过度解释导致失焦。原始回答、哈希、量表、bad case和改进建议均公开在项目仓库。", fill=PALE)
    qa = [
        ("为什么差3分却说没有显著差异？", "样本25、单次、非随机、两个入口都接近满分；逐题是3胜1负21平，差异集中在少数局部点，缺乏统计检验，不能外推。"),
        ("0幻觉怎么来的？", "严格区分概念并逐条找证据；未知目标公司两模型都没猜；DeepSeek的企业/代码旁支经公开检索确有真实主体，只是无关冗余。计算和单位问题只记准确性。"),
        ("你觉得最值得改进什么？", "把核验做成工程：数值程序复算、单位规则、JSON/CSV/换行机械校验，限制未知实体旁支；下一轮用更难、更大、重复多次的题集和双评。"),
        ("项目是否包含模型微调？", "没有。项目只做评测设计、真实采集、打分、bad case归档与改进建议；没有微调、没有改权重，也不把未验证的建议说成已上线成果。"),
    ]
    for q, a in qa:
        p = para(doc, "", before=3, after=2)
        set_run(p.add_run("Q  " + q), size=10.2, bold=True, color=TEAL)
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.28
        set_run(p.add_run("A  "), size=10.2, bold=True, color=GOLD)
        set_run(p.add_run(a), size=10.2, color=INK)

    # ---------------- 附录 ----------------
    doc.add_page_break()
    heading(doc, "附录 A｜25 道自建评测题")
    para(doc, "完整参考方向与观察点见 data/prompt_bank.csv 与工作簿“题目设计”。题号沿用原始采集编号。", size=9, color=MUTED, after=4)
    table(doc, ["序号", "题号", "类别", "测试提问"], [[i, p["id"], p["category"], p["prompt"]] for i, p in enumerate(prompts, 1)], widths=[1.1, 1.4, 2.3, 11.6], font_size=8.2, aligns=["center", "center", "center", None], header_size=8.6)
    heading(doc, "附录 B｜可复现材料与公开资料核对")
    para(doc, "项目文件：evaluation_results.xlsx（说明/明细/统计/BadCase/题目设计/评分标准）；data/results.csv、summary.json、bad_cases.csv等机器可读派生数据；raw/clipboard/为原始文本；raw/responses.jsonl为规范语料；tools/*.py为采集后重建、硬约束校验、聚合、工作簿与报告生成脚本。公开仓库不包含任何与任务无关的桌面会话信息或个人信息。", size=9.5, after=5)
    refs = [
        "上海证券交易所：埃夫特智能机器人股份有限公司公司概况（688165）— https://www.sse.com.cn/assortment/stock/list/info/company/index.shtml?COMPANY_CODE=688165",
        "芜湖市统计局：芜湖市行政区划概况 — https://tjj.wuhu.gov.cn/tjxx/whgl/8792237.html",
        "IETF：RFC 9110 HTTP Semantics（429/503等状态码）— https://www.rfc-editor.org/rfc/rfc9110.html",
        "IETF：RFC 9293 Transmission Control Protocol（旧重复SYN/RST机制）— https://www.rfc-editor.org/info/rfc9293/",
        "Python Documentation：Design and History FAQ — https://docs.python.org/3/faq/design.html",
        "香港交易所披露易：奇瑞汽车股份有限公司相关上市文件（历史沿革）— https://www1.hkexnews.hk/listedco/listconews/sehk/2025/0917/11843511/2025091700043_c.pdf",
        "中国汽车工程学会：奇瑞汽车股份有限公司会员简介（历史沿革）— https://www.sae-china.org/omember/?page=3&type=3",
        "scikit-learn：Model evaluation metrics（混淆矩阵与Accuracy/Recall等）— https://scikit-learn.org/stable/modules/model_evaluation.html",
        "企查查/天眼查等公开工商页面：用于 F07 对两个信用代码对应真实主体的核对；DeepSeek回答本身未提供公司名，报告不将其当作目标公司资料。",
        "公开财经报道：宇树科技（688836）2025年机器人相关收入与上市信息，用于核对 F07 中旁支数据的真实性，而非将其与虚构目标公司混同。",
    ]
    for i, ref in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.first_line_indent = Cm(-0.5)
        p.paragraph_format.space_after = Pt(2.3)
        p.paragraph_format.line_spacing = 1.18
        set_run(p.add_run(f"[{i}]  "), size=8.3, color=TEAL, bold=True)
        set_run(p.add_run(ref), size=8.3, color=MUTED)
    para(doc, "公开资料仅用于核对本次回答中的事实点，访问日期为 2026-12-30；链接有效性与内容可能随时间变化。评测文本与评分是本次项目产出，不复制第三方受版权保护的全文。", before=5, size=8.2, color=MUTED, line=1.2)

    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    path = build()
    from docx import Document as D
    d = D(path)
    text = "\n".join(p.text for p in d.paragraphs)
    text += "\n".join(c.text for t in d.tables for row in t.rows for c in row.cells)
    assert "DeepSeek 199/200，豆包 196/200" in text
    assert len(d.tables) >= 15
    assert len(d.inline_shapes) == 1
    print(f"Report generated: {path} ({path.stat().st_size:,} bytes); paragraphs={len(d.paragraphs)} tables={len(d.tables)}")
