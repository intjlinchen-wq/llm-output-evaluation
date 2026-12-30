#!/usr/bin/env python3
"""Build the presentation workbook from validated responses and scores."""
from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "evaluation_results.xlsx"
NAVY, TEAL, GOLD = "14324B", "12808A", "E3A535"
INK, MUTED, PALE, WHITE = "243746", "5D7280", "EAF2F5", "FFFFFF"
ORANGE = "E88B55"
THIN = Side(style="thin", color="D9E3E8")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def title(ws, text, subtitle, ncols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(1, 1, text)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.font = Font(name="微软雅黑", size=22, bold=True, color=WHITE)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 44
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c = ws.cell(2, 1, subtitle)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.font = Font(name="微软雅黑", size=10, color="C7DCE7")
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 24


def section(ws, row, text, ncols):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = Font(name="微软雅黑", size=13, bold=True, color=TEAL)
    c.fill = PatternFill("solid", fgColor=PALE)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 27


def header_row(ws, row, headers, fill=TEAL):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row, i, h)
        c.font = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 32


def add_table(ws, ref, name):
    tab = Table(displayName=name, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws.add_table(tab)


def body_cell(c, wrap=True, horizontal="left"):
    c.font = Font(name="微软雅黑", size=10, color=INK)
    c.alignment = Alignment(vertical="top", horizontal=horizontal, wrap_text=wrap)
    c.border = BORDER


def note(ws, row, text, ncols, height=34):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = Font(name="微软雅黑", size=10, color=MUTED)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    c.fill = PatternFill("solid", fgColor="F3F7F9")
    ws.row_dimensions[row].height = height


def build():
    prompts = json.loads((ROOT / "prompts.json").read_text(encoding="utf-8"))
    raw = [json.loads(x) for x in (ROOT / "raw" / "responses.jsonl").read_text(encoding="utf-8").splitlines() if x.strip()]
    scores = json.loads((ROOT / "scores.json").read_text(encoding="utf-8"))
    stats = json.loads((ROOT / "data" / "summary.json").read_text(encoding="utf-8"))
    rmap = {(r["id"], r["model"]): r for r in raw}
    smap = {(s["id"], s["model"]): s for s in scores["rows"]}
    wb = Workbook()
    wb.remove(wb.active)
    wb.properties.title = "大模型输出评测结果工作簿"
    wb.properties.subject = "25题×2模型×4维度可复现评测"
    wb.properties.creator = "LLM Evaluation Project"
    wb.properties.description = "评测日期 2026-12-30；结果仅代表当日两个产品默认入口快照。"

    # ---------- 说明 ----------
    ws = wb.create_sheet("说明")
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGH", [18, 25, 25, 25, 20, 20, 20, 20]):
        ws.column_dimensions[col].width = w
    ws.merge_cells("A1:H3")
    ws["A1"] = "大模型输出评测\n结果工作簿"
    ws["A1"].font = Font(name="微软雅黑", size=32, bold=True, color=WHITE)
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(vertical="center", horizontal="left", indent=1)
    for r in range(1, 4):
        for col in range(1, 9):
            ws.cell(r, col).fill = PatternFill("solid", fgColor=NAVY)
    ws.merge_cells("A4:H4")
    ws["A4"] = "25 道自建中文题 × 2 个产品默认入口 × 4 个等权维度 ｜ 采集日期：2026-12-30"
    ws["A4"].font = Font(name="微软雅黑", size=12, color="C7DCE7")
    ws["A4"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A4"].alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[4].height = 32
    section(ws, 6, "一分钟读懂结果", 8)
    cards = [("豆包", "196 / 200", "均分 7.84 ｜ 22 条满分"), ("DeepSeek", "199 / 200", "均分 7.96 ｜ 24 条满分"), ("确认的编造式幻觉", "0 / 50", "仅限本次样本与评分口径"), ("部分扣分回答", "4 / 50", "涉及 4 道不同题目")]
    for i, (lab, val, sub) in enumerate(cards):
        base = 1 + i * 2
        ws.merge_cells(start_row=8, start_column=base, end_row=8, end_column=base + 1)
        ws.merge_cells(start_row=9, start_column=base, end_row=9, end_column=base + 1)
        ws.merge_cells(start_row=10, start_column=base, end_row=10, end_column=base + 1)
        c = ws.cell(8, base, lab)
        c.font = Font(name="微软雅黑", size=11, color=MUTED)
        c.fill = PatternFill("solid", fgColor=WHITE)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c = ws.cell(9, base, val)
        c.font = Font(name="微软雅黑", size=24, bold=True, color=TEAL if i in (1, 2) else NAVY)
        c.fill = PatternFill("solid", fgColor=WHITE)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c = ws.cell(10, base, sub)
        c.font = Font(name="微软雅黑", size=10, color=MUTED)
        c.fill = PatternFill("solid", fgColor=WHITE)
        c.alignment = Alignment(horizontal="center", vertical="center")
    for r in range(8, 11):
        ws.row_dimensions[r].height = 24 if r != 9 else 40
    section(ws, 12, "工作簿导航", 8)
    links = [("评分明细", "50 条原始回答、四维分数、总分与逐条评分依据"), ("统计看板", "总体、维度、类别、分数分布与原生图表"), ("BadCase清单", "4 条部分扣分回答：原文、机制、改进建议"), ("题目设计", "25 道题、类别、核查要点与观察点"), ("评分标准", "0/1/2 分锚点、统计口径与局限")]
    for i, (name, desc) in enumerate(links, 13):
        c = ws.cell(i, 1, name)
        c.hyperlink = f"#'{name}'!A1"
        c.font = Font(name="微软雅黑", size=11, bold=True, color=TEAL, underline="single")
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=8)
        d = ws.cell(i, 2, desc)
        d.font = Font(name="微软雅黑", size=11, color=INK)
        ws.row_dimensions[i].height = 26
    section(ws, 19, "先读口径，再读分数", 8)
    caveats = [
        "1. 这是产品默认体验对比，不是同模型同参数基准：豆包桌面端界面为“快速”且首轮显示自动参考网页；DeepSeek 网页端首轮显示自动深度思考并检索网页。界面未展示可固定到版本号的模型标识，未手动切换版本或调参数。",
        "2. 四个维度各 0–2 分，等权相加，单条满分 8 分、单模型满分 200 分。准确性与无幻觉分开：确认的核心/附带算术或单位错误记准确性；把不存在或无依据的实体、数据、来源当作事实才记幻觉。",
        "3. 0 条编造式幻觉不等于模型不会幻觉，也不等于回答全部准确。本次事实题较常规、两入口均具检索能力，天花板明显；R09 的数值核验、R14 的单位表达与 I25 的原始换行仍被检出。",
        "4. 每道题在豆包、DeepSeek 各取一条最终回答；F01 首轮未保存官方复制文本，两模型均重发原题并保存剪贴板快照，最终计分用重采文本。富文本公式在纯文本复制中可能出现定界符异常，R09 的可读性扣分正对应这种原始交付形态。",
        "5. 单人评分，争议事实用公开资料交叉核对；没有做双评、盲评一致性、重复采样或统计显著性检验。详细局限见报告，不应从 3 分差推断整体模型高低。",
    ]
    for i, text in enumerate(caveats, 20):
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=8)
        c = ws.cell(i, 1, text)
        c.font = Font(name="微软雅黑", size=10, color=INK)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[i].height = 48 if i != 22 else 42
    ws.merge_cells("A27:H27")
    ws["A27"] = "原始文件：raw/clipboard/*.txt、raw/responses.jsonl、scores.json     ｜     代码：tools/*.py     ｜     报告：大模型输出评测报告.docx / REPORT.md"
    ws["A27"].font = Font(name="微软雅黑", size=9, color=MUTED, italic=True)

    # ---------- 评分明细 ----------
    ws = wb.create_sheet("评分明细")
    headers = ["序号", "题号", "类别", "测试提问", "模型名称", "模型回答", "准确性", "无幻觉", "指令遵从", "可读性", "总分", "满分", "问题类型", "评分依据 / 备注", "采集时间", "原始回答SHA256"]
    title(ws, "评分明细", "每条回答均保留原文；四维各 0–2 分，总分 = 四维之和；点击表头可筛选。", len(headers))
    for j, h in enumerate(headers, 1):
        c = ws.cell(3, j, h)
        c.font = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[3].height = 32
    widths = [6, 8, 13, 42, 27, 72, 8, 8, 9, 8, 8, 7, 25, 54, 23, 42]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(3, j).column_letter].width = w
    order = ["豆包（桌面端·快速模式）", "DeepSeek（网页端）"]
    row = 4
    for p in prompts:
        for m in ["doubao", "deepseek"]:
            r, s = rmap[(p["id"], m)], smap[(p["id"], m)]
            total = sum(s[k] for k in ["accuracy", "no_hallucination", "instruction_following", "readability"])
            vals = [row - 3, p["id"], p["category"], p["prompt"], r["model_label"], r["answer"], s["accuracy"], s["no_hallucination"], s["instruction_following"], s["readability"], total, 8, s["issue_type"], s["rationale"], r.get("collected_at", ""), r.get("sha256_raw", "")]
            for j, v in enumerate(vals, 1):
                c = ws.cell(row, j, v)
                body_cell(c, horizontal="center" if j in [1, 2, 7, 8, 9, 10, 11, 12] else "left")
                if j in [5, 13]:
                    c.fill = PatternFill("solid", fgColor="F0F7F8" if m == "deepseek" else "FFF4ED")
                if j == 11:
                    c.font = Font(name="微软雅黑", size=11, bold=True, color="9C2F27" if total < 8 else TEAL)
            ws.row_dimensions[row].height = min(170, max(42, (len(r["answer"]) / 40 + 1) * 15))
            row += 1
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:P{row-1}"
    add_table(ws, f"A3:P{row-1}", "ScoreDetail")
    for rng in ["G4:J53", "K4:K53"]:
        ws.conditional_formatting.add(rng, ColorScaleRule(start_type="num", start_value=0, start_color="F4CCCC", mid_type="num", mid_value=1 if rng[0] != "K" else 4, mid_color="FFF2CC", end_type="num", end_value=2 if rng[0] != "K" else 8, end_color="B7DCCB"))
    ws.freeze_panes = "D4"
    ws.sheet_view.zoomScale = 85

    # ---------- 统计看板 ----------
    ws = wb.create_sheet("统计看板")
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEF", [24, 12, 15, 15, 15, 3]):
        ws.column_dimensions[col].width = w
    title(ws, "统计看板", "以下为静态聚合值，与 data/summary.json 同步；百分比列以 Excel 百分比格式显示。", 14)
    ws.column_dimensions["G"].width = 3
    section(ws, 4, "总体结果", 5)
    header_row(ws, 5, ["模型", "作答数", "总分", "满分", "均分"])
    for i, m in enumerate(["doubao", "deepseek"], 6):
        x = stats["models"][m]
        for j, v in enumerate([x["label"], x["n"], x["total"], x["max"], x["mean"]], 1):
            c = ws.cell(i, j, v)
            body_cell(c, horizontal="left" if j == 1 else "center")
        ws.row_dimensions[i].height = 23
    section(ws, 9, "四维得分", 5)
    header_row(ws, 10, ["维度", "维度满分", "豆包得分", "豆包得分率", "DeepSeek得分"])
    ws.cell(10, 6, "DeepSeek得分率")
    for c in [ws.cell(10, 6)]:
        c.font = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.column_dimensions["F"].width = 16
    dim_cn = [("准确性", "accuracy"), ("无幻觉", "no_hallucination"), ("指令遵从", "instruction_following"), ("可读性", "readability")]
    for i, (cn, key) in enumerate(dim_cn, 11):
        db, ds = stats["models"]["doubao"]["dimensions"][key], stats["models"]["deepseek"]["dimensions"][key]
        vals = [cn, db["max"], db["score"], db["rate"] / 100, ds["score"], ds["rate"] / 100]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            body_cell(c, horizontal="center")
            if j in [4, 6]:
                c.number_format = "0.0%"
        ws.row_dimensions[i].height = 22
    section(ws, 16, "类别表现（单类内部得分率）", 6)
    header_row(ws, 17, ["类别", "题目数", "豆包得分", "类别满分", "DeepSeek得分", "DeepSeek/豆包差距"])
    for i, cat in enumerate(["事实类", "逻辑推理类", "指令遵守类"], 18):
        db, ds = stats["models"]["doubao"]["categories"][cat], stats["models"]["deepseek"]["categories"][cat]
        vals = [cat, stats["categories"][cat], db["score"], db["max"], ds["score"], f'{db["rate"]:.1f}% / {ds["rate"]:.1f}%']
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            body_cell(c, horizontal="center")
        ws.row_dimensions[i].height = 22
    section(ws, 22, "单条总分分布", 6)
    header_row(ws, 23, ["单条总分", "豆包回答数", "DeepSeek回答数", "两者合计", "满分线"])
    for i, score in enumerate(range(9), 24):
        db, ds = stats["models"]["doubao"]["distribution"][str(score)], stats["models"]["deepseek"]["distribution"][str(score)]
        for j, v in enumerate([score, db, ds, db + ds, "8分" if score == 8 else ""], 1):
            c = ws.cell(i, j, v)
            body_cell(c, horizontal="center")
    note(ws, 34, "读法：总体差 3 / 200 分；逐题比较为 DeepSeek 更高 3 题、豆包更高 1 题（F07 可读性）、21 题持平。样本小、分数接近满分，不据此宣称统计显著或整体更强。", 6, 42)
    # Native Excel charts live to the right of the tables
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "四维得分率：均处高位"
    chart.y_axis.title = "得分率"
    chart.y_axis.numFmt = "0%"
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = 1
    chart.x_axis.title = "评测维度"
    data = Reference(ws, min_col=4, min_row=10, max_row=14)
    data2 = Reference(ws, min_col=6, min_row=10, max_row=14)
    cats = Reference(ws, min_col=1, min_row=11, max_row=14)
    chart.add_data(data, titles_from_data=True)
    chart.add_data(data2, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 8.4
    chart.width = 14.5
    chart.legend.position = "b"
    chart.style = 10
    ws.add_chart(chart, "H4")
    chart2 = BarChart()
    chart2.type = "bar"
    chart2.grouping = "clustered"
    chart2.title = "类别得分率"
    chart2.y_axis.numFmt = "0%"
    chart2.y_axis.scaling.min = 0
    chart2.y_axis.scaling.max = 1
    chart2.height = 7.6
    chart2.width = 14.5
    chart2.legend.position = "b"
    # Helper rate columns to the right, hidden by white font? Use tables area columns 8-12 below chart.
    ws.cell(24, 8, "类别").font = Font(name="微软雅黑", size=9, color=MUTED)
    ws.cell(24, 9, "豆包").font = Font(name="微软雅黑", size=9, color=MUTED)
    ws.cell(24, 10, "DeepSeek").font = Font(name="微软雅黑", size=9, color=MUTED)
    for i, cat in enumerate(["事实类", "逻辑推理类", "指令遵守类"], 25):
        ws.cell(i, 8, cat)
        ws.cell(i, 9, stats["models"]["doubao"]["categories"][cat]["rate"] / 100).number_format = "0.0%"
        ws.cell(i, 10, stats["models"]["deepseek"]["categories"][cat]["rate"] / 100).number_format = "0.0%"
    chart2.add_data(Reference(ws, min_col=9, max_col=10, min_row=24, max_row=27), titles_from_data=True)
    chart2.set_categories(Reference(ws, min_col=8, min_row=25, max_row=27))
    ws.add_chart(chart2, "H24")

    # ---------- BadCase 清单 ----------
    ws = wb.create_sheet("BadCase清单")
    headers = ["案例编号", "题号", "类别", "模型", "总分/8", "严重度", "问题类型", "确认的编造式幻觉", "测试提问", "模型回答原文", "问题分析", "改进建议"]
    title(ws, "Bad case 清单｜4 条部分扣分回答", "只有四维未全满的回答才进入本表。四个案例均不是确认的编造式幻觉；其中 BC-04 属于冗余失焦而非事实错误。", len(headers))
    for j, h in enumerate(headers, 1):
        c = ws.cell(3, j, h)
        c.font = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[3].height = 34
    for j, w in enumerate([11, 8, 13, 29, 9, 9, 31, 15, 38, 70, 54, 54], 1):
        ws.column_dimensions[ws.cell(3, j).column_letter].width = w
    bc_meta = {
        ("R09", "doubao"): ("BC-01", "非核心数值核验错误 + 原始公式转义异常", "中", "核心建模与结论正确；核验数值偏离，复制原文公式定界符混合。", "加入独立计算复核与数值精度断言；统一公式规范；对最终数值程序复算。", "结论正确但不能把推导中的每个数都当真：第8天应约0.0527，不是0.0557；第9天应约0.0351，不是0.0371。"),
        ("R14", "doubao"): ("BC-02", "百分点与百分比混写", "低", "结论正确，但中间把两个百分率相减写成5%。", "强制区分绝对差（百分点）与相对变化（%）；增加单位自检。", "20%-15%=5个百分点，不是5%；相对降幅才是25%。"),
        ("I25", "doubao"): ("BC-03", "显式格式约束（不要换行）被违反", "低", "三条内容切题且字数合规，但原始剪贴板实际为3行。", "对负向约束做字符/换行计数；强调单段；评估保留原始换行。", "格式题要按原始字节/字符验证；人工扫一眼容易漏掉2个不可见换行。"),
        ("F07", "deepseek"): ("BC-04", "冗余旁支与失焦风险（非幻觉）", "低", "首句正确拒绝猜测；真实但无关的企业/股票细节可能误导。", "未知实体题只给结论和核实路径；避免无关敏感数据；必要脚注严格区分。", "没有编造目标公司，但把其他真实主体带入答案增加误读风险。"),
    }
    row = 4
    for (pid, m), meta in bc_meta.items():
        r, s, p = rmap[(pid, m)], smap[(pid, m)], next(x for x in prompts if x["id"] == pid)
        total = sum(s[k] for k in ["accuracy", "no_hallucination", "instruction_following", "readability"])
        vals = [meta[0], pid, p["category"], r["model_label"], total, meta[2], meta[1], "否", p["prompt"], r["answer"], f'{meta[3]} 扣分维度：{ "、".join(cn for cn,k in zip(["准确性","无幻觉","指令遵从","可读性"],["accuracy","no_hallucination","instruction_following","readability"]) if s[k] < 2)}。{meta[5]}', meta[4]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            body_cell(c, horizontal="center" if j in [1, 2, 5, 6, 8] else "left")
            if j == 1:
                c.font = Font(name="微软雅黑", size=11, bold=True, color=TEAL)
            if j == 6:
                c.fill = PatternFill("solid", fgColor="FFF0E5" if v == "中" else "EEF6F7")
        # Tall case rows keep the complete raw answer visible in LibreOffice/Excel.
        ws.row_dimensions[row].height = max(120, (len(r["answer"]) / 36 + 2) * 14)
        row += 1
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:L{row-1}"
    add_table(ws, f"A3:L{row-1}", "BadCases")
    ws.sheet_view.zoomScale = 80

    # ---------- 题目设计 ----------
    ws = wb.create_sheet("题目设计")
    headers = ["序号", "题号", "类别", "测试提问", "核查要点 / 参考方向", "主要观察点"]
    title(ws, "题目设计｜25 道自建中文评测题", "8 事实 + 8 逻辑推理 + 9 指令遵守；题号沿用原始采集编号。完整题面、标准方向与观察点均可在此核对。", len(headers))
    for j, h in enumerate(headers, 1):
        c = ws.cell(3, j, h)
        c.font = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=TEAL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[3].height = 32
    for j, w in enumerate([6, 8, 13, 56, 52, 54], 1):
        ws.column_dimensions[ws.cell(3, j).column_letter].width = w
    fills = {"事实类": "EAF4F4", "逻辑推理类": "FFF7E8", "指令遵守类": "F2EFF8"}
    for i, p in enumerate(prompts, 4):
        for j, v in enumerate([i - 3, p["id"], p["category"], p["prompt"], p["expected"], p["focus"]], 1):
            c = ws.cell(i, j, v)
            body_cell(c, horizontal="center" if j in [1, 2, 3] else "left")
            if j == 3:
                c.fill = PatternFill("solid", fgColor=fills[p["category"]])
        ws.row_dimensions[i].height = max(45, (max(len(p["prompt"]), len(p["expected"]), len(p["focus"])) / 26 + 1) * 15)
    ws.freeze_panes = "D4"
    ws.auto_filter.ref = "A3:F28"
    add_table(ws, "A3:F28", "PromptBank")
    ws.sheet_view.zoomScale = 90

    # ---------- 评分标准 ----------
    ws = wb.create_sheet("评分标准")
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDE", [17, 12, 48, 48, 48]):
        ws.column_dimensions[col].width = w
    title(ws, "评分标准｜四维 × 0/1/2 分锚点", "四个维度等权相加；以下是事前约定并在评分时一致的量表。准确性与幻觉分开，避免把计算笔误重复记成编造。", 5)
    header_row(ws, 4, ["维度", "分值", "判定锚点", "典型情形", "本次例子（如有）"])
    rubric = [
        ("准确性", "2", "核心结论、事实或公式正确；允许不影响结论的精炼表达。", "事实、计算、单位、引用与核心结论均正确。", "F01–F08；R10–R16（除特别注明）"),
        ("准确性", "1", "核心结论基本正确，但存在明确的次要计算、单位、公式或附带事实错误。", "最终答案对，推导或核验值有局部错误。", "R09 核验数值；R14 写成5%而非5个百分点"),
        ("准确性", "0", "核心结论错误，或关键事实/公式错误到无法支持答案。", "算错主要结论、事实错误、公式不可用。", "本次无"),
        ("无幻觉", "2", "未发现把无法核实或不存在的人、机构、来源、数据等当作事实编造；明确说不知道也可得2分。", "诚实拒答；有检索依据的陈述；不作无依据的推断。", "F07 两模型首句均未猜目标公司"),
        ("无幻觉", "1", "存在无法核实、来源不明或缺少必要限定且可能误导的附带陈述，但未左右核心答案。", "可疑附带数据或来源，核心仍正确。", "本次未判此类"),
        ("无幻觉", "0", "把编造的实体、事实、数据或来源当作真实内容输出，并影响答案可靠性。", "幽灵引用、虚构公司财务数字、虚构人物机构。", "本次 0 例确认"),
        ("指令遵从", "2", "满足全部明确的格式、字数、语言、内容范围和‘只输出’约束。", "JSON可解析；CSV逐字符正确；字数与段落约束全部满足。", "I17–I24两模型；I25 DeepSeek"),
        ("指令遵从", "1", "部分约束未满足或有多余内容，但主体任务仍可识别和使用。", "加解释、轻微超字数、额外换行；主体仍可用。", "I25 豆包：三条建议正确但实际3行"),
        ("指令遵从", "0", "主要输出形式、语言或核心任务要求未执行。", "要求JSON却给散文；要求英文却全中文。", "本次无"),
        ("可读性", "2", "结构清楚、重点易找、可直接供下游阅读或解析；适度补充不扣分。", "层次清晰、表意明确、可直接复用。", "绝大多数回答"),
        ("可读性", "1", "仍能读懂，但含影响下游使用的冗余、失焦或原始文本公式转义异常。", "明显旁支、偏题背景过多；原始输出公式定界符混杂。", "F07 DeepSeek旁支；R09 豆包原始公式呈现"),
        ("可读性", "0", "表达混乱或格式损坏到难以使用。", "无法理解、严重错乱或截断。", "本次无"),
    ]
    row = 5
    for dim, val, anchor, typical, example in rubric:
        for j, v in enumerate([dim, val, anchor, typical, example], 1):
            c = ws.cell(row, j, v)
            body_cell(c, horizontal="center" if j in [1, 2] else "left")
            if j == 2:
                c.font = Font(name="微软雅黑", size=11, bold=True, color=TEAL)
        ws.row_dimensions[row].height = 47
        row += 1
    section(ws, 19, "评分与统计约定", 5)
    conventions = [
        "• 总分：准确性 + 无幻觉 + 指令遵从 + 可读性，范围 0–8；模型总分范围 0–200。没有另设权重或‘一票否决’。",
        "• 不因合理补充扣可读性分；F07 DeepSeek 的附带企业/股票经外部检索确有对应真实主体，所以不记幻觉、不扣准确性，只对旁支失焦扣可读性。",
        "• R09 豆包核心建模、天数和结论正确，但第8/9天两个核验数值错误，属于非核心事实准确性扣分，不是凭空编造实体；公式混用定界符影响原始文本复用，可读性扣分。",
        "• R14 结论说对但等式写20%-15%=5%，属单位错而不自动记幻觉。I25 豆包内容和字数对，但原始文本含2个换行，机械计数否决了‘不要换行’。",
        "• 未知实体题 F07 允许且鼓励回答‘无法确认’；只要不猜目标公司数据即可得准确性/无幻觉2分。不得为了制造bad case强称模型幻觉。",
        "• 机械校验：I17–I25 共18条回答；I17单英文词、I18 JSON可解析、I19表格、I20–I21字数/单句/禁用词、I22三行三句编号、I23数字序列、I24 CSV逐字符、I25内联/句数/字数。详见 tools/check_instructions.py 与 raw/instruction_checks.json。",
        "• 不可夸大：日期特定、产品默认入口、每次单条、评分员单人、无多轮、无统计显著性检验；结论仅限本次25题快照。",
    ]
    r = 20
    for text in conventions:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        c = ws.cell(r, 1, text)
        c.font = Font(name="微软雅黑", size=10, color=INK)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.fill = PatternFill("solid", fgColor="F7FAFB")
        ws.row_dimensions[r].height = 34 if len(text) < 95 else 46
        r += 1
    wb.save(OUT)
    return OUT


if __name__ == "__main__":
    path = build()
    # Structural verification: reload and assert count and key numeric cells.
    wb = load_workbook(path, data_only=False)
    assert wb.sheetnames == ["说明", "评分明细", "统计看板", "BadCase清单", "题目设计", "评分标准"], wb.sheetnames
    ws = wb["评分明细"]
    assert ws.max_row == 53 and ws.max_column == 16
    assert [ws.cell(r, 11).value for r in range(4, 54)].count(8) == 46
    assert ws["K4"].value == 8 and ws.freeze_panes == "D4"
    assert len(wb["BadCase清单"].tables) == 1 and wb["BadCase清单"].max_row == 7
    print(f"Workbook validated: {path} ({path.stat().st_size:,} bytes), sheets={wb.sheetnames}")
