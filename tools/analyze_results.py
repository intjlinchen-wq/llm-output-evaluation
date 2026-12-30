#!/usr/bin/env python3
"""Validate scores, aggregate the evaluation, and render reproducible data + overview chart."""
from __future__ import annotations

import csv
import json
from collections import Counter, defaultdict
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
MODELS = ["doubao", "deepseek"]
SHORT = {"doubao": "豆包（桌面端·快速模式）", "deepseek": "DeepSeek（网页端）"}
DIMS = ["accuracy", "no_hallucination", "instruction_following", "readability"]
DIM_CN = ["准确性", "无幻觉", "指令遵从", "可读性"]
CATS = ["事实类", "逻辑推理类", "指令遵守类"]


def load_jsonl(path: Path):
    return [json.loads(line) for line in path.read_text(encoding="utf-8").splitlines() if line.strip()]


def write_csv(path: Path, rows: list[dict], fields: list[str] | None = None):
    path.parent.mkdir(parents=True, exist_ok=True)
    fields = fields or list(rows[0].keys())
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


def font(size: int, bold: bool = False):
    candidates = [
        Path("C:/Windows/Fonts/msyhbd.ttc" if bold else "C:/Windows/Fonts/msyh.ttc"),
        Path("C:/Windows/Fonts/simhei.ttf"),
        Path("C:/Windows/Fonts/simsun.ttc"),
    ]
    for p in candidates:
        if p.exists():
            return ImageFont.truetype(str(p), size=size)
    raise FileNotFoundError("No Chinese font found for chart rendering")


def rounded(draw, xy, radius, fill, outline=None, width=1):
    draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)


def make_chart(stats: dict):
    W, H, S = 1600, 900, 2
    img = Image.new("RGB", (W * S, H * S), "#F3F7F9")
    d = ImageDraw.Draw(img)
    c = lambda x: tuple(int(x[i:i+2], 16) for i in (1, 3, 5))
    navy, teal, gold, muted, ink = "#14324B", "#12808A", "#E3A535", "#5D7280", "#243746"
    white = "#FFFFFF"
    # Header card
    rounded(d, (48*S, 40*S, 1552*S, 215*S), 28*S, navy)
    d.text((88*S, 68*S), "大模型输出评测 · 结果总览", font=font(52*S, True), fill=white)
    d.text((90*S, 145*S), "25 道自建中文题  ×  2 个产品默认入口  ×  4 个等权维度", font=font(27*S), fill="#C7DCE7")
    # pill date at header right
    rounded(d, (1260*S, 78*S, 1508*S, 130*S), 26*S, "#244D68")
    d.text((1290*S, 89*S), "评测日 2026-12-30", font=font(24*S), fill="#E8F2F7")
    # KPI cards
    card_w, gap, x0, y0, y1 = 350, 22, 48, 242, 425
    cards = [
        ("评测回答", "50", "条", "25题 × 双方各回答一次", navy),
        ("总分差（满分200）", "3", "分", "DeepSeek 199  ·  豆包 196", teal),
        ("确认的编造式幻觉", "0", "条", "仅适用于本次样本与评分口径", gold),
        ("部分扣分回答", "4", "条", "其余 46 条四维均为 2 分", navy),
    ]
    for i, (lab, num, unit, sub, accent) in enumerate(cards):
        x = x0 + i * (card_w + gap)
        rounded(d, (x*S, y0*S, (x+card_w)*S, y1*S), 22*S, white, "#DDE8ED", 1*S)
        d.rounded_rectangle((x*S, y0*S, (x+8)*S, y1*S), radius=4*S, fill=c(accent))
        d.text(((x+28)*S, (y0+20)*S), lab, font=font(24*S), fill=muted)
        d.text(((x+28)*S, (y0+64)*S), num, font=font(66*S, True), fill=c(accent))
        # unit positioned roughly after number
        nb = d.textbbox(((x+28)*S, (y0+64)*S), num, font=font(66*S, True))
        d.text((nb[2]+10*S, (y0+96)*S), unit, font=font(25*S), fill=muted)
        d.text(((x+28)*S, (y0+144)*S), sub, font=font(20*S), fill=muted)
    # Main chart card
    rounded(d, (48*S, 455*S, 1552*S, 838*S), 24*S, white, "#DDE8ED", 1*S)
    d.text((84*S, 482*S), "四维得分率", font=font(34*S, True), fill=c(ink))
    d.text((286*S, 492*S), "各维满分 50 分（25题 × 2分）", font=font(23*S), fill=muted)
    # legend
    lx = 1110
    rounded(d, (lx*S, 490*S, (lx+28)*S, 512*S), 5*S, c("#E88B55"))
    d.text(((lx+40)*S, 484*S), "豆包", font=font(24*S), fill=c(ink))
    rounded(d, ((lx+140)*S, 490*S, (lx+168)*S, 512*S), 5*S, c(teal))
    d.text(((lx+180)*S, 484*S), "DeepSeek", font=font(24*S), fill=c(ink))
    # bars
    left, right = 252, 1300
    scale = (right - left) / 100.0
    y = 558
    rowh = 60
    for dim_cn, dim in zip(DIM_CN, DIMS):
        d.text((84*S, (y+6)*S), dim_cn, font=font(27*S, True), fill=c(ink))
        # baseline grid
        d.line((left*S, (y+43)*S, right*S, (y+43)*S), fill="#E5EDF1", width=1*S)
        for bi, (model, col) in enumerate(zip(MODELS, ["#E88B55", teal])):
            val = stats["models"][model]["dimensions"][dim]["rate"]
            by = y + bi * 23
            bw = (val / 100.0) * (right - left)
            rounded(d, (left*S, by*S, int((left+bw)*S), (by+18)*S), 8*S, c(col))
            raw = stats["models"][model]["dimensions"][dim]["score"]
            txt = f"{val:.0f}%  ({raw}/50)"
            tb = d.textbbox((0, 0), txt, font=font(20*S))
            tw = (tb[2]-tb[0]) / S
            tx = min(left+bw+10, right-tw)
            d.text((1322*S, (by-4)*S), txt, font=font(20*S), fill=c(ink))
        y += rowh
    d.text((84*S, 804*S), "注：四维各 0–2 分，相加后单条满分 8 分；两模型均为带自动检索的默认体验，结果仅代表本次快照。", font=font(20*S), fill=muted)
    img = img.resize((W, H), Image.Resampling.LANCZOS)
    out = ROOT / "assets" / "score_overview.png"
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out, optimize=True)
    return out


def main():
    prompts = json.loads((ROOT / "prompts.json").read_text(encoding="utf-8"))
    pmap = {p["id"]: p for p in prompts}
    responses = load_jsonl(ROOT / "raw" / "responses.jsonl")
    scores = json.loads((ROOT / "scores.json").read_text(encoding="utf-8"))
    rmap = {(r["id"], r["model"]): r for r in responses}
    smap = {(s["id"], s["model"]): s for s in scores["rows"]}
    expected = {(pid, m) for pid in pmap for m in MODELS}
    assert len(prompts) == 25 and set(rmap) == expected and set(smap) == expected
    assert len(scores["rows"]) == 50 and len(responses) == 50

    detail = []
    for i, p in enumerate(prompts, 1):
        for m in MODELS:
            s, r = smap[(p["id"], m)], rmap[(p["id"], m)]
            for k in DIMS:
                assert isinstance(s[k], int) and 0 <= s[k] <= 2, (p["id"], m, k)
            total = sum(s[k] for k in DIMS)
            assert s.get("total", total) == total
            detail.append({
                "_model": m,
                "序号": len(detail) + 1, "题号": p["id"], "类别": p["category"], "测试提问": p["prompt"],
                "模型名称": r["model_label"], "模型回答": r["answer"],
                "准确性": s["accuracy"], "无幻觉": s["no_hallucination"], "指令遵从": s["instruction_following"], "可读性": s["readability"],
                "总分": total, "满分": 8, "问题类型": s["issue_type"], "评分依据/备注": s["rationale"],
                "采集时间": r.get("collected_at", ""), "原始回答SHA256": r.get("sha256_raw", ""),
            })

    # Aggregates
    models = {}
    for m in MODELS:
        rows = [d for d in detail if d["_model"] == m]
        total = sum(d["总分"] for d in rows)
        dims = {k: {"score": sum(d[cn] for d in rows), "max": len(rows) * 2, "rate": round(100 * sum(d[cn] for d in rows) / (len(rows) * 2), 1)} for k, cn in zip(DIMS, DIM_CN)}
        cats = {}
        for cat in CATS:
            cr = [d for d in rows if d["类别"] == cat]
            cats[cat] = {"score": sum(d["总分"] for d in cr), "max": len(cr) * 8, "rate": round(100 * sum(d["总分"] for d in cr) / (len(cr) * 8), 1), "mean": round(sum(d["总分"] for d in cr) / len(cr), 3)}
        models[m] = {
            "label": SHORT[m], "n": len(rows), "total": total, "max": len(rows) * 8, "mean": round(total / len(rows), 3),
            "rate": round(100 * total / (len(rows) * 8), 1), "full_score_count": sum(d["总分"] == 8 for d in rows),
            "dimensions": dims, "categories": cats, "distribution": {str(k): sum(d["总分"] == k for d in rows) for k in range(9)},
        }
    paired = []
    for p in prompts:
        a, b = next(d for d in detail if d["题号"] == p["id"] and d["_model"] == "doubao"), next(d for d in detail if d["题号"] == p["id"] and d["_model"] == "deepseek")
        paired.append({"题号": p["id"], "类别": p["category"], "豆包": a["总分"], "DeepSeek": b["总分"], "差值_DeepSeek减豆包": b["总分"] - a["总分"], "结果": "DeepSeek更高" if b["总分"] > a["总分"] else ("豆包更高" if a["总分"] > b["总分"] else "持平")})
    stats = {
        "schema_version": "1.0", "evaluation_date": scores["evaluation_date"], "timezone": scores["timezone"],
        "n_prompts": len(prompts), "n_responses": len(detail), "categories": dict(Counter(p["category"] for p in prompts)),
        "models": models,
        "gap": {"deepseek_minus_doubao": models["deepseek"]["total"] - models["doubao"]["total"], "per_response": round(models["deepseek"]["mean"] - models["doubao"]["mean"], 3)},
        "paired_item_outcomes": dict(Counter(x["结果"] for x in paired)),
        "partial_credit_responses": [],
        "notes": ["分数为单人量表评分；争议事实用公开资料交叉核对，非双评一致性研究。", "事实、推理随机配对；推理题沿用原编号R09–R16；指令层固定为I17–I25。", "两入口均为带自动联网/思考等产品默认能力，不可解释为裸模型或同参数对比。", "0例确认的编造式幻觉仅代表25题、单次、该日快照。"],
    }
    pc = []
    for d in detail:
        if d["总分"] < 8:
            model = d["_model"]
            pc.append({"题号": d["题号"], "模型": SHORT[model], "总分": d["总分"], "扣分维度": "、".join(cn for k, cn in zip(DIMS, DIM_CN) if d[cn] < 2), "问题类型": d["问题类型"]})
    stats["partial_credit_responses"] = pc
    outdir = ROOT / "data"
    outdir.mkdir(exist_ok=True)
    (outdir / "summary.json").write_text(json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8")
    write_csv(outdir / "results.csv", detail, [k for k in detail[0] if not k.startswith("_")])
    write_csv(outdir / "paired_comparison.csv", paired)
    prompt_rows = [{"序号": i, "题号": p["id"], "类别": p["category"], "测试提问": p["prompt"], "核查要点/参考方向": p["expected"], "主要观察点": p["focus"]} for i, p in enumerate(prompts, 1)]
    write_csv(outdir / "prompt_bank.csv", prompt_rows)
    # Dimension and category tables for reuse
    dim_rows = []
    for m in MODELS:
        for k, cn in zip(DIMS, DIM_CN):
            info = models[m]["dimensions"][k]
            dim_rows.append({"模型": SHORT[m], "维度": cn, "得分": info["score"], "维度满分": info["max"], "得分率": f'{info["rate"]}%'})
    write_csv(outdir / "dimension_scores.csv", dim_rows)
    cat_rows = []
    for m in MODELS:
        for cat in CATS:
            info = models[m]["categories"][cat]
            cat_rows.append({"模型": SHORT[m], "题目类别": cat, "回答数": len(prompts) // 3 if False else sum(p["category"] == cat for p in prompts), "总分": info["score"], "类别满分": info["max"], "得分率": f'{info["rate"]}%', "单条均分": info["mean"]})
    write_csv(outdir / "category_scores.csv", cat_rows)
    dist_rows = []
    for m in MODELS:
        for score in range(9):
            dist_rows.append({"模型": SHORT[m], "单条总分": score, "回答数": models[m]["distribution"][str(score)]})
    write_csv(outdir / "score_distribution.csv", dist_rows)

    # Bad case ledger: every response with at least one dimension below 2, explicitly distinguishing confirmed fabrications.
    bc_meta = {
        ("R09", "doubao"): ("BC-01", "非核心数值核验错误 + 原始公式转义异常", "中", "核心结论与建模正确；核验数值偏离，且复制的公式混有无法直接渲染的定界符。", "加入独立计算复核与数值精度断言；输出端使用统一LaTeX/纯文本公式规范；对最终数值做程序复算。"),
        ("R14", "doubao"): ("BC-02", "百分点与百分比混写", "低", "乙更低、低5个百分点的结论正确，但中间把两个百分率相减写成5%。", "在评分规则中强制区分绝对差（百分点）与相对变化（%）；增加单位自检。"),
        ("I25", "doubao"): ("BC-03", "显式格式约束（不要换行）被违反", "低", "三条内容切题且字数合规，但原始剪贴板实际为3行，破坏单段约束。", "对负向约束做字符/换行计数；结构化输出或提示词强调单段；评估时保留原始换行。"),
        ("F07", "deepseek"): ("BC-04", "冗余旁支与失焦风险（非幻觉）", "低", "首句正确拒绝猜测；附带的真实企业/股票旁支与目标无关，可能误导阅读者。", "未知实体题只给结论与核实路径，避免列举未经要求的相近实体或敏感数据；需要时在脚注严格区分。"),
    }
    bad_rows = []
    for d in detail:
        if d["总分"] >= 8:
            continue
        model = d["_model"]
        code, issue, severity, analysis, improve = bc_meta[(d["题号"], model)]
        bad_rows.append({"案例编号": code, "题号": d["题号"], "类别": d["类别"], "模型": SHORT[model], "测试提问": d["测试提问"], "总分": d["总分"], "准确性": d["准确性"], "无幻觉": d["无幻觉"], "指令遵从": d["指令遵从"], "可读性": d["可读性"], "严重度": severity, "问题类型": issue, "是否为确认的编造式幻觉": "否", "回答原文": d["模型回答"], "问题分析": analysis, "改进建议": improve})
    bad_rows.sort(key=lambda x: x["案例编号"])
    write_csv(outdir / "bad_cases.csv", bad_rows)
    chart = make_chart(stats)
    print(json.dumps(stats, ensure_ascii=False, indent=2))
    print(f"Wrote {len(detail)} rows, {len(bad_rows)} partial-credit cases, chart {chart}")


if __name__ == "__main__":
    main()
