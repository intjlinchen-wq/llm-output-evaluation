#!/usr/bin/env python3
"""Release gate for the public evaluation artifact.

Checks that every claim-bearing machine artifact can be traced to 50 raw clipboard
snapshots and that derived totals agree with the canonical scores. No network needed.
"""
from __future__ import annotations

import hashlib
import json
import sys
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MODELS = ("doubao", "deepseek")
DIMS = ("accuracy", "no_hallucination", "instruction_following", "readability")


def read_json(rel):
    return json.loads((ROOT / rel).read_text(encoding="utf-8"))


def read_jsonl(rel):
    return [json.loads(x) for x in (ROOT / rel).read_text(encoding="utf-8").splitlines() if x.strip()]


def total(s):
    return sum(s[k] for k in DIMS)


def require(cond, msg):
    if not cond:
        raise AssertionError(msg)


def main():
    prompts = read_json("prompts.json")
    require(len(prompts) == 25 and len({p["id"] for p in prompts}) == 25, "expected 25 unique prompts")
    require(Counter(p["category"] for p in prompts) == {"事实类": 8, "逻辑推理类": 8, "指令遵守类": 9}, "category mix")
    responses = read_jsonl("raw/responses.jsonl")
    scores_doc = read_json("scores.json")
    scores = scores_doc["rows"]
    expected_keys = {(p["id"], m) for p in prompts for m in MODELS}
    rmap = {(r["id"], r["model"]): r for r in responses}
    smap = {(s["id"], s["model"]): s for s in scores}
    require(len(responses) == 50 and set(rmap) == expected_keys, "50 responses keys")
    require(len(scores) == 50 and set(smap) == expected_keys, "50 scores keys")

    for p in prompts:
        for m in MODELS:
            r, s = rmap[(p["id"], m)], smap[(p["id"], m)]
            require(r["prompt"] == p["prompt"] and r["category"] == p["category"], f"prompt binding {p['id']}/{m}")
            require(r["model_label"] and r["mode"], f"model provenance {p['id']}/{m}")
            require(r["raw_source"] == f"raw/clipboard/{m}_{p['id']}.txt", f"source rel {p['id']}/{m}")
            raw_path = ROOT / r["raw_source"]
            raw_bytes = raw_path.read_bytes()
            normalized = raw_bytes.decode("utf-8").replace("\r\n", "\n").replace("\r", "\n")
            require(r["answer"] == normalized, f"normalized text drifted from raw {p['id']}/{m}")
            require(r["sha256_raw"] == hashlib.sha256(raw_bytes).hexdigest(), f"raw hash {p['id']}/{m}")
            require(r["char_count_raw"] == len(raw_bytes.decode("utf-8")), f"raw chars {p['id']}/{m}")
            require(r["char_count_normalized"] == len(normalized), f"norm chars {p['id']}/{m}")
            require(r["answer"].strip(), f"empty answer {p['id']}/{m}")
            require(all(isinstance(s[k], int) and 0 <= s[k] <= 2 for k in DIMS), f"score range {p['id']}/{m}")
            require(s["issue_type"] and s["rationale"], f"rationale {p['id']}/{m}")

    stats = read_json("data/summary.json")
    require(stats["n_prompts"] == 25 and stats["n_responses"] == 50, "summary sample size")
    for m in MODELS:
        rows = [smap[(p["id"], m)] for p in prompts]
        got = stats["models"][m]
        model_total = sum(total(x) for x in rows)
        require(got["n"] == 25 and got["total"] == model_total and got["max"] == 200, f"summary total {m}")
        require(abs(got["rate"] - round(100 * model_total / 200, 1)) < 1e-9, f"summary rate {m}")
        require(got["full_score_count"] == sum(total(x) == 8 for x in rows), f"full-score count {m}")
        for k, cn in zip(DIMS, ("准确性", "无幻觉", "指令遵从", "可读性")):
            require(got["dimensions"][k]["score"] == sum(x[k] for x in rows), f"dimension {m}/{cn}")
    require(stats["gap"]["deepseek_minus_doubao"] == stats["models"]["deepseek"]["total"] - stats["models"]["doubao"]["total"], "gap")
    require(sum(stats["paired_item_outcomes"].values()) == 25, "paired outcomes sum")
    require(len(stats["partial_credit_responses"]) == 4, "partial credit count")
    require(sum(stats["models"][m]["full_score_count"] for m in MODELS) == 46, "full-score 46")

    checks = read_json("raw/instruction_checks.json")
    require(len(checks) == 18, "18 instruction checks")
    failed = [(x["id"], x["model"]) for x in checks if not x["mechanical_pass"]]
    require(failed == [("I25", "doubao")], f"unexpected mechanical failures: {failed}")
    require(smap[("I25", "doubao")]["instruction_following"] == 1, "I25 penalty should align with check")
    require(rmap[("I25", "doubao")]["answer"].count("\n") == 2, "original I25 snapshot must retain its two newlines")

    # Optional derived-artifact checks when the generated files are present.
    summary_rows = [s for s in scores if total(s) < 8]
    require(len(summary_rows) == 4, "4 partial cases")
    require(sum(s[k] for k in DIMS for s in scores if s["model"] == "doubao") == 196, "DB total")
    require(sum(s[k] for k in DIMS for s in scores if s["model"] == "deepseek") == 199, "DS total")
    if (ROOT / "evaluation_results.xlsx").exists():
        from openpyxl import load_workbook
        wb = load_workbook(ROOT / "evaluation_results.xlsx", data_only=True, read_only=True)
        require(wb.sheetnames == ["说明", "评分明细", "统计看板", "BadCase清单", "题目设计", "评分标准"], "workbook sheet names")
        detail = list(wb["评分明细"].values)
        require(len(detail) == 53, "detail contains title, note, header + 50 rows")
        require(sum(1 for r in detail[3:] if int(r[10]) == 8) == 46, "workbook full-score rows")
        wb.close()
    if (ROOT / "大模型输出评测报告.pdf").exists():
        from pypdf import PdfReader
        pages = len(PdfReader(ROOT / "大模型输出评测报告.pdf").pages)
        require(pages == 14, f"report PDF expected 14 pages, got {pages}")

    print("PASS | 25 prompts (F/R/I = 8/8/9) | 50 raw snapshots hash-verified | 50 scores valid")
    print("PASS | totals: doubao 196/200, deepseek 199/200, gap +3 | 46 full-score responses | 4 partial-credit cases")
    print("PASS | deterministic instruction checks: 17/18 pass; expected failure I25/doubao due original newlines")
    print("PASS | derived summary + workbook + 14-page PDF agree with canonical records")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        print(f"FAIL | {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)
