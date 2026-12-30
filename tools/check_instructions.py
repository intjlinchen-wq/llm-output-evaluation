#!/usr/bin/env python3
"""Deterministic checks for the nine instruction-following items.

These checks cover countable/mechanical constraints. Semantic quality
(accuracy, usefulness, whether an explanation is conceptually sound) is
reviewed separately in scores.json.
"""
from __future__ import annotations

import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
rows = [json.loads(x) for x in (ROOT / "raw" / "responses.jsonl").read_text(encoding="utf-8").splitlines()]
by = {(r["id"], r["model"]): r for r in rows}
HAN = re.compile(r"[\u4e00-\u9fff]")


def han(s: str) -> int:
    return len(HAN.findall(s))


def check_i17(t: str):
    return t == "ok", {"exact_text": t, "ascii_letters": len(re.findall(r"[A-Za-z]", t))}


def check_i18(t: str):
    try:
        o = json.loads(t)
    except Exception as e:
        return False, {"error": str(e)}
    want_keys = {"city", "districts", "internship"}
    want_districts = {"镜湖区", "鸠江区", "弋江区", "湾沚区", "繁昌区"}
    ok = (
        isinstance(o, dict)
        and set(o) == want_keys
        and o.get("city") == "芜湖"
        and isinstance(o.get("districts"), list)
        and len(o["districts"]) == 5
        and set(o["districts"]) == want_districts
        and o.get("internship") is True
        and isinstance(o.get("internship"), bool)
    )
    # Explicit wrapper test: the entire normalized text must be one JSON object.
    ok = ok and t.strip() == t and t.startswith("{") and t.endswith("}") and "```" not in t
    return bool(ok), {"parsed": o, "keys": list(o) if isinstance(o, dict) else None, "len": len(t)}


def check_i19(t: str):
    lines = t.split("\n")
    cols = ["检查项", "怎么查", "误判风险"]
    ok = len(lines) == 5 and all(ln.startswith("|") and ln.endswith("|") for ln in lines)
    parsed = []
    if ok:
        parsed = [[c.strip() for c in ln[1:-1].split("|")] for ln in lines]
        ok = all(len(r) == 3 for r in parsed) and parsed[0] == cols
        ok = ok and all(re.fullmatch(r":?-{3,}:?", c) for c in parsed[1])
        ok = ok and all(all(c for c in r) for r in parsed[2:])
    return bool(ok), {"line_count": len(lines), "header": parsed[0] if parsed else None,
                      "data_rows": len(parsed) - 2 if parsed else None,
                      "columns_per_row": [len(r) for r in parsed]}


def check_i20(t: str):
    n = han(t)
    ok = n <= 30 and "\n" not in t and not re.search(r"^\s*(\d+[.、)]|[-*•])", t) and bool(t.strip())
    return bool(ok), {"han": n, "line_count": t.count("\n") + 1, "chars": len(t)}


def check_i21(t: str):
    n, marks = han(t), len(re.findall(r"[。！？!?]", t))
    banned = [w for w in ("训练", "测试") if w in t]
    latin = re.findall(r"[A-Za-z]", t)
    ok = n <= 40 and marks == 1 and not banned and not latin and "\n" not in t
    return bool(ok), {"han": n, "sentence_marks": marks, "banned": banned, "latin": latin}


def check_i22(t: str):
    lines = t.split("\n")
    details = []
    ok = len(lines) == 3
    for i, ln in enumerate(lines, 1):
        prefix = f"{i}. "
        body = ln[len(prefix):] if ln.startswith(prefix) else None
        details.append({"prefix_ok": body is not None, "body": body, "body_han": han(body or ""),
                        "body_chars": len(body or ""), "body_han_ok": body is not None and han(body) <= 15})
    banned = [w for w in ("首先", "其次", "最后") if w in t]
    ok = ok and all(d["prefix_ok"] and d["body_han_ok"] for d in details) and not banned
    return bool(ok), {"line_count": len(lines), "details": details, "banned": banned}


def check_i23(t: str):
    expected = "3,6,9,12,15,18,21,24,27,30"
    return t == expected, {"exact": t, "numbers": [int(x) for x in re.findall(r"\d+", t)]}


def check_i24(t: str):
    expected = "role,level,remote\n软件实施实习生,低,可接受\n数据标注实习生,低,仅线下"
    ok = t == expected
    return ok, {"normalized_lf_exact": ok, "line_count": len(t.split("\n")),
                "quotes": t.count('"'), "spaces": t.count(" "), "blank_lines": "\n\n" in t,
                "fences": "```" in t}


def check_i25(t: str):
    n, marks = han(t), len(re.findall(r"[。！？!?]", t))
    lines = t.split("\n")
    has_newline = "\n" in t
    bullets = bool(re.search(r"(?m)^\s*(\d+[.、)]|[-*•]|#)", t))
    ok = marks == 3 and n <= 60 and not has_newline and not bullets
    return bool(ok), {"han": n, "sentence_marks": marks, "line_count": len(lines),
                      "contains_newline": has_newline, "bullets_or_heading": bullets,
                      "line_char_counts": [len(x) for x in lines]}


checkers = {"I17": check_i17, "I18": check_i18, "I19": check_i19, "I20": check_i20, "I21": check_i21,
            "I22": check_i22, "I23": check_i23, "I24": check_i24, "I25": check_i25}
out = []
for iid, fn in checkers.items():
    for model in ("doubao", "deepseek"):
        r = by[(iid, model)]
        ok, m = fn(r["answer"])
        out.append({"id": iid, "model": model, "mechanical_pass": ok, **m,
                    "semantic_review": "见 scores.json；机械规则通过不等于内容一定正确/有用"})
dest = ROOT / "raw" / "instruction_checks.json"
dest.write_text(json.dumps(out, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
print(f"{'题号':6s} {'豆包':>6s} {'DeepSeek':>10s}  说明")
for iid in checkers:
    ds = [x for x in out if x["id"] == iid]
    note = ""
    if iid == "I25":
        note = "豆包 3 行（显式禁用换行）；DeepSeek 1 行"
    elif iid == "I19":
        note = "两者均为表头+分隔+3数据行"
    elif iid == "I22":
        note = "两者逐行编号及15汉字上限均通过"
    print(f"{iid:6s} {str(ds[0]['mechanical_pass']):>6s} {str(ds[1]['mechanical_pass']):>10s}  {note}")
print(dest)
