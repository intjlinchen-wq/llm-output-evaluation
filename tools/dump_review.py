#!/usr/bin/env python3
"""Render a human-review copy of the canonical responses; never changes answers."""
import json
from pathlib import Path

raw = Path(__file__).resolve().parents[1] / "raw"
rows = [json.loads(line) for line in (raw / "responses.jsonl").read_text(encoding="utf-8").splitlines()]
out = []
for r in rows:
    out += [
        "=" * 24 + f" {r['id']} / {r['model']} / {r['category']} " + "=" * 24,
        "题目：" + r["prompt"],
        "标准：" + r["expected"],
        "观察点：" + r["focus"],
        "回答：",
        r["answer"],
        "",
    ]
(raw / "review_dump.txt").write_text("\n".join(out), encoding="utf-8")
print(raw / "review_dump.txt")
