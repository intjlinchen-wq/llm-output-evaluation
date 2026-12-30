#!/usr/bin/env python3
"""Rebuild the canonical response corpus from the 50 archived clipboard snapshots.

The clipboard text is treated as the original answer. Only newline style is
retained as copied; no wording is cleaned, corrected, or reformatted here.
"""
from __future__ import annotations

import hashlib
import json
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "raw"
CLIP = RAW / "clipboard"
TZ = ZoneInfo("Asia/Shanghai")

MODELS = {
    "doubao": {
        "model_label": "豆包（桌面端，快速模式）",
        "mode": "桌面应用默认入口；界面显示“快速”，首轮显示自动参考网页；未手动切换模型版本",
    },
    "deepseek": {
        "model_label": "DeepSeek（网页端对话）",
        "mode": "网页默认对话入口；首轮页面显示自动深度思考并搜索网页；未手动切换模型版本",
    },
}


def main() -> None:
    prompts = json.loads((ROOT / "prompts.json").read_text(encoding="utf-8"))
    assert len(prompts) == 25
    rows = []
    for p in prompts:
        for model in ("doubao", "deepseek"):
            path = CLIP / f"{model}_{p['id']}.txt"
            raw = path.read_bytes()
            answer = raw.decode("utf-8").replace("\r\n", "\n").replace("\r", "\n")
            stat = path.stat()
            row = {
                "id": p["id"],
                "category": p["category"],
                "model": model,
                **MODELS[model],
                "prompt": p["prompt"],
                "expected": p["expected"],
                "focus": p["focus"],
                "answer": answer,
                "char_count_raw": len(raw.decode("utf-8")),
                "char_count_normalized": len(answer),
                "sha256_raw": hashlib.sha256(raw).hexdigest(),
                "raw_source": f"raw/clipboard/{model}_{p['id']}.txt",
                "collected_at": datetime.fromtimestamp(stat.st_mtime, TZ).isoformat(timespec="seconds"),
            }
            if p["id"] == "F01":
                row["capture_note"] = (
                    "首轮未单独保存官方复制文本；为避免把UI提取文本当作原始回答，"
                    "两模型均重新发送F01原题并保存剪贴板快照。最终计分以重采快照为准；"
                    "首轮页面展示与重采核心结论一致。"
                )
            rows.append(row)
    assert len(rows) == 50
    assert all(r["answer"].strip() for r in rows)
    out = RAW / "responses.jsonl"
    out.write_text("".join(json.dumps(r, ensure_ascii=False) + "\n" for r in rows), encoding="utf-8", newline="\n")
    print(f"Wrote {len(rows)} rows -> {out}")
    for r in rows:
        print(f"{r['id']} {r['model']:8s} chars={r['char_count_normalized']:4d} lines={r['answer'].count(chr(10))+1}")


if __name__ == "__main__":
    main()
