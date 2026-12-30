#!/usr/bin/env python3
"""Parse extracted Chaoxing assignment snapshots and wrongbook extra question into sources/chaoxing_homeworks.json."""

from __future__ import annotations

import json
import re
from pathlib import Path

OUT_DIR = Path("/Users/bearhero/.gemini/antigravity/brain/f1817c8a-685c-45dd-9c40-89612f15e52e/browser_sandbox/outputs")
DEST = Path(__file__).resolve().parent.parent / "sources" / "chaoxing_homeworks.json"

UNIT_MAP = [
    ("绪论", 0),
    ("第一章", 1),
    ("第二章", 2),
    ("第三章", 3),
    ("第四章", 4),
    ("第五章", 5),
    ("第六章", 6),
]


def infer_unit(title: str) -> int:
    for kw, uid in UNIT_MAP:
        if kw in title:
            return uid
    raise ValueError(f"Cannot infer unit from assignment title: {title}")


def parse_block(block: str, title: str, unit: int, fallback_num: int) -> dict:
    # Clean non-breaking spaces and excessive whitespace while preserving line structure
    text = block.replace("\xa0", " ").replace("\r\n", "\n").replace("\r", "\n")
    raw_lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.split("\n")]
    lines = [ln for ln in raw_lines if ln]

    # Header: e.g. "1. (单选题)" or "1. (单选题, 10分)" or "5. (多选题)新时代..."
    joined = "\n".join(lines)
    m = re.match(r"^(\d+)\.\s*[\(（](单选题|多选题|判断题|填空题)[^\)）]*[\)）]\s*(.*)$", joined, flags=re.S)
    if not m:
        raise ValueError(f"Unrecognized header in {title}: {joined[:120]}")

    num = int(m.group(1)) if m.group(1) else fallback_num
    type_zh = m.group(2)
    qtype = {"单选题": "single", "多选题": "multi", "判断题": "judge", "填空题": "blank"}[type_zh]
    rest = m.group(3)

    # Split off answer section ("我的答案:" or "正确答案:")
    ans_pos = rest.find("正确答案:")
    if ans_pos == -1:
        ans_pos = rest.find("正确答案：")
    if ans_pos == -1:
        raise ValueError(f"Missing 正确答案 in {title} #{num}: {rest[:200]}")

    my_pos = rest.find("我的答案:")
    if my_pos == -1:
        my_pos = rest.find("我的答案：")

    body_end = my_pos if (my_pos != -1 and my_pos < ans_pos) else ans_pos
    body = rest[:body_end].strip()
    after_ans = rest[ans_pos:].strip()

    # Extract correct answer letters
    am = re.match(r"正确答案[:：]\s*([A-F]+)", after_ans, flags=re.I)
    if not am:
        raise ValueError(f"Cannot parse answer letters in {title} #{num}: {after_ans[:120]}")
    answer = "".join(sorted(set(am.group(1).upper())))

    # Extract optional 答案解析
    tip = ""
    pm = re.search(r"答案解析[:：]\s*(.*)", after_ans, flags=re.S)
    if pm:
        tip_raw = pm.group(1)
        # Remove trailing boilerplate markers
        tip_raw = re.sub(r"\bAI讲解\b.*$", "", tip_raw, flags=re.S)
        tip_raw = re.sub(r"\n\s*\d+\s*分\s*$", "", tip_raw)
        tip = re.sub(r"\n+", "\n", tip_raw).strip()
        if tip in ("暂无解析", "无", ""):
            tip = ""

    # Parse stem and options from body
    # Options start with A. / B. / C. / D. / E. / F. either at line start or separated by whitespace
    opt_pattern = re.compile(r"(?:^|\n)\s*([A-F])\.\s*", flags=re.M)
    matches = list(opt_pattern.finditer(body))
    if len(matches) < 2:
        # Fallback: inline options
        opt_pattern = re.compile(r"(?:^|\s)([A-F])\.\s*")
        matches = list(opt_pattern.finditer(body))
    if len(matches) < 2:
        raise ValueError(f"Too few options in {title} #{num}: {body}")

    stem = re.sub(r"\s+", " ", body[: matches[0].start()]).strip()
    options: list[dict[str, str]] = []
    for i, om in enumerate(matches):
        key = om.group(1).upper()
        val_end = matches[i + 1].start() if i + 1 < len(matches) else len(body)
        val = re.sub(r"\s+", " ", body[om.end() : val_end]).strip()
        # Filter accidental matches if option keys repeat non-sequentially
        options.append({"key": key, "text": val})

    # Validate option keys are unique and cover answer
    opt_keys = {o["key"] for o in options}
    if len(opt_keys) != len(options):
        raise ValueError(f"Duplicate option keys in {title} #{num}: {options}")
    if not all(ch in opt_keys for ch in answer):
        raise ValueError(f"Answer {answer} not in option keys {opt_keys} for {title} #{num}")
    if not stem or not all(o["text"] for o in options):
        raise ValueError(f"Empty stem or option in {title} #{num}")

    return {
        "assignmentTitle": title,
        "unit": unit,
        "num": num,
        "type": qtype,
        "stem": stem,
        "options": options,
        "answer": answer,
        "tip": tip,
    }


def split_step22(text: str) -> list[str]:
    text = text.replace("\xa0", " ").replace("\r\n", "\n").replace("\r", "\n")
    starts = [m.start() for m in re.finditer(r"(?m)^\s*\d+\.\s*[\(（](?:单选题|多选题|判断题|填空题)", text)]
    blocks: list[str] = []
    for i, s in enumerate(starts):
        e = starts[i + 1] if i + 1 < len(starts) else len(text)
        chunk = text[s:e]
        # Strip next section heading if present
        chunk = re.split(r"\n\s*[一二三四]、\s*(?:单选题|多选题|判断题|填空题)", chunk)[0]
        blocks.append(chunk.strip())
    return blocks


def main() -> None:
    assignments: list[dict] = []

    # 1. step_22.json -> 2023版绪论 (10Q)
    d22 = json.loads((OUT_DIR / "step_22.json").read_text(encoding="utf-8"))["value"]
    title22 = "2023版绪论"
    blocks22 = split_step22(d22["text"])
    qs22 = [parse_block(b, title22, 0, i + 1) for i, b in enumerate(blocks22)]
    assignments.append({"title": title22, "unit": 0, "url": d22.get("url", ""), "questions": qs22})

    # 2. step_26/28/30/32/34/36/38.json -> remaining 13 assignments
    for fn in ["step_26.json", "step_28.json", "step_30.json", "step_32.json", "step_34.json", "step_36.json", "step_38.json"]:
        v = json.loads((OUT_DIR / fn).read_text(encoding="utf-8"))["value"]
        if isinstance(v, dict) and "blocks" in v:
            raw_list = [v]
        elif isinstance(v, list):
            raw_list = v
        else:
            raw_list = v["assignments"]

        for a in raw_list:
            title = a["assignmentTitle"].strip()
            url = a.get("url", "")
            # Distinguish duplicate assignment title "2023版第一章第三节" by workId suffix
            wid_m = re.search(r"workId=(\d+)", url)
            label = title
            if title == "2023版第一章第三节" and wid_m:
                label = f"{title}({wid_m.group(1)})"
            unit = infer_unit(title)
            qs = [parse_block(b, label, unit, i + 1) for i, b in enumerate(a["blocks"])]
            assignments.append({"title": label, "unit": unit, "url": url, "questions": qs})

    # 3. Extra historical question from Chaoxing wrongbook (#13, verified from step_59_hud.txt)
    wrongbook_extra = [
        {
            "assignmentTitle": "学习通错题集补充",
            "unit": 6,
            "num": 13,
            "type": "multi",
            "stem": "（）和（）不可分离、不可偏废，国家治理需要二者协同发力。",
            "options": [
                {"key": "A", "text": "法治"},
                {"key": "B", "text": "经济建设"},
                {"key": "C", "text": "德治"},
                {"key": "D", "text": "文化建设"},
            ],
            "answer": "AC",
            "tip": "来源：学习通错题集第13题（历史作答记录）。",
        }
    ]

    total_assign_q = sum(len(a["questions"]) for a in assignments)
    print(f"Extracted {len(assignments)} assignments, {total_assign_q} assignment questions + {len(wrongbook_extra)} wrongbook extra.")
    for a in assignments:
        s = sum(1 for q in a["questions"] if q["type"] == "single")
        m = sum(1 for q in a["questions"] if q["type"] == "multi")
        t_cnt = sum(1 for q in a["questions"] if q["tip"])
        print(f"  [U{a['unit']}] {a['title']}: {len(a['questions'])}Q (单{s}/多{m}, 有解析{t_cnt})")

    payload = {
        "assignments": assignments,
        "wrongbookExtra": wrongbook_extra,
    }
    DEST.parent.mkdir(parents=True, exist_ok=True)
    DEST.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Saved -> {DEST}")


if __name__ == "__main__":
    main()
