#!/usr/bin/env python3
"""Build deduplicated 思想道德与法治 question bank (docx + Chaoxing homeworks + Anki split discussion cards)."""

from __future__ import annotations

import csv
import json
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
SOURCES_DIR = BASE_DIR / "sources"
DATA_DIR = BASE_DIR / "data"
OUT_JSON = DATA_DIR / "questions.json"
OUT_JS = DATA_DIR / "questions.js"

W_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

UNITS = [
    {"id": 0, "short": "绪论", "name": "绪论 · 时代新人", "fullName": "绪论 担当复兴大任 成就时代新人"},
    {"id": 1, "short": "第一章", "name": "第一章 · 人生观", "fullName": "第一章 领悟人生真谛 把握人生方向"},
    {"id": 2, "short": "第二章", "name": "第二章 · 理想信念", "fullName": "第二章 追求远大理想 坚定崇高信念"},
    {"id": 3, "short": "第三章", "name": "第三章 · 中国精神", "fullName": "第三章 继承优良传统 弘扬中国精神"},
    {"id": 4, "short": "第四章", "name": "第四章 · 核心价值观", "fullName": "第四章 明确价值要求 践行价值准则"},
    {"id": 5, "short": "第五章", "name": "第五章 · 道德规范", "fullName": "第五章 遵守道德规范 锤炼道德品格"},
    {"id": 6, "short": "第六章", "name": "第六章 · 法治素养", "fullName": "第六章 学习法治思想 提升法治素养"},
]
UNIT_BY_ID = {u["id"]: u for u in UNITS}

# Visually transcribed from PDF page 65 embedded image (word/media/image1.jpeg) of Chapter 5 multi-choice answers
CH5_MULTI_ANSWERS: dict[int, str] = {
    1: "ABC", 2: "ACD", 3: "ACD", 4: "AC", 5: "ABCD",
    6: "ABCD", 7: "BCD", 8: "ABC", 9: "ACD", 10: "BCD",
    11: "ABD", 12: "ACD", 13: "ABCD", 14: "ABC", 15: "ABCD",
    16: "ABC", 17: "ABC", 18: "BCD", 19: "ABD", 20: "ABC",
    21: "AB", 22: "ABC", 23: "ACD", 24: "ABC", 25: "CD",
    26: "AD", 27: "ABCD", 28: "BCD", 29: "ABCD", 30: "ACD",
}

CH_HEAD_MAP = {
    "绪论": 0,
    "第一章": 1,
    "第二章": 2,
    "第三章": 3,
    "第四章": 4,
    "第五章": 5,
    "第六章": 6,
}


def norm_text(text: str) -> str:
    return re.sub(
        r"[\s\u3000\(\)（）\[\]【】《》\.,，。、；;：:？\?！!“”‘’\"'\-—_·•…]+",
        "",
        str(text or ""),
    ).lower()


def norm_stem_loose(text: str) -> str:
    """Looser stem normalization for conflict checking (also collapses blanks/numbers)."""
    s = str(text or "")
    s = re.sub(r"[（(]\s*[）)]", "", s)
    s = re.sub(r"_+", "", s)
    return norm_text(s)


def read_docx_lines(docx_path: Path) -> list[str]:
    """Read docx body paragraphs, splitting on <w:br/> so bundled stems/options become separate lines."""
    with zipfile.ZipFile(docx_path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
    body = root.find("w:body", W_NS)
    if body is None:
        raise ValueError(f"Missing w:body in {docx_path}")
    lines: list[str] = []
    for p in body.findall("w:p", W_NS):
        buf: list[str] = []
        for elem in p.iter():
            tag = elem.tag.split("}")[-1]
            if tag == "t" and elem.text:
                buf.append(elem.text)
            elif tag == "br":
                s = "".join(buf).replace("\xa0", " ").replace("\u200b", "").strip()
                if s:
                    lines.append(s)
                buf = []
            elif tag == "tab":
                buf.append(" ")
        s = "".join(buf).replace("\xa0", " ").replace("\u200b", "").strip()
        if s:
            lines.append(s)
    return lines


def parse_answer_key_lines(ans_lines: list[str], expected_count: int) -> dict[int, str]:
    """Parse varied docx answer key formats into {num: sorted_letters}."""
    raw = " ".join(ans_lines).replace("\xa0", " ")
    result: dict[int, str] = {}

    # Pattern 1: ranges like "1-5BABCA" or "1-5 ABCAB"
    range_matches = list(re.finditer(r"(\d+)\s*[-－—~～]\s*(\d+)\s*([A-F]+)", raw, flags=re.I))
    if range_matches:
        for rm in range_matches:
            start, end, letters = int(rm.group(1)), int(rm.group(2)), rm.group(3).upper()
            assert len(letters) == end - start + 1, f"Range mismatch {rm.group(0)} in {raw}"
            for offset, ch in enumerate(letters):
                result[start + offset] = ch
        return result

    # Pattern 2: numbered answers like "1.D 2.B" or "2.ABCD" (possibly missing leading "1.")
    # Insert space between letters and immediately following digits (e.g. "ABCD7.ABCD")
    cleaned = re.sub(r"([A-F])(\d+\s*[\.、．])", r"\1 \2", raw, flags=re.I).strip()
    # Handle missing leading "1."
    if re.match(r"^[A-F]+\s+2\s*[\.、．]", cleaned, flags=re.I):
        cleaned = "1." + cleaned
    matches = list(re.finditer(r"(\d+)\s*[\.、．]\s*([A-F]+)", cleaned, flags=re.I))
    for mm in matches:
        num = int(mm.group(1))
        ans = "".join(sorted(set(mm.group(2).upper())))
        result[num] = ans

    if len(result) != expected_count:
        raise ValueError(f"Answer count mismatch: parsed {len(result)} vs expected {expected_count} | raw={raw!r}")
    return result


def parse_options_from_lines(opt_lines: list[str], qtype: str, ctx: str) -> list[dict[str, str]]:
    if ctx == "题库·第五章·多选#29" and len(opt_lines) == 4 and opt_lines[1].strip() == "友爱":
        opt_lines = [opt_lines[0], "B、友爱", opt_lines[2], opt_lines[3]]
    joined = "\n".join(opt_lines).replace("\xa0", " ").strip()
    # Match option labels A./A、/A．/A) either at start, whitespace, or glued after CJK/punctuation
    # Be careful not to split inside words like "A" in English; require delimiter "." / "、" / "．" / ")" / "）"
    pattern = re.compile(r"(?:^|[\s\u3000]|(?<=[^\x00-\x7F])|(?<=[a-zA-Z0-9]))([A-F])\s*[\.、．]\s*")
    # First try strict start-or-space matching
    strict = re.compile(r"(?:^|[\s\u3000])([A-F])\s*[\.、．]\s*")
    matches = list(strict.finditer(" " + joined))
    # Ensure keys start at A and cover sequential letters without duplicates
    def extract(pat: re.Pattern[str], txt: str) -> list[dict[str, str]]:
        ms = list(pat.finditer(txt))
        opts: list[dict[str, str]] = []
        seen_keys: set[str] = set()
        valid_ms = []
        for m in ms:
            k = m.group(1).upper()
            if k in seen_keys:
                continue
            # Prefer sequential order: A -> B -> C -> D -> E -> F
            if not valid_ms and k != "A":
                continue
            if valid_ms and ord(k) != ord(valid_ms[-1].group(1).upper()) + 1:
                continue
            valid_ms.append(m)
            seen_keys.add(k)
        for i, m in enumerate(valid_ms):
            end = valid_ms[i + 1].start() if i + 1 < len(valid_ms) else len(txt)
            val = re.sub(r"\s+", " ", txt[m.end() : end]).strip()
            opts.append({"key": m.group(1).upper(), "text": val})
        return opts

    opts = extract(strict, " " + joined)
    if len(opts) < 3:
        # Try glued matching (e.g. "C. 学思并重D. 积善成德")
        opts2 = extract(pattern, " " + joined)
        if len(opts2) > len(opts):
            opts = opts2

    # Special case: some options glued without delimiter right before next label? Check each option text
    # e.g. if an option contains " B." or "C." or "D." without space, re-run with glued pattern
    if any(re.search(r"[^\s][B-F][\.、．]", o["text"]) for o in opts):
        opts2 = extract(pattern, " " + joined)
        if len(opts2) >= len(opts):
            opts = opts2

    assert len(opts) >= 2, f"Too few options in {ctx}: {joined!r}"
    assert all(o["text"] for o in opts), f"Empty option text in {ctx}: {opts!r}"
    return opts


def parse_docx_bank(docx_path: Path) -> tuple[list[dict], list[dict]]:
    """Return (objective_questions, short_answer_questions)."""
    lines = read_docx_lines(docx_path)
    objectives: list[dict] = []
    shorts: list[dict] = []

    # Split lines into chapter slices
    chap_starts: list[tuple[int, int]] = []
    for i, ln in enumerate(lines):
        if ln in CH_HEAD_MAP:
            # Avoid duplicate heading if "第一章" followed by "第一章 领悟人生真谛..."
            chap_starts.append((i, CH_HEAD_MAP[ln]))

    assert [uid for _, uid in chap_starts] == [0, 1, 2, 3, 4, 5, 6], f"Unexpected chapters: {chap_starts}"

    for idx_c, (start_i, unit_id) in enumerate(chap_starts):
        end_i = chap_starts[idx_c + 1][0] if idx_c + 1 < len(chap_starts) else len(lines)
        clines = lines[start_i + 1 : end_i]
        u = UNIT_BY_ID[unit_id]

        # Locate section markers inside this chapter
        sec_single = sec_multi = sec_short = None
        for i, ln in enumerate(clines):
            norm_ln = re.sub(r"\s+", "", ln)
            if norm_ln in ("（一）单选题", "单选题", "(一)单选题"):
                sec_single = i
            elif norm_ln in ("（二）多选题", "多选题", "(二)多选题"):
                sec_multi = i
            elif norm_ln in ("二、简答题", "简答题", "（三）简答题"):
                sec_short = i

        assert sec_single is not None and sec_multi is not None, f"Missing choice sections in unit {unit_id}"

        def parse_choice_section(sec_lines: list[str], qtype: str, manual_ans: dict[int, str] | None = None) -> list[dict]:
            # Split at "参考答案"
            ans_idx = None
            for i, ln in enumerate(sec_lines):
                if ln == "参考答案":
                    ans_idx = i
                    break
            if manual_ans is not None:
                q_lines = sec_lines[:ans_idx] if ans_idx is not None else sec_lines
                ans_lines = []
            else:
                assert ans_idx is not None, f"Missing 参考答案 in U{unit_id} {qtype}"
                q_lines = sec_lines[:ans_idx]
                ans_lines = sec_lines[ans_idx + 1 :]

            # Parse questions (handle numbered starts 1..N strictly sequentially)
            items: list[dict] = []
            cur: dict | None = None
            expected_num = 1
            for ln in q_lines:
                # Match question start: "1." / "1、" / "1．" or rarely "1 "
                m = re.match(r"^(\d+)\s*[\.、．]\s*(.+)$", ln)
                if m and int(m.group(1)) == expected_num:
                    cur = {"num": expected_num, "stem_lines": [m.group(2).strip()], "opt_lines": [], "in_opts": False}
                    items.append(cur)
                    expected_num += 1
                    # Check if stem line itself already contains inline "A." options
                    if re.search(r"(?:^|[\s\u3000])A\s*[\.、．]", cur["stem_lines"][0]):
                        parts = re.split(r"(?=(?:^|[\s\u3000])A\s*[\.、．])", cur["stem_lines"][0], maxsplit=1)
                        if len(parts) == 2:
                            cur["stem_lines"] = [parts[0].strip()]
                            cur["opt_lines"].append(parts[1].strip())
                            cur["in_opts"] = True
                    continue
                if cur is None:
                    # Handle unnumbered Q1? Check if it starts with text before A.
                    if expected_num == 1 and not re.match(r"^A\s*[\.、．]", ln):
                        cur = {"num": 1, "stem_lines": [ln], "opt_lines": [], "in_opts": False}
                        items.append(cur)
                        expected_num = 2
                    continue
                if re.match(r"^[A-F]\s*[\.、．]", ln):
                    cur["in_opts"] = True
                    cur["opt_lines"].append(ln)
                elif cur["in_opts"]:
                    cur["opt_lines"].append(ln)
                else:
                    # Check inline "A." in continuation stem line
                    if re.search(r"(?:^|[\s\u3000])A\s*[\.、．]", ln):
                        parts = re.split(r"(?=(?:^|[\s\u3000])A\s*[\.、．])", ln, maxsplit=1)
                        cur["stem_lines"].append(parts[0].strip())
                        cur["opt_lines"].append(parts[1].strip())
                        cur["in_opts"] = True
                    else:
                        cur["stem_lines"].append(ln)

            ans_map = manual_ans if manual_ans is not None else parse_answer_key_lines(ans_lines, len(items))
            assert len(items) == len(ans_map), f"U{unit_id} {qtype}: {len(items)} items vs {len(ans_map)} answers"

            parsed: list[dict] = []
            for it in items:
                ctx = f"题库·{u['short']}·{'单选' if qtype=='single' else '多选'}#{it['num']}"
                stem = re.sub(r"\s+", " ", " ".join(s for s in it["stem_lines"] if s)).strip()
                options = parse_options_from_lines(it["opt_lines"], qtype, ctx)
                answer = ans_map[it["num"]]
                opt_keys = {o["key"] for o in options}
                assert all(ch in opt_keys for ch in answer), f"Bad answer {answer} for {ctx} keys={opt_keys} opts={options}"
                assert stem, f"Empty stem in {ctx}"
                parsed.append({
                    "rawId": f"docx-u{unit_id}-{qtype}-{it['num']}",
                    "sourceKind": "docx",
                    "sourceSet": unit_id,
                    "sourceNum": it["num"],
                    "sourceLabel": f"练习题库·{u['short']}#{it['num']}",
                    "unit": unit_id,
                    "unitName": u["name"],
                    "unitFullName": u["fullName"],
                    "type": qtype,
                    "stem": stem,
                    "options": options,
                    "answer": answer,
                    "tip": "",
                })
            return parsed

        single_qs = parse_choice_section(clines[sec_single + 1 : sec_multi], "single")
        multi_end = sec_short if sec_short is not None else len(clines)
        manual_ch5 = CH5_MULTI_ANSWERS if unit_id == 5 else None
        multi_qs = parse_choice_section(clines[sec_multi + 1 : multi_end], "multi", manual_ans=manual_ch5)
        objectives.extend(single_qs)
        objectives.extend(multi_qs)

        # Parse short-answer questions if present
        if sec_short is not None:
            s_lines = clines[sec_short + 1 :]
            s_items: list[dict] = []
            cur_s: dict | None = None
            exp_s = 1
            for ln in s_lines:
                m = re.match(r"^(\d+)\s*[\.、．]\s*(.+)$", ln)
                if m and int(m.group(1)) == exp_s:
                    cur_s = {"num": exp_s, "stem": m.group(2).strip(), "ans_lines": []}
                    s_items.append(cur_s)
                    exp_s += 1
                elif exp_s == 1 and cur_s is None and ("？" in ln or "?" in ln or ln.endswith("。")):
                    # Ch2 Q1 missing "1." prefix
                    cur_s = {"num": 1, "stem": ln.strip(), "ans_lines": []}
                    s_items.append(cur_s)
                    exp_s = 2
                elif cur_s is not None:
                    cur_s["ans_lines"].append(ln.strip())

            for it in s_items:
                ans_text = "\n".join(it["ans_lines"]).strip()
                # Clean duplicated colons like "答：："
                ans_text = re.sub(r"^答[:：]\s*[:：]\s*", "答：", ans_text)
                assert it["stem"] and ans_text, f"Empty short question U{unit_id}#{it['num']}"
                shorts.append({
                    "rawId": f"docx-u{unit_id}-short-{it['num']}",
                    "sourceKind": "docx",
                    "sourceSet": unit_id,
                    "sourceNum": it["num"],
                    "sourceLabel": f"练习题库·{u['short']}·简答#{it['num']}",
                    "unit": unit_id,
                    "unitName": u["name"],
                    "unitFullName": u["fullName"],
                    "type": "short",
                    "stem": it["stem"],
                    "options": [],
                    "answer": ans_text,
                    "answerLines": [ln for ln in ans_text.split("\n") if ln.strip()],
                    "tip": "",
                })

        print(f"  [DOCX U{unit_id} {u['short']}] 单选{len(single_qs)} / 多选{len(multi_qs)} / 简答{sum(1 for s in shorts if s['unit']==unit_id)}")

    return objectives, shorts


def parse_chaoxing_bank(json_path: Path) -> list[dict]:
    data = json.loads(json_path.read_text(encoding="utf-8"))
    items: list[dict] = []
    seq = 0
    for a in data["assignments"]:
        title = a["title"]
        for q in a["questions"]:
            seq += 1
            u = UNIT_BY_ID[q["unit"]]
            # Friendly short source label
            short_title = title.replace("2023版", "").strip()
            items.append({
                "rawId": f"cx-{seq}",
                "sourceKind": "chaoxing",
                "sourceSet": q["unit"],
                "sourceNum": q["num"],
                "sourceLabel": f"学习通·{short_title}#{q['num']}",
                "unit": q["unit"],
                "unitName": u["name"],
                "unitFullName": u["fullName"],
                "type": q["type"],
                "stem": q["stem"],
                "options": q["options"],
                "answer": q["answer"],
                "tip": q.get("tip", ""),
            })
    for q in data.get("wrongbookExtra", []):
        seq += 1
        u = UNIT_BY_ID[q["unit"]]
        items.append({
            "rawId": f"cx-wb-{q['num']}",
            "sourceKind": "chaoxing",
            "sourceSet": q["unit"],
            "sourceNum": q["num"],
            "sourceLabel": f"学习通错题集#{q['num']}",
            "unit": q["unit"],
            "unitName": u["name"],
            "unitFullName": u["fullName"],
            "type": q["type"],
            "stem": q["stem"],
            "options": q["options"],
            "answer": q["answer"],
            "tip": q.get("tip", ""),
        })
    return items


def parse_anki_discussions(cards_tsv: Path, orig_tsv: Path) -> list[dict]:
    # Load original 37 sub-questions
    orig_map: dict[str, dict] = {}
    with orig_tsv.open("r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f, delimiter="\t"):
            sub_id = row["小问"].strip()
            q_num = int(sub_id.split(".")[0])
            orig_map[sub_id] = {
                "subId": sub_id,
                "qNum": q_num,
                "qLabel": f"第{q_num:02d}题",
                "chapter": row["章节"].strip(),
                "chapterIndex": int(row["章内序号"].strip()),
                "keyword": row["题目关键词"].strip(),
                "topic": row["小问主题"].strip(),
                "prompt": row["原题"].strip(),
            }

    discuss_items: list[dict] = []
    with cards_tsv.open("r", encoding="utf-8-sig", newline="") as f:
        for idx, row in enumerate(csv.DictReader(f, delimiter="\t"), start=1):
            map_id = row["导图定位"].strip()
            unit_id = int(map_id.split(".")[0])
            u = UNIT_BY_ID[unit_id]
            sub_ids = [s.strip() for s in row["小问"].split() if s.strip()]
            discussions = [orig_map[sid] for sid in sub_ids if sid in orig_map]
            assert len(discussions) == len(sub_ids), f"Missing sub-question for card {map_id}: {sub_ids}"

            kind = row["类型"].strip()
            assert kind in ("是什么", "为什么", "怎么做"), f"Unexpected card kind: {kind}"
            heading = row["导图标题"].strip()
            stem = row["提问"].strip()
            raw_excerpt = row["荧光原文"].replace("\r\n", "\n").replace("\r", "\n").strip()
            answer_lines = [ln.strip() for ln in raw_excerpt.split("\n") if ln.strip()]
            page = row["页码"].strip()

            q_labels = sorted({d["qLabel"] for d in discussions})
            keywords = []
            for d in discussions:
                if d["keyword"] not in keywords:
                    keywords.append(d["keyword"])

            discuss_items.append({
                "rawId": f"anki-{map_id}",
                "sourceKind": "anki",
                "sourceSet": unit_id,
                "sourceNum": idx,
                "sourceLabel": f"Anki分卡·{map_id}",
                "unit": unit_id,
                "unitName": u["name"],
                "unitFullName": u["fullName"],
                "type": "discuss",
                "mapId": map_id,
                "kind": kind,
                "heading": heading,
                "stem": stem,
                "options": [],
                "answerLines": answer_lines,
                "answer": "\n".join(answer_lines),
                "page": page,
                "subIds": sub_ids,
                "qLabels": q_labels,
                "keywords": keywords,
                "discussions": discussions,
                "tip": f"{page}｜关联讨论：{'、'.join(q_labels)}",
            })

    assert len(discuss_items) == 158, f"Expected 158 Anki discussion cards, got {len(discuss_items)}"
    return discuss_items


def make_fp(q: dict) -> tuple:
    ns = norm_stem_loose(q["stem"])
    ans_texts = frozenset(norm_text(o["text"]) for o in q["options"] if o["key"] in q["answer"])
    return (q["type"], ns, ans_texts)


def make_strict_fp(q: dict) -> tuple:
    ns = norm_text(q["stem"])
    opt_texts = frozenset(norm_text(o["text"]) for o in q["options"])
    ans_texts = frozenset(norm_text(o["text"]) for o in q["options"] if o["key"] in q["answer"])
    return (q["type"], ns, opt_texts, ans_texts)


def deduplicate_objectives(raw_objs: list[dict]) -> tuple[list[dict], dict[str, dict], list[dict], list[dict]]:
    # Deduplicate with strict fingerprint first, then loose (same type + normalized stem + same answer texts)
    # Also detect conflicts: same (type, norm_stem_loose) but different answer texts
    seen_strict: dict[tuple, dict] = {}
    seen_loose: dict[tuple, dict] = {}
    unique_list: list[dict] = []
    merged_records: list[dict] = []

    for q in raw_objs:
        sfp = make_strict_fp(q)
        lfp = make_fp(q)
        canon = seen_strict.get(sfp) or seen_loose.get(lfp)
        if canon is None:
            canon = {
                **q,
                "mergedSources": [],
                "mergedRawIds": [],
                "sourceKinds": [q["sourceKind"]],
            }
            seen_strict[sfp] = canon
            seen_loose[lfp] = canon
            unique_list.append(canon)
        else:
            # Merge tip (especially Chaoxing textbook page analyses!)
            if q["tip"] and q["tip"] not in canon["tip"]:
                canon["tip"] = (canon["tip"] + "\n" if canon["tip"] else "") + q["tip"]
            if q["sourceKind"] not in canon["sourceKinds"]:
                canon["sourceKinds"].append(q["sourceKind"])
            canon["mergedSources"].append(q["sourceLabel"])
            canon["mergedRawIds"].append(q["rawId"])
            merged_records.append({"dup": q, "canon": canon})

    # Detect same-stem answer conflicts
    by_stem: dict[tuple[str, str], list[dict]] = {}
    for q in unique_list:
        k = (q["type"], norm_stem_loose(q["stem"]))
        by_stem.setdefault(k, []).append(q)

    conflicts: list[dict] = []
    for k, group in by_stem.items():
        if len(group) > 1:
            # Verify whether options overlap significantly before flagging
            summary = []
            for item in group:
                ans_txts = [o["text"] for o in item["options"] if o["key"] in item["answer"]]
                summary.append({
                    "source": item["sourceLabel"],
                    "answer": item["answer"],
                    "answerTexts": ans_txts,
                    "stem": item["stem"],
                })
            conflicts.append({"type": k[0], "stem": group[0]["stem"], "items": summary})
            note = "【注意】题库与学习通存在同题干不同答案版本，请结合教材核对。"
            for item in group:
                if note not in item["tip"]:
                    item["tip"] = (item["tip"] + "\n" if item["tip"] else "") + note

    # Sort: single -> multi, within type by unit -> sourceKind (docx first) -> sourceNum
    kind_order = {"docx": 0, "chaoxing": 1}
    type_order = {"single": 0, "multi": 1}
    unique_list.sort(key=lambda x: (type_order[x["type"]], x["unit"], kind_order[x["sourceKind"]], x["sourceNum"]))

    canon_by_raw_id: dict[str, dict] = {}
    final_objs: list[dict] = []
    counters = {"single": 0, "multi": 0}
    for q in unique_list:
        t = q["type"]
        counters[t] += 1
        qid = f"{t}-{counters[t]}"
        clean = {
            "id": qid,
            "type": t,
            "num": counters[t],
            "unit": q["unit"],
            "unitName": q["unitName"],
            "unitFullName": q["unitFullName"],
            "sourceKind": q["sourceKind"],
            "sourceKinds": q["sourceKinds"],
            "sourceSet": q["sourceSet"],
            "sourceNum": q["sourceNum"],
            "sourceLabel": q["sourceLabel"],
            "stem": q["stem"],
            "options": q["options"],
            "answer": q["answer"],
            "tip": q["tip"],
            "mergedSources": q["mergedSources"],
            "mergedIds": list(q["mergedRawIds"]),
        }
        canon_by_raw_id[q["rawId"]] = clean
        final_objs.append(clean)

    duplicate_map: dict[str, dict] = {}
    dup_summary: list[dict] = []
    for rec in merged_records:
        dup = rec["dup"]
        canon = canon_by_raw_id[rec["canon"]["rawId"]]
        canon_opt_by_text = {norm_text(o["text"]): o["key"] for o in canon["options"]}
        key_map = {o["key"]: canon_opt_by_text.get(norm_text(o["text"])) for o in dup["options"]}
        duplicate_map[dup["rawId"]] = {
            "target": canon["id"],
            "dupLabel": dup["sourceLabel"],
            "keyMap": key_map,
        }
        dup_summary.append({
            "duplicate": dup["sourceLabel"],
            "keptAs": canon["id"],
            "keptSource": canon["sourceLabel"],
            "type": dup["type"],
            "stem": dup["stem"][:80],
        })

    return final_objs, duplicate_map, dup_summary, conflicts


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    print("Parsing docx bank...")
    docx_objs, docx_shorts = parse_docx_bank(SOURCES_DIR / "思想道德与法治练习题库.docx")
    print(f"DOCX total: {len(docx_objs)} objective + {len(docx_shorts)} short")

    print("Parsing Chaoxing homeworks...")
    cx_objs = parse_chaoxing_bank(SOURCES_DIR / "chaoxing_homeworks.json")
    print(f"Chaoxing total: {len(cx_objs)} objective")

    print("Parsing Anki split discussion cards...")
    anki_discuss = parse_anki_discussions(SOURCES_DIR / "卡片.tsv", SOURCES_DIR / "原题.tsv")
    kind_counts = {k: sum(1 for d in anki_discuss if d["kind"] == k) for k in ("是什么", "为什么", "怎么做")}
    print(f"Anki total: {len(anki_discuss)} discuss cards ({kind_counts})")

    raw_objs = docx_objs + cx_objs
    dedup_objs, duplicate_map, dup_summary, conflicts = deduplicate_objectives(raw_objs)

    # Number discuss and short items
    all_questions: list[dict] = []
    idx = 0
    for q in dedup_objs:
        idx += 1
        all_questions.append({"index": idx, **q})

    for i, d in enumerate(anki_discuss, start=1):
        idx += 1
        clean_d = {k: v for k, v in d.items() if k != "rawId"}
        all_questions.append({
            "id": f"discuss-{i}",
            "index": idx,
            "num": i,
            "mergedSources": [],
            "mergedIds": [],
            "sourceKinds": ["anki"],
            **clean_d,
        })

    for i, s in enumerate(docx_shorts, start=1):
        idx += 1
        clean_s = {k: v for k, v in s.items() if k != "rawId"}
        all_questions.append({
            "id": f"short-{i}",
            "index": idx,
            "num": i,
            "mergedSources": [],
            "mergedIds": [],
            "sourceKinds": ["docx"],
            **clean_s,
        })

    # Strong integrity assertions
    single_count = sum(1 for q in all_questions if q["type"] == "single")
    multi_count = sum(1 for q in all_questions if q["type"] == "multi")
    discuss_count = sum(1 for q in all_questions if q["type"] == "discuss")
    short_count = sum(1 for q in all_questions if q["type"] == "short")
    for q in all_questions:
        assert q["stem"].strip(), f"Empty stem: {q['id']}"
        assert q["answer"].strip(), f"Empty answer: {q['id']}"
        if q["type"] in ("single", "multi"):
            assert len(q["options"]) >= 2, f"Bad options: {q['id']}"
            okeys = {o["key"] for o in q["options"]}
            assert all(ch in okeys for ch in q["answer"]), f"Bad answer: {q['id']}"
    assert discuss_count == 158

    units_meta = []
    for u in UNITS:
        uid = u["id"]
        u_qs = [q for q in all_questions if q["unit"] == uid]
        raw_u = sum(1 for q in raw_objs if q["unit"] == uid)
        dedup_u_obj = sum(1 for q in dedup_objs if q["unit"] == uid)
        units_meta.append({
            "id": uid,
            "short": u["short"],
            "name": u["name"],
            "fullName": u["fullName"],
            "rawObjCount": raw_u,
            "dedupObjCount": dedup_u_obj,
            "mergedCount": raw_u - dedup_u_obj,
            "singleCount": sum(1 for q in u_qs if q["type"] == "single"),
            "multiCount": sum(1 for q in u_qs if q["type"] == "multi"),
            "discussCount": sum(1 for q in u_qs if q["type"] == "discuss"),
            "shortCount": sum(1 for q in u_qs if q["type"] == "short"),
            "totalCount": len(u_qs),
        })

    meta = {
        "title": "思想道德与法治综合题库（已去重·含学习通与Anki讨论分卡）",
        "total": len(all_questions),
        "objectiveCount": single_count + multi_count,
        "rawTotal": len(raw_objs) + len(anki_discuss) + len(docx_shorts),
        "rawObjectiveTotal": len(raw_objs),
        "docxObjectiveCount": len(docx_objs),
        "chaoxingObjectiveCount": len(cx_objs),
        "mergedCount": len(duplicate_map),
        "singleCount": single_count,
        "multiCount": multi_count,
        "discussCount": discuss_count,
        "shortCount": short_count,
        "discussKindCounts": kind_counts,
        "conflictCount": len(conflicts),
        "units": units_meta,
        "duplicates": dup_summary,
        "conflicts": conflicts,
    }

    payload = {"meta": meta, "questions": all_questions, "duplicateMap": duplicate_map}
    OUT_JSON.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    js_lines = [
        "// Auto-generated by scripts/build_bank.py — do not edit manually.",
        f"window.BANK_META = {json.dumps(meta, ensure_ascii=False, indent=2)};",
        f"window.QUESTION_BANK = {json.dumps(all_questions, ensure_ascii=False, indent=2)};",
        f"window.DUPLICATE_MAP = {json.dumps(duplicate_map, ensure_ascii=False, indent=2)};",
        "",
    ]
    OUT_JS.write_text("\n".join(js_lines), encoding="utf-8")

    print("\n=== BUILD SUMMARY ===")
    print(f"Total items: {len(all_questions)} (客观题 {single_count + multi_count} = 单选 {single_count} + 多选 {multi_count}; 讨论分卡 {discuss_count}; 简答 {short_count})")
    print(f"Objective dedup: {len(raw_objs)} raw (题库 {len(docx_objs)} + 学习通 {len(cx_objs)}) -> {len(dedup_objs)} unique (合并重复 {len(duplicate_map)} 题)")
    print(f"Same-stem answer conflicts: {len(conflicts)}")
    for c in conflicts:
        print(f"  CONFLICT [{c['type']}] {c['stem'][:50]}")
        for it in c["items"]:
            print(f"    - {it['source']}: {it['answer']} {it['answerTexts']}")
    print("Per unit:")
    for um in units_meta:
        print(f"  U{um['id']} {um['short']}: 单{um['singleCount']} 多{um['multiCount']} 讨{um['discussCount']} 简{um['shortCount']} (合并{um['mergedCount']})")


if __name__ == "__main__":
    main()
