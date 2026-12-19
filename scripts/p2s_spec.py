#!/usr/bin/env python3
"""p2s_spec.py - constraints, storyline drafting and slide-spec validation.

The slide spec (``slide_spec.json``) is the single source of truth for the
deck: every slide is a claim, its bullets, an optional figure/table pin, and
an evidence list whose quotes are verified against the extracted paper text.
This module drafts a defensible spec deterministically from the paper's own
sections/captions; an agent (or a human) may edit the JSON and rebuild.
"""
from __future__ import annotations

import re
from collections import OrderedDict

# --------------------------------------------------------------------------
# Small text utilities
# --------------------------------------------------------------------------
_ABBREV = {"fig", "figs", "eq", "eqs", "al", "e.g", "i.e", "vs", "ca", "approx", "no", "dr", "mr", "ms",
           "prof", "st", "cf", "resp", "etc"}


def clean_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def split_sentences(text: str) -> list[str]:
    """Split English/Chinese prose into sentences, tolerating abbreviations."""
    t = clean_ws(text)
    if not t:
        return []
    out, buf, i, n = [], [], 0, len(t)
    while i < n:
        ch = t[i]
        buf.append(ch)
        if ch in ".!?。！？":
            # consume closing quotes/brackets
            j = i + 1
            while j < n and t[j] in "\"')]”’）":
                buf.append(t[j])
                j += 1
            # candidate boundary if followed by whitespace + uppercase/digit/CJK
            k = j
            while k < n and t[k] == " ":
                k += 1
            nxt = t[k] if k < n else ""
            boundary = False
            if ch in "。！？":
                boundary = True
            elif j >= n or t[j] == " ":
                if nxt and (nxt.isupper() or nxt.isdigit() or ord(nxt) > 0x2E80 or nxt in "(["):
                    boundary = True
                if ch == ".":
                    word = "".join(buf[:-1]).split()[-1].lower() if "".join(buf[:-1]).split() else ""
                    word = re.sub(r"[^a-z.]", "", word)
                    if word in _ABBREV or (len(word) == 1 and word.isalpha()):
                        boundary = False
            if boundary:
                s = clean_ws("".join(buf))
                if s:
                    out.append(s)
                buf = []
                i = j
                continue
            i = j
            continue
        i += 1
    tail = clean_ws("".join(buf))
    if tail:
        out.append(tail)
    return out


def _drop_parens(text: str) -> str:
    out = re.sub(r"\s*\([^()]{0,80}\)", "", text)
    return clean_ws(re.sub(r"\s+([,.;:])", r"\1", out))


def shorten(text: str, max_len: int = 110) -> str:
    """Shorten a sentence into a slide phrase, cutting at clause boundaries."""
    t = clean_ws(text)
    if len(t) <= max_len:
        return t.rstrip(".")
    if "(" in t and ")" in t and len(_drop_parens(t)) <= max_len:
        cand = _drop_parens(t).rstrip(".")
        if len(cand) >= 25:
            return cand
    # candidate cut points at clause separators
    best = None
    for m in re.finditer(r"(;|:\s|,\s(?:and|but|which|whereas|while|although|because)\s|,\s)", t):
        cut = t[:m.start()].strip()
        if 30 <= len(cut) <= max_len:
            best = cut
    if best:
        return best.rstrip(".,;:") + " \u2026"
    cut = t[: max_len - 1]
    if " " in cut:
        cut = cut.rsplit(" ", 1)[0]
    _stop = {"the", "a", "an", "of", "in", "on", "to", "and", "or", "is", "are", "was", "were", "at",
             "by", "for", "with", "that", "as", "from", "its", "their", "this", "these", "be", "been",
             "can", "may", "but", "not", "than", "which", "into", "over", "under", "per"}
    words = cut.split()
    while len(words) > 4 and words[-1].lower().strip(".,;:()") in _stop:
        words.pop()
    cut = " ".join(words)
    return cut.rstrip(".,;:(") + " \u2026"


_CLAIM_PREFIX_RE = re.compile(
    r"^(?:(?:Our|The|This|These)\s+[A-Za-z0-9\-\s]{0,45}?(?:shows?|demonstrates?|indicates?|suggests?|reveals?|finds?|found|show|suggest|indicate|demonstrate)\s+that\s+"
    r"|(?:We|Here we)\s+(?:therefore\s+)?(?:hypothesi[sz]ed|hypothesi[sz]e|propose[ds]?|aim(?:ed)?|set out to)\s+(?:that\s+)?)",
    re.I)


def strip_claim_prefix(text: str) -> str:
    t = clean_ws(text)
    t = _CLAIM_PREFIX_RE.sub("", t)
    t = re.sub(r"^\(?[ivx]+\)\s+", "", t, flags=re.I)  # drop "(i) " enumerations
    return t


# --------------------------------------------------------------------------
# Title hygiene (claim headlines, not cut-off sentences)
# --------------------------------------------------------------------------
_TITLE_MAX_LEN = 95
_TITLE_TRAIL = "\u2026.\u3002\uff0e!\uff01?\uff1f;\uff1b,\uff0c\u3001:\uff1a \t-\u2013\u2014("
_LEAD_CONNECTIVE_EN_RE = re.compile(
    r"^(?:(?:However|Moreover|Furthermore|In addition|Additionally|By contrast|In contrast|On the other hand|"
    r"Therefore|Thus|Hence|Consequently|Nevertheless|Nonetheless|Meanwhile|Overall|Notably|Importantly|"
    r"Surprisingly|Interestingly|Specifically|Indeed|Finally|Also|Yet|Still|Instead|Conversely|Similarly|"
    r"Accordingly|First|Second|Third|Next|Then)\s*[,;:]\s+|"
    r"^(?:However|Moreover|Furthermore|Therefore|Thus|Hence|Consequently|Nevertheless|Nonetheless|Overall|"
    r"Notably|Importantly|Surprisingly|Interestingly|Specifically|Instead|Conversely|Accordingly)\s+)", re.I)
_LEAD_CONNECTIVE_ZH_RE = re.compile(
    r"^(?:\u7136\u800c|\u6b64\u5916|\u53e6\u5916|\u56e0\u6b64|\u56e0\u800c|\u6240\u4ee5|\u540c\u65f6|"
    r"\u603b\u4e4b|\u7efc\u4e0a\u6240\u8ff0|\u7efc\u4e0a|\u503c\u5f97\u6ce8\u610f\u7684\u662f|"
    r"\u76f8\u6bd4\u4e4b\u4e0b|\u76f8\u53cd|\u9996\u5148|\u5176\u6b21|\u6700\u540e|\u63a5\u7740|\u7136\u540e|\u7531\u6b64)"
    r"[\uff0c,\uff1a:\u3001]\s*")
_TITLE_STOP = {"the", "a", "an", "of", "in", "on", "to", "and", "or", "is", "are", "was", "were", "at",
               "by", "for", "with", "that", "as", "from", "its", "their", "this", "these", "be", "been",
               "can", "may", "but", "not", "than", "which", "into", "over", "under", "per"}


def strip_lead_connective(text: str) -> str:
    """Remove sentence-initial connectives ('However,', '此外，' ...) from a claim or title."""
    t = clean_ws(text)
    for _ in range(3):
        n = _LEAD_CONNECTIVE_ZH_RE.sub("", t)
        n = _LEAD_CONNECTIVE_EN_RE.sub("", n)
        n = clean_ws(n)
        if n == t:
            break
        t = n
    return t


def _cut_title(t: str, max_len: int) -> str:
    """Cut an over-long headline at a clause or word boundary (no ellipsis)."""
    best = None
    for m in re.finditer(r"(?:[;:]\s|,\s|[\uff1b\uff1a\uff0c\u3001])", t[:max_len + 1]):
        cut = t[:m.start()].strip()
        if 25 <= len(cut) <= max_len:
            best = cut
    if best:
        return best.rstrip(_TITLE_TRAIL)
    cut = t[:max_len]
    if re.search(r"[\u4e00-\u9fff]", cut):
        return cut.rstrip(_TITLE_TRAIL)
    if " " in cut:
        cut = cut.rsplit(" ", 1)[0]
        words = cut.split()
        while len(words) > 4 and words[-1].lower().strip(".,;:()") in _TITLE_STOP:
            words.pop()
        cut = " ".join(words)
    return cut.rstrip(_TITLE_TRAIL)


def hygiene_title(text: str, max_len: int = _TITLE_MAX_LEN) -> str:
    """Normalise a slide headline: no leading connective, no trailing ellipsis or
    sentence punctuation, at most max_len characters (clause/word boundary cut)."""
    t = clean_ws(text or "")
    if not t:
        return ""
    t = strip_lead_connective(t)
    for _ in range(3):
        t2 = t.rstrip(_TITLE_TRAIL)
        if t2 == t:
            break
        t = t2
    if len(t) > max_len:
        t = _cut_title(t, max_len)
    t = t.rstrip(_TITLE_TRAIL)
    if t and t[0].islower():
        w = t.split()[0]
        # keep gene / molecule tokens such as miR-21, p53 or eDNA as written
        if not (any(ch.isupper() for ch in w[1:]) or any(ch.isdigit() for ch in w)):
            t = t[0].upper() + t[1:]
    return t


def _first_clause(text: str, max_len: int = 95) -> str:
    """Claim-style title: prefer the main clause of a sentence."""
    t = clean_ws(text)
    t = re.sub(r"\s*\((?:Fig(?:ure)?\.?|Table|图|表)[^)]*\)", "", t)  # drop "(Fig. 2)" refs
    if len(t) <= max_len:
        return t.rstrip(".")
    stripped = strip_claim_prefix(t)
    if 15 <= len(stripped) < len(t):
        t = stripped
        t = t[0].upper() + t[1:]
        if len(t) <= max_len:
            return t.rstrip(".")
    if "(" in t and ")" in t and len(_drop_parens(t)) <= max_len and len(_drop_parens(t)) >= 25:
        return _drop_parens(t).rstrip(".")
    seps = (r"(?:,\s+(?:a|an|the|which|indicating|suggesting|meaning|with|from|to|and|without|whereas|while|"
            r"although|because|ranging|reaching|reflecting|consistent|compared|so that|such that)\b|;\s|:\s|,\s)")
    best = None
    for m in re.finditer(seps, t):
        cut = t[:m.start()].rstrip(".,;:")
        if 30 <= len(cut) <= max_len:
            best = cut
    if best:
        return best
    return shorten(t, max_len).rstrip(".")


def _strip_num(heading: str) -> str:
    return re.sub(r"^\s*\d+(?:\.\d+)*[.)]?\s+", "", heading or "").strip()


# --------------------------------------------------------------------------
# Constraints
# --------------------------------------------------------------------------
def _find_key(case: dict, keys) -> object:
    if not isinstance(case, dict):
        return None
    low = {str(k).lower(): k for k in case}
    for k in keys:
        if k in case and case[k] not in (None, "", []):
            return case[k]
        if k.lower() in low:
            v = case[low[k.lower()]]
            if v not in (None, "", []):
                return v
    return None


def derive_constraints(case: dict | None, task_text: str, structure: dict | None = None) -> dict:
    """Merge explicit case.json fields with constraints stated in task.md."""
    case = case or {}
    task_text = task_text or ""
    con: dict = {"audience": None, "duration_minutes": None, "max_slides": None,
                 "min_slides": None, "exact_slides": None, "language": None, "sources": {}}

    aud = _find_key(case, ["audience", "target_audience", "listeners", "听众"])
    if aud:
        con["audience"] = clean_ws(str(aud))
        con["sources"]["audience"] = "case.json"
    if not con["audience"]:
        m = re.search(r"(?:\*\*)?(?:听众|audience)(?:\*\*)?\s*[:：]\s*(.+?)(?:\n|$)", task_text, re.I)
        if m:
            con["audience"] = clean_ws(m.group(1).replace("**", ""))
            con["sources"]["audience"] = "task.md"

    dur = _find_key(case, ["duration_minutes", "duration", "time_minutes", "talk_length", "minutes"])
    if dur is not None:
        try:
            con["duration_minutes"] = int(float(dur))
            con["sources"]["duration_minutes"] = "case.json"
        except Exception:
            pass
    if con["duration_minutes"] is None:
        m = re.search(r"(?:\*\*)?(?:时长|时间|duration|time)(?:\*\*)?\s*[:：]?\s*(\d+)\s*(?:-|–|~)?\s*(?:min|minute|分钟)", task_text, re.I)
        if not m:
            m = re.search(r"(\d+)\s*(?:-|–|~)?\s*(?:min(?:ute)?s?|分钟)", task_text, re.I)
        if m:
            con["duration_minutes"] = int(m.group(1))
            con["sources"]["duration_minutes"] = "task.md"

    mx = _find_key(case, ["max_slides", "slide_limit", "slide_count", "max_pages", "pages", "slide_count_limit"])
    if mx is not None:
        try:
            con["max_slides"] = int(mx)
            con["sources"]["max_slides"] = "case.json"
        except Exception:
            pass
    if con["max_slides"] is None:
        patterns = [
            r"(?:不超过|最多|至多|上限为?|≤|<=|no more than|at most|up to|maximum(?: of)?)\s*(\d+)\s*(?:页|slides?|pages?)",
            r"(?:页数上限|slide limit|slide count limit)\s*[:：]?\s*(\d+)",
            r"(?:slides?|页数)\s*[:：]?\s*(?:≤|<=|不超过)\s*(\d+)",
        ]
        for pat in patterns:
            m = re.search(pat, task_text, re.I)
            if m:
                con["max_slides"] = int(m.group(1))
                con["sources"]["max_slides"] = "task.md"
                break
    m = re.search(r"(?:exactly|恰好|正好|固定)\s*(\d+)\s*(?:页|slides?)", task_text, re.I)
    if m:
        con["exact_slides"] = int(m.group(1))
        con["sources"]["exact_slides"] = "task.md"
    m = re.search(r"(?:at least|至少)\s*(\d+)\s*(?:页|slides?)", task_text, re.I)
    if m:
        con["min_slides"] = int(m.group(1))
    ex = _find_key(case, ["exact_slides", "slide_count_exact"])
    if ex is not None:
        try:
            con["exact_slides"] = int(ex)
            con["sources"]["exact_slides"] = "case.json"
        except Exception:
            pass

    lang = _find_key(case, ["language", "lang", "语言"])
    if lang:
        lang = str(lang).lower()
        con["language"] = "zh" if lang.startswith(("zh", "chinese", "中文", "中")) else "en"
        con["sources"]["language"] = "case.json"
    if con["language"] is None:
        m = re.search(r"(?:\*\*)?(?:语言|language)(?:\*\*)?\s*[:：]\s*([^\n]+)", task_text, re.I)
        if m:
            v = m.group(1).lower()
            con["language"] = "zh" if re.search(r"中文|汉语|chinese|zh", v) else "en"
            con["sources"]["language"] = "task.md"
    if con["language"] is None:
        # free-text instruction such as "write in Chinese" / "请用中文制作幻灯片"
        m = re.search(r"(?:write|present|prepare|respond|answer|make|in)\b[^.\n]{0,20}\bin\s+(chinese|english)\b", task_text, re.I) \
            or re.search(r"(?:用|使用|以|采用)\s*(中文|汉语|英文|英语)", task_text) \
            or re.search(r"(?:输出|撰写|制作|汇报)[^。\n]{0,8}(中文|汉语|英文|英语)", task_text)
        if m:
            v = m.group(1).lower()
            con["language"] = "zh" if re.search(r"中文|汉语|chinese", v) else "en"
            con["sources"]["language"] = "task.md"
    if con["language"] is None:
        ttl = (structure or {}).get("title", "")
        con["language"] = "zh" if re.search(r"[\u4e00-\u9fff]", ttl) else "en"
        con["sources"]["language"] = "auto"

    if con["max_slides"] is None and con["exact_slides"]:
        con["max_slides"] = con["exact_slides"]
    if con["max_slides"] is None:
        # derive a sensible cap from the time budget (~1.2 min per slide)
        dur_min = con["duration_minutes"] or 10
        con["max_slides"] = max(4, min(20, int(round(dur_min * 1.2)) + 1))
        con["sources"]["max_slides"] = "derived from duration"
    if con["duration_minutes"] is None:
        con["duration_minutes"] = 10
        con["sources"]["duration_minutes"] = "default"
    return con


# --------------------------------------------------------------------------
# Storyline drafting
# --------------------------------------------------------------------------
def _sec_lookup(sections, pattern):
    rx = re.compile(pattern, re.I)
    for s in sections:
        if rx.search(_strip_num(s["heading"])):
            return s
    return None


def _sentences_of(sec) -> list[str]:
    return split_sentences(sec.get("text", "")) if sec else []


def _mentions(sentence: str, label: str, number: str) -> bool:
    """Does a sentence cite this figure/table? e.g. 'Fig. 2', 'Figure 2', 'Table 1'."""
    kind = "fig" if label.lower().startswith("fig") else "table"
    patterns = [r"\b%s\.?\s*%s\b" % (kind, re.escape(number)),
                r"\b%s\.?\s*%s\b" % ({"fig": "figure", "table": "tab"}[kind], re.escape(number))]
    if kind == "table":
        patterns = [r"\btable\.?\s*%s\b" % re.escape(number)]
    return any(re.search(p, sentence, re.I) for p in patterns)


def _pick_intro_sentences(sec) -> list[str]:
    sents = _sentences_of(sec)
    if not sents:
        return []
    picks = [sents[0]]
    contrast = [s for s in sents if re.search(r"\b(however|but|yet|remain|unclear|uncertain|threat|threatens|limit|gap|little is known)\b", s, re.I)]
    aim = [s for s in sents if re.search(r"\b(we (?:therefore )?(?:aim|hypothes|propose|investigat|test|examin|report|present)|here we|in this (?:study|work|paper))\b", s, re.I)]
    if contrast:
        picks.append(contrast[-1] if contrast[-1] not in picks else contrast[0])
    if aim:
        picks.append(aim[-1])
    else:
        # take the last sentence as the objective statement
        if sents[-1] not in picks:
            picks.append(sents[-1])
    # dedupe, cap 3
    out = []
    for s in picks:
        if s not in out:
            out.append(s)
    # if fewer than 3, add remaining sentences
    for s in sents:
        if len(out) >= 3:
            break
        if s not in out:
            out.append(s)
    return out[:3]


def _pick_methods(sec, subsecs) -> tuple[str, list[str]]:
    """Return (bullet sentences, short labels)."""
    cands = []
    for sub in subsecs:
        sents = _sentences_of(sub)
        if sents:
            cands.append(sents[0])
    if not cands and sec:
        cands = _sentences_of(sec)[:4]
    return cands[:4]


def _schematic_caption(cap: dict) -> bool:
    c = (cap.get("caption") or "").lower()
    return bool(re.search(r"schematic|diagram|flow ?chart|workflow|conceptual|not to scale|示意图|流程图", c))


def _claim_title_from_sentence(sent: str, max_len: int = 95) -> str:
    t = _first_clause(sent, max_len)
    return hygiene_title(t, max_len)


_NOTES_EN = {
    "title": "Open by naming the paper, its question and why the audience should care. Give the roadmap in one sentence and state the take-home claim you will end on.",
    "outline": "Point out the path through the talk: question, approach, the evidence for each claim, then limitations and conclusions. Do not read the bullets aloud.",
    "methods": "Explain the design before the results so the audience can judge the evidence. Emphasise what was measured, over how long, and what was compared.",
    "figure": "Walk the audience through the figure once: axes, what is compared, and the single number that carries the claim. Then state the caveat shown in the caption.",
    "table": "Do not read the table. Point to the row or column that supports the claim and quote only the decisive numbers.",
    "discussion": "Interpret the evidence: what mechanism or explanation do the authors offer, and how confident should the audience be?",
    "limitations": "Be explicit about what the study cannot show. This protects credibility and sets up the conclusions.",
    "conclusion": "Restate the single take-home message, tie it back to the opening question, and invite questions. Thank the audience.",
    "default": "Deliver the claim on this slide in one sentence, then support it with the evidence.",
    "transition": "Transition to the next slide: %s.",
    "closing": "Close the talk and open the floor for questions.",
    "qa_compare": "What exactly does the comparison show, and which uncertainty is shown? (%s)",
    "qa_caption": "Would the claim still hold under the conditions stated in the caption?",
    "qa_methods": ["How were the treatments assigned and replicated?", "What was measured, and at what time points?"],
    "qa_limits": "Which limitation would most change the interpretation?",
}

_NOTES_ZH = {
    "title": "开场先报出论文题目、研究问题和它为什么重要，用一句话给出汇报路线，并点出最后的结论。",
    "outline": "指出汇报主线：问题、方法、每条结论的证据，最后是局限与结论。不要逐条念幻灯片。",
    "methods": "先讲实验设计，让听众能判断证据是否可靠；强调测了什么、持续多久、比较了什么。",
    "figure": "带听众看一遍图：坐标轴、比较的对象，以及支撑结论的那个关键数字；再说明图注里的注意事项。",
    "table": "不要逐格念表格；指出支撑结论的那一行或那一列，只说关键数字。",
    "discussion": "解释证据：作者给出了什么机制或解释，听众应该有多大把握？",
    "limitations": "明确说明这项研究不能证明什么，这能保护可信度，也为结论做铺垫。",
    "conclusion": "重申唯一的要点，呼应开头的问题，并邀请提问。感谢听众。",
    "default": "用一句话讲清本页主张，再用证据支撑它。",
    "transition": "过渡到下一页：%s。",
    "closing": "结束报告，开放提问。",
    "qa_compare": "这个比较具体说明了什么？不确定性如何体现？（%s）",
    "qa_caption": "在图注给定的条件下，这个结论还成立吗？",
    "qa_methods": ["处理是如何分配和重复的？", "测了哪些指标，在哪些时间点？"],
    "qa_limits": "哪一条局限最可能改变结论的解释？",
}

# generic (not paper-derived) labels for titles / notes
_LABELS_ZH = {
    "roadmap": "汇报大纲",
    "methods": "研究设计与方法",
    "approach": "方法：",
    "background": "研究背景与问题",
    "limitations": "需要注意的局限",
    "conclusion": "结论与要点",
    "thanks": "谢谢 - 提问与讨论",
    "takehome": "要点：",
    "backup": "备用页 %d",
    "backup_notes": "备用的问答补充页。",
}
_LABELS_EN = {
    "roadmap": "Roadmap",
    "methods": "Study design and methods",
    "approach": "Approach: ",
    "background": "Background and research question",
    "limitations": "Limitations to keep in mind",
    "conclusion": "Conclusions and take-home message",
    "thanks": "Thank you - questions and discussion",
    "takehome": "Take-home: ",
    "backup": "Backup slide %d",
    "backup_notes": "Backup slide for questions.",
}


def _is_zh(lang: str) -> bool:
    return (lang or "en").lower().startswith("zh")


def _label(lang: str, key: str, *args) -> str:
    val = (_LABELS_ZH if _is_zh(lang) else _LABELS_EN)[key]
    return (val % args) if args else val


def _notes_for(role: str, title: str, caption: str, next_title: str, extra: str = "", lang: str = "en") -> dict:
    T = _NOTES_ZH if _is_zh(lang) else _NOTES_EN
    if role in ("title", "outline", "methods", "figure", "table", "discussion", "limitations", "conclusion"):
        say = T[role]
    else:
        say = T["default"]
    if extra:
        say = say + " " + extra
    # an empty transition is filled in by draft_spec once the final slide order is known
    nxt = (next_title or "").strip().rstrip("\u3002\uff0e.\uff01!\uff1f?\u2026;\uff1b ")
    trans = (T["transition"] % nxt) if nxt else ""
    qa = []
    if role in ("figure", "table"):
        cap_s = clean_ws(caption)
        if len(cap_s) > 100:
            cap_s = cap_s[:97].rsplit(" ", 1)[0].rstrip(",;:") + "..."
        qa.append(T["qa_compare"] % cap_s)
        qa.append(T["qa_caption"])
    elif role == "methods":
        qa.extend(T["qa_methods"])
    elif role == "limitations":
        qa.append(T["qa_limits"])
    return {"say": say, "transition": trans, "qa": qa}


def compose_notes_text(notes: dict | str) -> str:
    """Render the notes dict into the text stored in the notes slide."""
    if isinstance(notes, str):
        return notes
    notes = notes or {}
    lines = []
    if notes.get("say"):
        lines.append("SAY: " + notes["say"])
    if notes.get("transition"):
        lines.append("TRANSITION: " + notes["transition"])
    for q in notes.get("qa") or []:
        lines.append("IF ASKED: " + q)
    if notes.get("evidence"):
        lines.append("SOURCE: " + notes["evidence"])
    if notes.get("timing"):
        lines.append("TIMING: " + str(notes["timing"]))
    return "\n".join(lines)


def _bullet(text: str, level: int = 0, max_len: int = 120) -> dict:
    return {"text": shorten(text, max_len), "level": level, "full_text": clean_ws(text)}


def draft_spec(structure: dict, crops: list[dict], constraints: dict, case_id: str,
               paper_path: str = "", language: str | None = None) -> dict:
    """Deterministically draft a slide spec from the paper structure.

    ``crops`` is the list returned by p2s_pdf.crop_figures (kind/label/page/
    caption/png/status) plus the caption bbox info.
    """
    lang = language or constraints.get("language") or "en"
    sections = structure.get("sections") or []
    captions = structure.get("captions") or []
    n_max = int(constraints.get("max_slides") or 12)
    exact = constraints.get("exact_slides")
    if exact:
        n_max = int(exact)

    # map label -> crop record
    crop_by_label = {c["label"]: c for c in crops or []}
    cap_by_label = {c["label"]: c for c in captions}

    intro = _sec_lookup(sections, r"^(introduction|background|引言|前言)$")
    methods = _sec_lookup(sections, r"^(materials? and methods?|methods?|methodology|experimental|材料与方法|方法)$")
    results = _sec_lookup(sections, r"^(results|results and discussion|结果)$")
    discussion = _sec_lookup(sections, r"^(discussion|讨论)$")
    limitations = _sec_lookup(sections, r"^(limitations?|研究局限|局限)$")
    conclusion = _sec_lookup(sections, r"^(conclusions?|concluding remarks|结论)$")
    top_sections = [s for s in sections if s["level"] == 1 and _strip_num(s["heading"]).lower() not in
                    ("abstract", "references", "bibliography", "acknowledgements", "acknowledgments", "摘要", "参考文献", "致谢")]
    sub_methods = []
    if methods:
        try:
            mi = sections.index(methods)
            for s in sections[mi + 1:]:
                if s["level"] <= methods["level"]:
                    break
                if s["level"] == methods["level"] + 1:
                    sub_methods.append(s)
        except ValueError:
            pass

    # classify figure/table evidence
    schematic_label = None
    for c in captions:
        if c["kind"] == "figure" and _schematic_caption(c):
            schematic_label = c["label"]
            break
    result_items = []
    for c in captions:
        if c["kind"] == "figure" and c["label"] == schematic_label:
            continue
        if c["kind"] == "table" and c["label"] == schematic_label:
            continue
        result_items.append(c)
    # document order (caption list is already sorted by page and y position)
    result_items.sort(key=lambda c: (c["page"], (c.get("bbox") or [0, 0])[1]))

    slides: list[dict] = []
    title = structure.get("title") or "Untitled paper"
    authors = structure.get("authors") or []
    abstract = structure.get("abstract") or ""

    def add(slide):
        slide["id"] = "S%02d" % (len(slides) + 1)
        slides.append(slide)

    # --- 1. title ---------------------------------------------------------
    sub_lines = []
    if authors:
        sub_lines.append({"text": authors[0], "size": 20})
    meta_line = "%d-minute academic presentation" % int(constraints.get("duration_minutes") or 10)
    if constraints.get("audience"):
        meta_line += "  |  " + str(constraints["audience"])[:110]
    sub_lines.append({"text": meta_line, "size": 14})
    add({
        "role": "title",
        "title": title,
        "subtitle": sub_lines,
        "bullets": [],
        "notes": _notes_for("title", title, "", "", lang=lang),
        "evidence": [{"type": "section", "ref": "Title", "page": 1, "section": "Title", "quote": title}],
        "claim_type": "context",
        "_pending_next": True,
    })

    # --- budget -----------------------------------------------------------
    budget = n_max - 1
    tail_roles = []
    if budget >= 2 and conclusion:
        tail_roles = ["limitations", "conclusion"] if (budget >= 8 and limitations) else (["limitations", "conclusion"] if (budget >= 5 and limitations and budget - 2 >= 4) else ["conclusion"])
    head_roles = []
    b2 = budget - len(tail_roles)
    if b2 >= 7 and len(top_sections) >= 3:
        head_roles.append("outline")
    if b2 >= 3 and (intro or abstract):
        head_roles.append("motivation")
    if b2 >= 3 and (methods or sub_methods):
        head_roles.append("methods")
    remaining = b2 - len(head_roles)
    n_results = min(len(result_items), max(0, remaining))
    if n_results == 0 and result_items and remaining > 0:
        n_results = 1
    add_discussion = discussion is not None and (remaining - n_results) >= 1
    if add_discussion:
        remaining -= 1

    # --- outline ------------------------------------------------------------
    if "outline" in head_roles:
        names = [_strip_num(s["heading"]) for s in top_sections][:7]
        add({
            "role": "outline", "title": _label(lang, "roadmap"),
            "bullets": [{"text": n, "level": 0} for n in names],
            "notes": _notes_for("outline", _label(lang, "roadmap"), "", "", lang=lang),
            "evidence": [{"type": "section", "ref": s["heading"], "page": s["page"], "section": s["heading"],
                          "quote": ""} for s in top_sections[:7]],
            "claim_type": "context",
        })

    # --- motivation -----------------------------------------------------------
    if "motivation" in head_roles:
        intro_sec = intro if intro else (sections[0] if sections else None)
        picks = _pick_intro_sentences(intro_sec) if intro_sec else split_sentences(abstract)[:3]
        if not picks and abstract:
            picks = split_sentences(abstract)[:2]
        claim_src = None
        for s in picks:
            if re.search(r"\b(we (?:therefore )?(?:aim|hypothes|propose|investigat|test|examin)|here we|this study|the present study)\b", s, re.I):
                claim_src = s
        if not claim_src and picks:
            claim_src = picks[-1]
        stitle = _claim_title_from_sentence(claim_src) if claim_src else _label(lang, "background")
        if len(stitle) < 12:
            stitle = _label(lang, "background")
        if stitle.lower().startswith("we hypothesi"):
            stitle = strip_claim_prefix(stitle)
            stitle = stitle[:1].upper() + stitle[1:] if stitle else stitle
        if len(stitle) < 12:
            stitle = _label(lang, "background")
        bullet_srcs = [s for s in picks if s != claim_src] or picks
        add({
            "role": "bullets", "title": stitle, "subtitle_role": "motivation",
            "bullets": [_bullet(s) for s in bullet_srcs],
            "notes": _notes_for("bullets", stitle, "", "", lang=lang) | {
                "say": (("\u5148\u7528\u524d\u51e0\u6761\u4ea4\u4ee3\u7814\u7a76\u80cc\u666f\uff0c\u518d\u843d\u5230\u77e5\u8bc6\u7f3a\u53e3\u4e0e\u7814\u7a76\u76ee\u6807\u3002\u672c\u9875\u63a7\u5236\u5728\u7ea6 %d \u79d2\u3002" % max(30, int(60 * 0.8)))
                        if _is_zh(lang) else
                        ("Set up the problem with the first bullets, then land on the knowledge gap and the "
                         "objective. Keep this slide to about %d seconds." % max(30, int(60 * 0.8)))),
            },
            "evidence": [{"type": "section", "ref": (intro_sec or {}).get("heading", "Abstract"),
                          "page": (intro_sec or {}).get("page", 1),
                          "section": _strip_num((intro_sec or {}).get("heading", "Abstract")),
                          "quote": s} for s in ([claim_src] + bullet_srcs if claim_src else picks)],
            "claim_type": "context",
        })

    # --- methods -----------------------------------------------------------
    if "methods" in head_roles:
        msents = _pick_methods(methods, sub_methods)
        if not msents and methods:
            msents = split_sentences(methods["text"])[:3]
        bullets = []
        evidence = []
        for sub, s in zip(sub_methods, msents) if sub_methods else []:
            bullet = {"text": "**%s:** %s" % (_strip_num(sub["heading"]), shorten(s, 95)), "level": 0,
                      "full_text": clean_ws(s)}
            bullets.append(bullet)
            evidence.append({"type": "section", "ref": sub["heading"], "page": sub["page"],
                             "section": _strip_num(sub["heading"]), "quote": s})
        if not bullets:
            for s in msents[:3]:
                bullets.append(_bullet(s))
                evidence.append({"type": "section", "ref": (methods or {}).get("heading", "Methods"),
                                 "page": (methods or {}).get("page", 1),
                                 "section": _strip_num((methods or {}).get("heading", "Methods")), "quote": s})
        mtitle = _label(lang, "methods")
        design_sent = None
        pool = []
        for sub in (sub_methods or []):
            pool.extend(_sentences_of(sub))
        if methods:
            pool = _sentences_of(methods) + pool
        for cand in pool:
            if re.search(r"\b(randomi[sz]ed|block design|experiment used|comprised|consisted of|treatments?\b.*\breplicate|split-plot|factorial)\b", cand, re.I):
                design_sent = cand
                break
        if design_sent:
            body = strip_claim_prefix(design_sent)
            body = re.sub(r"^(?:The\s+)?(?:field\s+)?(?:experiment|study|trial)\s+(?:used|employed|adopted)\s+(?:a|an)\s+", "", body, flags=re.I)
            body = re.sub(r"^(?:The\s+)?(?:field\s+)?(?:experiment|study|trial)\s+", "", body, flags=re.I)
            body = body[:1].upper() + body[1:] if body else body
            mt = _label(lang, "approach") + _first_clause(body, 82)
            mtitle = mt.rstrip(" .")
        ms = {
            "role": "bullets", "title": mtitle, "subtitle_role": "methods",
            "bullets": bullets,
            "notes": _notes_for("methods", mtitle, "", "", lang=lang),
            "evidence": evidence, "claim_type": "context",
        }
        if schematic_label:
            crop = crop_by_label.get(schematic_label)
            cap = cap_by_label.get(schematic_label, {})
            if crop and crop.get("png"):
                ms["role"] = "figure"
                ms["figure"] = {"label": schematic_label, "png": crop["png"], "caption": cap.get("caption", ""),
                                "page": cap.get("page", crop.get("page")),
                                "credit": "%s, p. %s (schematic - not data)" % (schematic_label, cap.get("page", "?"))}
        add(ms)

    # --- results -----------------------------------------------------------
    result_sections = []
    if results:
        ri = sections.index(results)
        for sec in sections[ri + 1:]:
            if sec["level"] <= results["level"]:
                break
            result_sections.append(sec)
    if not result_sections:
        result_sections = [sec for sec in sections if sec["level"] >= 2 and
                           _strip_num(sec["heading"]).lower() not in ("references", "abstract", "参考文献", "摘要")]
    sec_sents = [(sec, _sentences_of(sec)) for sec in result_sections]
    all_result_sents = [x for _sec, ss in sec_sents for x in ss]

    used_quotes: set = set()
    used_titles: set = set()

    def _norm_q(x: str) -> str:
        return clean_ws(x).lower()

    def _local_for(lead: str | None, cap: dict) -> list[str]:
        if lead is not None:
            for sec, ss in sec_sents:
                if lead in ss:
                    return ss
        toks = set(re.findall(r"[a-zA-Z]{4,}", (cap.get("caption") or "").lower()))
        best = None
        for sec, ss in sec_sents:
            if not ss:
                continue
            ht = set(re.findall(r"[a-zA-Z]{4,}", sec["heading"].lower()))
            sc = len(toks & ht) + (0.5 if sec.get("page") == cap.get("page") else 0.0)
            if best is None or sc > best[0]:
                best = (sc, ss)
        return best[1] if best else []

    def sentences_for_item(cap):
        """(lead sentence, supporting sentences) for a caption, avoiding reuse."""
        label, num = cap["label"], cap["number"]
        cited = [x for x in all_result_sents if _mentions(x, label, num)]
        lead = next((x for x in cited if _norm_q(x) not in used_quotes), None)
        local = _local_for(lead, cap)
        if lead is None:
            lead = next((x for x in local if _norm_q(x) not in used_quotes), None)
        if lead is None:
            return None, []
        support = []
        for x in cited + local:
            if _norm_q(x) == _norm_q(lead) or _norm_q(x) in used_quotes:
                continue
            if _norm_q(x) in {_norm_q(y) for y in support}:
                continue
            support.append(x)
            if len(support) >= 3:
                break
        return lead, support

    for cap in result_items[:n_results]:
        crop = crop_by_label.get(cap["label"])
        lead, support = sentences_for_item(cap)
        caption_body = re.sub(r"^\s*(?:Fig(?:ure)?\.?|Table|图|表)\s*[0-9A-Za-zIVXLC]+\s*[.:：|\-–—]?\s*", "", cap["caption"]).strip()
        if lead is not None:
            stitle = _claim_title_from_sentence(lead)
            quotes = [lead] + support
        else:
            # no unused citing sentence: build a descriptive slide from the caption
            stitle = _claim_title_from_sentence(caption_body)
            quotes = split_sentences(caption_body)[1:3]
            support = quotes
            lead = None
        if len(stitle) < 12:
            stitle = _claim_title_from_sentence(caption_body)
        if len(stitle) < 8:
            stitle = "%s: key finding" % cap["label"]
        if stitle.lower() in used_titles:
            alt = _claim_title_from_sentence(caption_body)
            stitle = ("%s: %s" % (cap["label"], alt)) if alt and alt.lower() not in used_titles else "%s (%s)" % (stitle, cap["label"])
        used_titles.add(stitle.lower())
        used_quotes.add(_norm_q(cap["caption"]))
        if lead is not None:
            used_quotes.add(_norm_q(lead))
        bullets = []
        evidence = [{"type": cap["kind"], "ref": cap["label"], "page": cap["page"], "section": "",
                     "quote": cap["caption"]}]
        for x in support:
            if any(_norm_q(x) == _norm_q(b.get("full_text", "")) for b in bullets):
                continue
            used_quotes.add(_norm_q(x))
            bullets.append(_bullet(x))
            evidence.append({"type": "section", "ref": cap["label"], "page": cap["page"], "section": "",
                             "quote": x})
            if len(bullets) >= 3:
                break
        slide = {
            "role": "figure" if cap["kind"] == "figure" else "table",
            "title": stitle,
            "bullets": bullets,
            "notes": _notes_for("figure" if cap["kind"] == "figure" else "table", stitle, cap["caption"], "", lang=lang),
            "evidence": evidence,
            "claim_type": "main",
        }
        fig_obj = {"label": cap["label"], "png": (crop or {}).get("png"), "caption": cap["caption"],
                   "page": cap["page"], "credit": "%s, p. %s" % (cap["label"], cap["page"])}
        if crop and crop.get("png"):
            slide["figure" if cap["kind"] == "figure" else "table"] = fig_obj
            slide["caption_on_slide"] = True
        else:
            slide["figure_missing"] = "figure/table image could not be cropped from the PDF (%s)" % (
                (crop or {}).get("reason") or "no crop record")
        add(slide)

    # --- discussion -----------------------------------------------------------
    if add_discussion:
        dsents = _sentences_of(discussion)
        picks = dsents[:3]
        stitle = _claim_title_from_sentence(picks[0]) if picks else "What the results mean"
        if len(stitle) < 12:
            stitle = "What the results mean"
        if picks and _claim_title_from_sentence(picks[0]) == stitle:
            picks = picks[1:] or picks
        add({
            "role": "bullets", "title": stitle, "subtitle_role": "discussion",
            "bullets": [_bullet(s) for s in picks],
            "notes": _notes_for("discussion", stitle, "", "", lang=lang),
            "evidence": [{"type": "section", "ref": discussion["heading"], "page": discussion["page"],
                          "section": _strip_num(discussion["heading"]), "quote": s} for s in picks],
            "claim_type": "supporting",
        })

    # --- limitations -----------------------------------------------------------
    if "limitations" in tail_roles:
        lsents = _sentences_of(limitations)
        informative = [x for x in lsents if len(x) > 25 and not re.match(
            r"^(this|the) (study|work|paper|experiment) (has|had|have) (several|some|a few|three|two)?\s*limitations?", x, re.I)]
        picks = (informative or lsents)[:3]
        stitle = _claim_title_from_sentence(picks[0]) if picks else "Limitations"
        if len(stitle) < 12 or len(stitle) > 100:
            stitle = _label(lang, "limitations")
            picks = picks[1:] if len(picks) > 1 else picks
        else:
            picks = picks[1:] or picks
        add({
            "role": "bullets", "title": stitle, "subtitle_role": "limitations",
            "bullets": [_bullet(s) for s in picks],
            "notes": _notes_for("limitations", stitle, "", "", lang=lang),
            "evidence": [{"type": "section", "ref": limitations["heading"], "page": limitations["page"],
                          "section": _strip_num(limitations["heading"]), "quote": s} for s in picks],
            "claim_type": "limitation",
        })

    # --- conclusion -----------------------------------------------------------
    if "conclusion" in tail_roles:
        csents = _sentences_of(conclusion)
        picks = csents[:3]
        stitle = _claim_title_from_sentence(picks[0]) if picks else "Conclusions"
        if len(stitle) < 12:
            stitle = _label(lang, "conclusion")
            picks = picks[1:] if len(picks) > 1 else picks
        else:
            picks = picks[1:] or picks
        ev_srcs = [{"type": "section", "ref": conclusion["heading"], "page": conclusion["page"],
                    "section": _strip_num(conclusion["heading"]), "quote": s} for s in picks]
        # if only one bullet remains, add the abstract's closing result sentence as a second pillar
        if len(picks) < 2 and abstract:
            for s in split_sentences(abstract):
                if re.search(r"\b(indicat|show|suggest|conclud|demonstrat|find|reveal)", s, re.I) and \
                        all(clean_ws(s).lower() != clean_ws(x).lower() for x in picks):
                    picks = picks + [s]
                    ev_srcs.append({"type": "abstract", "ref": "Abstract", "page": 1,
                                    "section": "Abstract", "quote": s})
                    break
        add({
            "role": "closing", "title": stitle, "subtitle_role": "conclusion",
            "bullets": [_bullet(s) for s in picks],
            "notes": _notes_for("conclusion", stitle, "", "", lang=lang),
            "evidence": ev_srcs,
            "claim_type": "main",
        })

    # --- fill up to an exact slide count if the task fixes it ------------------
    exact_target = exact or (n_max if constraints.get("exact_slides") else None)
    if exact_target and len(slides) < exact_target:
        # add remaining result items not yet used
        used_labels = {sl.get("figure", {}).get("label") for sl in slides} | {sl.get("table", {}).get("label") for sl in slides}
        for cap in result_items[n_results:]:
            if len(slides) >= exact_target:
                break
            if cap["label"] in used_labels:
                continue
            crop = crop_by_label.get(cap["label"])
            sents = sentences_for_item(cap)
            lead = next((s for s in sents if _mentions(s, cap["label"], cap["number"])), sents[0] if sents else cap["caption"])
            stitle = _claim_title_from_sentence(lead) or cap["label"]
            sl = {
                "role": "figure" if cap["kind"] == "figure" else "table",
                "title": stitle,
                "bullets": [_bullet(s) for s in sents if s != lead][:3],
                "notes": _notes_for("figure" if cap["kind"] == "figure" else "table", stitle, cap["caption"], "", lang=lang),
                "evidence": [{"type": cap["kind"], "ref": cap["label"], "page": cap["page"], "section": "",
                              "quote": cap["caption"]}],
                "claim_type": "supporting",
            }
            if crop and crop.get("png"):
                sl["figure" if cap["kind"] == "figure" else "table"] = {
                    "label": cap["label"], "png": crop["png"], "caption": cap["caption"],
                    "page": cap["page"], "credit": "%s, p. %s" % (cap["label"], cap["page"])}
                sl["caption_on_slide"] = True
            add(sl)
        if len(slides) < exact_target:
            # "questions / discussion" slide
            add({"role": "closing", "title": _label(lang, "thanks"), "bullets": [
                {"text": _label(lang, "takehome") + shorten(title, 80), "level": 0}],
                "notes": _notes_for("conclusion", _label(lang, "thanks"), "", "", lang=lang),
                "evidence": [{"type": "section", "ref": "Title", "page": 1, "quote": title}],
                "claim_type": "context"})
        while len(slides) < exact_target:
            add({"role": "section", "title": _label(lang, "backup", len(slides) - exact_target + 1), "bullets": [],
                 "notes": _label(lang, "backup_notes"), "evidence": [], "claim_type": "context"})

    # --- title hygiene + duplicate guard (the paper title slide keeps the literal title) ----
    seen_titles: dict = {}
    for sl in slides:
        if sl.get("role") == "title":
            seen_titles[clean_ws(sl.get("title", "")).lower()] = True
            continue
        t = hygiene_title(sl.get("title", ""), _TITLE_MAX_LEN) or clean_ws(sl.get("title", ""))
        if t.lower() in seen_titles:
            fig = sl.get("figure") or sl.get("table") or {}
            label = fig.get("label") or ""
            pref = "%s: %s" % (label, t) if label and label.lower() not in t.lower() else ""
            if pref and pref.lower() not in seen_titles:
                t = pref
            else:
                n = 2
                cand = "%s (%d)" % (t, n)
                while cand.lower() in seen_titles:
                    n += 1
                    cand = "%s (%d)" % (t, n)
                t = cand
        if t:
            sl["title"] = t
            seen_titles[t.lower()] = True

    # --- transitions & source lines in notes -----------------------------------
    for i, sl in enumerate(slides):
        nxt = slides[i + 1]["title"] if i + 1 < len(slides) else ""
        if isinstance(sl.get("notes"), dict):
            if not sl["notes"].get("transition"):
                nxt_t = nxt.strip().rstrip("\u3002\uff0e.\uff01!\uff1f?\u2026;\uff1b ")
                sl["notes"]["transition"] = ((_NOTES_ZH if _is_zh(lang) else _NOTES_EN)["transition"] % nxt_t) if nxt_t else (_NOTES_ZH if _is_zh(lang) else _NOTES_EN)["closing"]
            refs = [e.get("ref") for e in sl.get("evidence", []) if e.get("ref")]
            pages = sorted({e.get("page") for e in sl.get("evidence", []) if e.get("page")})
            src = ", ".join(dict.fromkeys([r for r in refs if r]))[:150]
            pg = ("p. " + ", ".join(str(p) for p in pages)) if pages else ""
            sl["notes"]["evidence"] = (src + (" | " + pg if pg else "")).strip(" |")
        sl.pop("_pending_next", None)

    spec = {
        "schema_version": "p2s-slide-spec/v1",
        "case_id": case_id,
        "language": lang,
        "deck_title": title,
        "audience": constraints.get("audience"),
        "duration_minutes": constraints.get("duration_minutes"),
        "max_slides": constraints.get("max_slides"),
        "exact_slides": constraints.get("exact_slides"),
        "paper": {
            "path": paper_path, "title": title, "authors": authors,
            "n_pages": structure.get("n_pages"), "n_sections": len(sections),
            "n_captions": len(captions),
        },
        "slides": slides,
        "draft": {
            "generator": "p2s_spec.draft_spec/v1",
            "sections_used": [s["heading"] for s in sections][:30],
            "notes": "Deterministic first draft from paper structure. Refine titles/bullets in this file and rebuild.",
        },
    }
    return spec


# --------------------------------------------------------------------------
# Spec validation
# --------------------------------------------------------------------------
def validate_spec(spec: dict) -> dict:
    """Check the slide spec against structural rules; returns {'ok','errors','warnings'}."""
    errors, warnings = [], []
    slides = spec.get("slides") or []
    max_slides = spec.get("max_slides")
    if not slides:
        errors.append("spec has no slides")
    if max_slides and len(slides) > int(max_slides):
        errors.append("slide count %d exceeds max_slides %s" % (len(slides), max_slides))
    exact = spec.get("exact_slides")
    if exact and len(slides) != int(exact):
        errors.append("slide count %d != required exact count %s" % (len(slides), exact))
    seen_titles = {}
    for i, sl in enumerate(slides, 1):
        t = clean_ws(sl.get("title", ""))
        if not t:
            errors.append("slide %d has an empty title" % i)
        elif len(t) > _TITLE_MAX_LEN:
            warnings.append("slide %d title is long (%d chars; keep <= %d)" % (i, len(t), _TITLE_MAX_LEN))
        if t and sl.get("role") != "title":
            if t.rstrip().endswith(("\u2026", "...")):
                warnings.append("slide %d title ends with an ellipsis - write a complete headline" % i)
            if strip_lead_connective(t) != t:
                warnings.append("slide %d title starts with a sentence connective" % i)
        if t and t.lower() in seen_titles:
            warnings.append("slide %d title duplicates slide %d: %r" % (i, seen_titles[t.lower()], t[:60]))
        if t:
            seen_titles[t.lower()] = i
        bullets = sl.get("bullets") or []
        if len(bullets) > 7:
            warnings.append("slide %d has %d bullets (dense; consider splitting)" % (i, len(bullets)))
        for b in bullets:
            bt = clean_ws(b.get("text", "") if isinstance(b, dict) else str(b))
            if len(bt) > 160:
                warnings.append("slide %d has a long bullet (%d chars)" % (i, len(bt)))
        if not sl.get("notes"):
            warnings.append("slide %d has no speaker notes" % i)
        if sl.get("role") in ("figure", "table"):
            fig = sl.get("figure") or sl.get("table")
            if fig and fig.get("png"):
                import os
                if not os.path.exists(fig["png"]):
                    errors.append("slide %d references a missing figure file: %s" % (i, fig["png"]))
            elif not sl.get("figure_missing"):
                warnings.append("slide %d is a %s slide without a figure image" % (i, sl.get("role")))
        if not sl.get("evidence"):
            warnings.append("slide %d has no evidence entries" % i)
    return {"ok": not errors, "errors": errors, "warnings": warnings,
            "n_slides": len(slides), "max_slides": max_slides}
