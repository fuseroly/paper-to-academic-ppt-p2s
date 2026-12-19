#!/usr/bin/env python3
"""p2s_evidence.py - page-level evidence mapping and quote/number verification.

Inputs:  the slide spec, the analysed paper structure, the extracted page
         texts and (optionally) the rendered deck outline.
Outputs: evidence_map.json / evidence_map.md - one record per slide claim with
         the paper locator (figure / table / section / page) and the exact
         quoted sentence, plus an independent verification result telling
         whether that quote and any figure reference really exist in the PDF
         text that was extracted from the paper.
"""
from __future__ import annotations

import re
import unicodedata

_WS = re.compile(r"\s+")
_NUM_RE = re.compile(r"(?<![A-Za-z])[-+]?\d+(?:[,\u00a0]\d{3})*(?:\.\d+)?%?")


def norm_ws(s: str) -> str:
    s = unicodedata.normalize("NFKC", s or "")
    s = s.replace("\u2010", "-").replace("\u2011", "-").replace("\u2012", "-").replace("\u2013", "-").replace("\u2014", "-")
    s = s.replace("\u2018", "'").replace("\u2019", "'").replace("\u201c", '"').replace("\u201d", '"')
    return _WS.sub(" ", s).strip()


def loose(s: str) -> str:
    """Whitespace- and punctuation-insensitive form for substring checks."""
    s = norm_ws(s).lower()
    return "".join(ch for ch in s if ch.isalnum())


def _tokens(s: str) -> list[str]:
    return re.findall(r"[a-z0-9]+(?:[.\-/][a-z0-9]+)*|[\u4e00-\u9fff]", norm_ws(s).lower())


def verify_quote(quote: str, page_texts: list[str], full_text: str):
    """Locate a quote in the paper text.

    Returns {'verified', 'match', 'matched_page', 'score'} where match is
    'exact' | 'normalized' | 'fuzzy' | 'missing' | 'empty'.
    """
    q_raw = norm_ws(quote)
    if not q_raw:
        return {"verified": False, "match": "empty", "matched_page": None, "score": 0.0}
    if q_raw in full_text:
        page = _page_of(q_raw, page_texts, loose_mode=False)
        return {"verified": True, "match": "exact", "matched_page": page, "score": 1.0}
    ql = loose(q_raw)
    if ql and ql in loose(full_text):
        page = _page_of(ql, page_texts, loose_mode=True)
        return {"verified": True, "match": "normalized", "matched_page": page, "score": 1.0}
    # fuzzy: fraction of 5-token shingles of the quote found in the loose text
    toks = _tokens(q_raw)
    if not toks:
        return {"verified": False, "match": "missing", "matched_page": None, "score": 0.0}
    k = min(5, len(toks))
    shingles = {" ".join(toks[i:i + k]) for i in range(0, max(1, len(toks) - k + 1))}
    lt = " " + " ".join(_tokens(full_text)) + " "
    hit = sum(1 for sh in shingles if (" " + sh + " ") in lt)
    score = hit / max(1, len(shingles))
    if score >= 0.8:
        # try to find best page by shingle hits
        best_page, best = None, -1.0
        for i, pt in enumerate(page_texts, 1):
            lpt = " " + " ".join(_tokens(pt)) + " "
            h = sum(1 for sh in shingles if (" " + sh + " ") in lpt)
            if h > best:
                best, best_page = h, i
        return {"verified": True, "match": "fuzzy", "matched_page": best_page, "score": round(score, 3)}
    return {"verified": False, "match": "missing", "matched_page": None, "score": round(score, 3)}


def _page_of(q, page_texts, loose_mode: bool):
    for i, pt in enumerate(page_texts, 1):
        hay = loose(pt) if loose_mode else norm_ws(pt)
        if q in hay:
            return i
    return None


def normalize_number(tok: str) -> str:
    t = tok.replace(",", "").replace("\u00a0", "").replace(" ", "")
    t = t.lstrip("+")
    if t.endswith("%"):
        return t
    try:
        f = float(t)
        if f == int(f):
            return str(int(f))
        return ("%g" % f)
    except Exception:
        return t


def paper_numbers(full_text: str) -> set:
    out = set()
    for m in _NUM_RE.finditer(norm_ws(full_text)):
        out.add(normalize_number(m.group(0)))
        out.add(normalize_number(m.group(0).rstrip("%")))
    return out


def numbers_not_in_paper(text: str, nums: set) -> list[str]:
    """Number tokens in ``text`` that do not occur in the paper number set ``nums``."""
    bad = []
    for m in _NUM_RE.finditer(norm_ws(text)):
        raw = m.group(0)
        n = normalize_number(raw)
        if not (n in nums or normalize_number(raw.rstrip("%")) in nums):
            bad.append(raw)
    return bad


def slide_text(sl: dict, include_subtitle: bool = True) -> str:
    """All reader-visible text of a spec slide (title, bullets, caption label).

    ``include_subtitle=False`` drops the title-slide meta line (authors, talk
    length, audience), which is presentation metadata rather than a paper claim
    and therefore must not be checked against the paper's numbers.
    """
    parts = [sl.get("title", "")]
    for b in sl.get("bullets") or []:
        parts.append(b.get("text", "") if isinstance(b, dict) else str(b))
    fig = sl.get("figure") or sl.get("table")
    if fig:
        parts.append(fig.get("label", ""))
        parts.append(fig.get("credit", ""))
    if include_subtitle and sl.get("role") == "title":
        for s in sl.get("subtitle") or []:
            parts.append(s.get("text", "") if isinstance(s, dict) else str(s))
    td = sl.get("table_data")
    if isinstance(td, dict):
        parts.extend(str(c) for c in (td.get("headers") or []))
        for r in td.get("rows") or []:
            parts.extend(str(c) for c in (r or []))
    return "\n".join(parts)


_KIND_BY_TYPE = {"figure": "figure", "table": "table", "abstract": "abstract"}


def _slide_number_issues(sl: dict, nums: set) -> list[dict]:
    """Numbers displayed on a slide (title, bullets, labels, native table cells) not found in the paper."""
    stext = slide_text(sl, include_subtitle=False)
    return [{"value": raw, "normalized": normalize_number(raw), "found_in_paper": False}
            for raw in numbers_not_in_paper(stext, nums)]


def build_evidence_map(spec: dict, structure: dict, page_texts: list[str],
                       paper_path: str = "", extra: dict | None = None) -> dict:
    full_text = norm_ws("\n".join(page_texts))
    captions = structure.get("captions") or []
    cap_labels = {c["label"] for c in captions}
    cap_by_label = {c["label"]: c for c in captions}
    sec_heads = [norm_ws(s["heading"]) for s in structure.get("sections") or []]
    nums = paper_numbers(full_text)

    slides_out = []
    counts = {"entries": 0, "verified": 0, "unverified": 0, "by_match": {}}
    for i, sl in enumerate(spec.get("slides") or [], 1):
        entries_out = []
        for e in sl.get("evidence") or []:
            ent = {
                "type": e.get("type", "section"),
                "ref": e.get("ref", ""),
                "page": e.get("page"),
                "section": e.get("section", ""),
                "quote": e.get("quote", ""),
            }
            # semantic fields carried from the spec: what it backs, how strong, what caveat applies
            for k in ("kind", "confidence", "supports", "caveat"):
                if e.get(k):
                    ent[k] = e[k]
            # figure/table label existence
            if ent["type"] in ("figure", "table"):
                ent["label_exists"] = ent["ref"] in cap_labels
                if ent["ref"] in cap_by_label:
                    ent["caption_page"] = cap_by_label[ent["ref"]].get("page")
            # section heading existence
            if ent["type"] == "section" and ent["ref"]:
                ref_norm = norm_ws(ent["ref"]).lower()
                ent["ref_exists"] = any(ref_norm in h.lower() or h.lower() in ref_norm for h in sec_heads if h) or \
                    ent["ref"].lower() in ("title", "abstract") or ent["ref"] in cap_labels
            if ent["quote"]:
                v = verify_quote(ent["quote"], page_texts, full_text)
                ent.update(v)
            else:
                ent.update({"verified": bool(ent.get("ref_exists", True)), "match": "reference_only",
                            "matched_page": ent.get("page"), "score": None})
            ent.setdefault("kind", _KIND_BY_TYPE.get(ent["type"], "text"))
            if not ent.get("confidence"):
                if not ent.get("verified"):
                    ent["confidence"] = "low"
                elif ent.get("match") == "fuzzy":
                    ent["confidence"] = "medium"
                else:
                    ent["confidence"] = "high"
            entries_out.append(ent)

        # numbers on the slide must exist in the paper text (title-slide meta line excluded)
        stext = slide_text(sl, include_subtitle=False)
        bad_set = set(numbers_not_in_paper(stext, nums))
        slide_nums = []
        for m in _NUM_RE.finditer(norm_ws(stext)):
            raw = m.group(0)
            slide_nums.append({"value": raw, "normalized": normalize_number(raw),
                               "found_in_paper": raw not in bad_set})
        unverified_nums = [x for x in slide_nums if not x["found_in_paper"]]

        # summary counts for the slide
        n_ent = len(entries_out)
        n_ver = sum(1 for x in entries_out if x.get("verified"))
        counts["entries"] += n_ent
        counts["verified"] += n_ver
        counts["unverified"] += n_ent - n_ver
        for x in entries_out:
            mk = x.get("match", "?")
            counts["by_match"][mk] = counts["by_match"].get(mk, 0) + 1

        slides_out.append({
            "slide": i,
            "id": sl.get("id", "S%02d" % i),
            "role": sl.get("role"),
            "title": sl.get("title", ""),
            "claim_type": sl.get("claim_type", ""),
            "figure_or_table": (sl.get("figure") or sl.get("table") or {}).get("label"),
            "evidence": entries_out,
            "numbers_on_slide": slide_nums,
            "unverified_numbers": unverified_nums,
            "numbers_ok": not unverified_nums,
            "evidence_ok": (n_ent > 0 and n_ver == n_ent),
            "n_entries": n_ent,
            "n_verified": n_ver,
        })

    result = {
        "schema_version": "p2s-evidence-map/v1",
        "case_id": spec.get("case_id"),
        "paper": paper_path,
        "n_slides": len(slides_out),
        "captions_in_paper": [{"label": c["label"], "page": c["page"]} for c in captions],
        "counts": counts,
        "all_verified": counts["unverified"] == 0,
        "slides": slides_out,
    }
    if extra:
        result.update(extra)
    return result


def evidence_map_markdown(em: dict, spec: dict) -> str:
    lines = ["# Page-level evidence map", ""]
    lines.append("- case_id: `%s`" % em.get("case_id"))
    lines.append("- paper: `%s`" % em.get("paper"))
    c = em.get("counts", {})
    lines.append("- evidence entries: %d, verified: %d, unverified: %d" % (
        c.get("entries", 0), c.get("verified", 0), c.get("unverified", 0)))
    lines.append("- all evidence verified: **%s**" % ("yes" if em.get("all_verified") else "NO - see unverified rows"))
    lines.append("")
    lines.append("| # | Slide claim | Type | Source ref | Page | Match | Status |")
    lines.append("|---|---|---|---|---|---|---|")
    for s in em.get("slides", []):
        for j, e in enumerate(s.get("evidence", [])):
            title = (s["title"] or "").replace("|", "\\|")[:70] + ("..." if len(s["title"] or "") > 70 else "")
            quote = re.sub(r"\s+", " ", e.get("quote") or "")[:160].replace("|", "\\|")
            status = "verified" if e.get("verified") else "**UNVERIFIED**"
            lines.append("| %d%s | %s | %s | %s | %s | %s | %s |" % (
                s["slide"], "" if j == 0 else " ", title if j == 0 else "", e.get("type", ""),
                e.get("ref", "") or e.get("section", ""), e.get("matched_page") or e.get("page") or "",
                e.get("match", ""), status))
    lines.append("")
    lines.append("## Quotes and numbers per slide")
    lines.append("")
    for s in em.get("slides", []):
        lines.append("### Slide %d - %s" % (s["slide"], s["title"]))
        for e in s.get("evidence", []):
            q = e.get("quote") or "(reference only)"
            lines.append("- [%s] %s | p.%s | %s | match=%s | confidence=%s | %s" % (
                e.get("type"), e.get("ref") or e.get("section"), e.get("matched_page") or e.get("page"),
                e.get("match"), e.get("score"), e.get("confidence", "high"),
                "verified" if e.get("verified") else "UNVERIFIED"))
            lines.append("  > %s" % q.replace("\n", " "))
            if e.get("supports"):
                lines.append("  - supports: %s" % e["supports"])
            if e.get("caveat"):
                lines.append("  - caveat: %s" % e["caveat"])
        if s.get("unverified_numbers"):
            lines.append("- **numbers not found in paper**: " + ", ".join(
                x["value"] for x in s["unverified_numbers"]))
        lines.append("")
    return "\n".join(lines)


def check_spec_content(spec: dict, page_texts: list[str]) -> dict:
    """Fast content lint for a hand-edited spec: quote verification + number traceability.

    Used by ``p2s.py spec-check`` so an agent can iterate on slide_spec.json
    without a full build / render cycle.
    """
    full_text = norm_ws("\n".join(page_texts or []))
    nums = paper_numbers(full_text)
    n_entries = n_quotes = n_verified = 0
    bad_quotes, bad_nums, no_evidence = [], [], []
    for i, sl in enumerate(spec.get("slides") or [], 1):
        for e in sl.get("evidence") or []:
            n_entries += 1
            q = e.get("quote") or ""
            if not q:
                continue
            n_quotes += 1
            v = verify_quote(q, page_texts, full_text)
            if v["verified"]:
                n_verified += 1
            else:
                bad_quotes.append({"slide": i, "ref": e.get("ref") or e.get("section") or "",
                                   "match": v["match"], "score": v["score"], "quote": norm_ws(q)[:160]})
        for x in _slide_number_issues(sl, nums):
            bad_nums.append({"slide": i, "value": x["value"]})
        if not sl.get("evidence"):
            no_evidence.append(i)
    return {
        "checked": True,
        "quotes": {"entries": n_entries, "quotes": n_quotes, "verified": n_verified,
                   "unverified": len(bad_quotes)},
        "unverified_quotes": bad_quotes,
        "unverified_numbers": bad_nums,
        "slides_without_evidence": no_evidence,
    }
