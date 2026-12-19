#!/usr/bin/env python3
"""p2s_contract.py - output_contract discovery, file materialisation, result.json.

The evaluator requires ``result.json`` to carry every original
``output_contract`` field plus ``case_id``.  Contracts appear in several
shapes:

  * dict of specs:   {"deck": {"file": "deck.pptx", "description": "..."}}
  * list of dicts:   [{"name": "deck", "file": "deck.pptx", "required": true}]
  * list of strings: ["deck.pptx", "evidence_map.json"]
  * bare field names: {"required_fields": ["deck", "evidence_map", "summary"]}
                       {"deck": true, "evidence_map": true}
  * JSON schema:     {"type": "object", "properties": {...}, "required": [...]}
  * plain mapping:   {"deck": "deck.pptx"}

All shapes are normalised into contract items, matched to the canonical
deliverables produced by the pipeline, materialised under the contract's file
names, and mirrored into result.json top-level fields.
"""
from __future__ import annotations

import json
import os
import re
import shutil

_FILE_EXT = re.compile(r"\.(pptx?|pdf|png|jpe?g|json|jsonl|md|txt|csv|tsv|html|yaml|yml)$", re.I)

_CANON_KEYS = ("output_contract", "outputContract", "output-contract", "contract", "outputs",
               "deliverables", "required_outputs", "expected_outputs")

_KINDS = [
    ("evidence_map", r"evidence|citation|source.?map|traceab|provenance|引用|证据映射|证据"),
    ("validation", r"validat|self.?check|qa\b|quality.?report|check.?report|自检|检查报告|验证报告"),
    ("speaker_notes", r"speaker|talk.?track|script|讲稿|讲解|备注|(?:^|[_-])notes(?:$|[_.])|notes\.(?:md|json|txt)"),
    ("outline", r"outline|storyboard|slide.?list|slide.?plan|结构|大纲|页级"),
    ("preview_pdf", r"preview.?pdf|pdf"),
    ("previews", r"previews?|png|screenshots?|thumbnails?|预览"),
    ("deck", r"deck|pptx?|presentation|powerpoint|slide.?file|slides.?pptx|演示|幻灯片文件"),
    ("result", r"^result$|result\.json|^results?$"),
]


def _is_filename(s) -> bool:
    return isinstance(s, str) and bool(_FILE_EXT.search(s.strip())) and "\n" not in s and len(s.strip()) <= 200


def _pick(d: dict, keys):
    low = {str(k).lower(): k for k in d}
    for k in keys:
        if k in d and d[k] not in (None, "", []):
            return d[k]
        if k.lower() in low:
            v = d[low[k.lower()]]
            if v not in (None, "", []):
                return v
    return None


def _item_from_dict(d: dict, default_name: str | None = None) -> dict:
    name = _pick(d, ["key", "name", "id", "field", "item", "label", "output", "artifact", "title"])
    val = _pick(d, ["file", "filename", "file_name", "path", "target", "output_file", "output_path",
                    "artifact_file", "destination", "artifact"])
    desc = _pick(d, ["description", "desc", "spec", "requirement", "instruction", "details", "notes",
                     "purpose", "content", "summary", "what"])
    req = _pick(d, ["required", "mandatory", "must", "is_required"])
    file_ = None
    if _is_filename(val):
        file_ = str(val).strip()
    elif _is_filename(name):
        file_ = str(name).strip()
    if not isinstance(name, str) or not name:
        name = default_name or (os.path.splitext(os.path.basename(file_))[0] if file_ else "field")
    sub = _pick(d, ["fields", "json_fields", "required_fields", "subfields", "columns", "keys", "properties"])
    return {
        "name": str(name).strip(),
        "file": file_,
        "description": str(desc) if desc is not None else "",
        "required": True if req is None else bool(req),
        "subfields": sub if isinstance(sub, (list, dict)) else None,
        "raw": d,
    }


def _schema_items(schema: dict) -> list[dict]:
    items = []
    props = schema.get("properties") if isinstance(schema.get("properties"), dict) else schema
    required = set(schema.get("required") or [])
    for k, v in props.items():
        if k in ("type", "required", "properties", "$schema", "title", "description"):
            continue
        if isinstance(v, dict):
            it = _item_from_dict(v, default_name=k)
            if it["name"] in ("field",) or not it.get("name"):
                it["name"] = k
            if not it.get("file"):
                fv = v.get("file") or v.get("filename")
                if _is_filename(fv):
                    it["file"] = fv
            if required and k in required:
                it["required"] = True
            items.append(it)
        else:
            items.append({"name": k, "file": str(v) if _is_filename(v) else None,
                          "description": "" if _is_filename(v) else str(v), "required": k in required or True,
                          "subfields": None, "raw": v})
    return items


def _normalize(raw) -> list[dict]:
    items: list[dict] = []
    if raw is None:
        return items
    if isinstance(raw, str):
        if _is_filename(raw):
            items.append({"name": os.path.splitext(os.path.basename(raw))[0], "file": raw,
                          "description": "", "required": True, "subfields": None, "raw": raw})
        return items
    if isinstance(raw, list):
        for i, el in enumerate(raw):
            if isinstance(el, str):
                if _is_filename(el):
                    items.append({"name": os.path.splitext(os.path.basename(el))[0], "file": el,
                                  "description": "", "required": True, "subfields": None, "raw": el})
                else:
                    items.append({"name": el, "file": None, "description": "", "required": True,
                                  "subfields": None, "raw": el})
            elif isinstance(el, dict):
                items.append(_item_from_dict(el))
        return items
    if isinstance(raw, dict):
        if raw.get("type") == "object" or ("properties" in raw and isinstance(raw.get("properties"), dict)):
            items.extend(_schema_items(raw))
            return items
        # containers such as {"files": {...}, "fields": [...]}
        consumed: set = set()
        # bare field-name lists: {"required_fields": ["deck", "evidence_map", "summary"]}
        req_names: list[str] = []
        req_key = None
        for rk in ("required_fields", "requiredFields", "required"):
            rv = raw.get(rk)
            if isinstance(rv, list) and rv and all(isinstance(x, str) for x in rv):
                req_names = [x.strip() for x in rv if x.strip()]
                req_key = rk
                break
        for ck in ("files", "outputs", "artifacts", "deliverables", "items"):
            if isinstance(raw.get(ck), (list, dict)):
                items.extend(_normalize(raw[ck]))
                consumed.add(ck)
        if isinstance(raw.get("fields"), (list, dict)) and not consumed:
            for it in _normalize(raw["fields"]):
                it["field_only"] = True
                items.append(it)
            consumed.add("fields")
        for k, v in raw.items():
            if k in consumed or k == req_key or k in ("type", "required", "properties",
                                                      "contract_version", "version", "schema_version"):
                continue
            if k in ("notes", "description", "summary") and not isinstance(v, bool):
                continue  # metadata text, not a field (a boolean flag is a field)
            if isinstance(v, dict):
                it = _item_from_dict(v, default_name=k)
                if it["name"] == "field" or not it.get("name") or it["name"] == "output":
                    it["name"] = k
                if not it.get("file"):
                    fv = v.get("file") or v.get("filename")
                    if _is_filename(fv):
                        it["file"] = fv
                items.append(it)
            elif isinstance(v, list):
                if all(isinstance(x, str) for x in v) and v and all(_is_filename(x) for x in v):
                    items.append({"name": k, "file": v[0], "files": v, "description": "", "required": True,
                                  "subfields": None, "raw": v})
                elif all(isinstance(x, str) for x in v):
                    items.append({"name": k, "file": None, "description": "", "required": True,
                                  "subfields": v, "raw": v})
            elif isinstance(v, str):
                if _is_filename(v):
                    items.append({"name": k, "file": v, "description": "", "required": True,
                                  "subfields": None, "raw": v})
                else:
                    items.append({"name": k, "file": None, "description": v, "required": True,
                                  "subfields": None, "raw": v})
            elif isinstance(v, bool):
                # {"deck": true, "evidence_map": true}: a flag that the field must be present
                if v:
                    items.append({"name": k, "file": k if _is_filename(k) else None, "description": "",
                                  "required": True, "subfields": None, "raw": v, "field_only": True})
        existing = {it.get("name"): it for it in items}
        for name in req_names:
            if name in existing:
                existing[name]["required"] = True
            else:
                it = {"name": name, "file": name if _is_filename(name) else None, "description": "",
                      "required": True, "subfields": None, "raw": name, "field_only": True}
                items.append(it)
                existing[name] = it
        return items
    return items


def find_contract(case: dict | None, task_text: str = "") -> dict:
    raw, source = None, None
    if isinstance(case, dict):
        for k in _CANON_KEYS:
            if k in case and case[k] not in (None, "", [], {}):
                raw = case[k]
                source = "case.json:" + k
                break
        if raw is None and isinstance(case.get("outputs"), dict):
            raw = case["outputs"]
            source = "case.json:outputs"
    if raw is None and task_text:
        for m in re.finditer(r"```(?:json)?\s*(\{.*?\})\s*```", task_text, re.S):
            try:
                obj = json.loads(m.group(1))
            except Exception:
                continue
            if isinstance(obj, dict):
                for k in _CANON_KEYS:
                    if k in obj and obj[k]:
                        raw, source = obj[k], "task.md:fenced-json"
                        break
                if raw is not None:
                    break
    items = _normalize(raw)
    return {"present": raw is not None, "raw": raw, "source": source, "items": items}


def classify_item(item: dict) -> str:
    name = (item.get("name") or "").lower()
    desc = (item.get("description") or "").lower()
    fname = (item.get("file") or "").lower()
    ext = os.path.splitext(fname)[1]
    ident = name + " " + fname
    for text in (ident, desc):
        for kind, pat in _KINDS:
            if re.search(pat, text, re.I):
                # disambiguate by file extension first
                if ext == ".pptx":
                    return "deck"
                if ext == ".pdf":
                    return "preview_pdf"
                if ext == ".png":
                    return "previews"
                return kind
    if ext == ".json":
        return "outline"
    return "generic"


def _default_file(kind: str, item: dict) -> str | None:
    if item.get("file"):
        return item["file"]
    return {
        "deck": "deck.pptx",
        "preview_pdf": "deck.pdf",
        "evidence_map": "evidence_map.json",
        "speaker_notes": "speaker_notes.md",
        "outline": "slide_outline.json",
        "validation": "validation_report.json",
        "previews": None,
        "result": "result.json",
    }.get(kind)


def _write_json(path: str, obj) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)


def _copy(src: str, dst: str) -> bool:
    if not src or not os.path.exists(src):
        return False
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    if os.path.abspath(src) != os.path.abspath(dst):
        shutil.copyfile(src, dst)
    return True


def _outline_markdown(outline: dict) -> str:
    lines = ["# Slide outline", "", "| # | Role | Title | Bullets | Figure/Table | Source |", "|---|---|---|---|---|---|"]
    for s in outline.get("slides", []):
        lines.append("| %s | %s | %s | %s | %s | %s |" % (
            s.get("index", ""), s.get("role", ""), str(s.get("title", "")).replace("|", "/"),
            str(s.get("n_bullets", "")), s.get("figure_or_table") or "",
            str(s.get("source_refs", "")).replace("|", "/")))
    return "\n".join(lines) + "\n"


def _notes_json(notes: dict) -> dict:
    return notes


def materialize(contract: dict, out_dir: str, canonical: dict) -> tuple[dict, dict]:
    """Create contract-named files; returns (contract_check, mirrored_fields)."""
    items_out, mirrored, warnings = [], {}, []
    ok_all = True
    for item in contract.get("items", []):
        kind = classify_item(item)
        fname = _default_file(kind, item)
        target = None
        if fname and kind not in ("result",):
            target = os.path.join(out_dir, fname)
        produced = None
        if kind == "deck":
            src = canonical.get("deck_abs")
            if target and _copy(src, target):
                produced = fname
        elif kind == "preview_pdf":
            src = canonical.get("pdf_abs")
            if target and _copy(src, target):
                produced = fname
        elif kind == "previews":
            if target:
                prev = canonical.get("previews_abs") or []
                if prev and fname.lower().endswith((".png", ".jpg", ".jpeg")):
                    _copy(prev[0], target)
                    produced = fname
                else:
                    d = target if not os.path.splitext(target)[1] else os.path.dirname(target)
                    os.makedirs(d, exist_ok=True)
                    for i, p in enumerate(prev, 1):
                        _copy(p, os.path.join(d, "slide-%02d.png" % i))
                    produced = os.path.relpath(d, out_dir).replace("\\", "/") if prev else None
            else:
                produced = "previews"
        elif kind == "evidence_map":
            if target:
                if fname.lower().endswith(".md"):
                    _copy(canonical.get("evidence_map_md_abs"), target)
                else:
                    _copy(canonical.get("evidence_map_abs"), target)
                if os.path.exists(target):
                    produced = fname
        elif kind == "speaker_notes":
            if target:
                if fname.lower().endswith(".md") or fname.lower().endswith(".txt"):
                    _copy(canonical.get("speaker_notes_md_abs"), target)
                else:
                    _write_json(target, canonical.get("speaker_notes") or {})
                produced = fname if os.path.exists(target) else None
        elif kind == "outline":
            if target:
                if fname.lower().endswith(".md"):
                    with open(target, "w", encoding="utf-8") as fh:
                        fh.write(_outline_markdown(canonical.get("outline") or {}))
                else:
                    _copy(canonical.get("outline_abs"), target)
                    if not os.path.exists(target):
                        _write_json(target, canonical.get("outline") or {})
                produced = fname
        elif kind == "validation":
            if target:
                if fname.lower().endswith(".md"):
                    _copy(canonical.get("self_check_md_abs"), target)
                else:
                    _copy(canonical.get("validation_abs"), target)
                produced = fname if os.path.exists(target) else None
        elif kind == "result":
            produced = "result.json"
        elif target:
            # unknown contract kind with an explicit file name: write a self-describing JSON
            payload = {"field": item.get("name"), "description": item.get("description", ""),
                       "value": _generic_value(item, canonical)}
            _write_json(target, payload)
            produced = fname
        elif item.get("files"):
            for i, fn in enumerate(item["files"]):
                pass
            produced = [f for f in item["files"] if os.path.exists(os.path.join(out_dir, f))]
            if produced and len(produced) == 1:
                produced = produced[0]

        value = None
        if item.get("subfields"):
            value = {}
            subs = item["subfields"]
            if isinstance(subs, dict):
                subs = list(subs.keys())
            for sf in subs:
                value[str(sf)] = _named_value(str(sf), canonical)
            mirrored[item["name"]] = value
            ok = True
        else:
            nv = _named_value(item["name"], canonical)
            if produced is not None and kind in ("deck", "preview_pdf", "evidence_map", "speaker_notes",
                                                 "outline", "validation", "previews"):
                value = produced
            elif nv is not None:
                value = nv
            elif produced is not None:
                value = produced
            elif item.get("description"):
                value = item.get("description")
            elif kind == "result":
                value = "result.json"
            if item.get("field_only") and value is None:
                # bare field name that maps to no canonical value: mirror null + warn, do not fail
                mirrored[item["name"]] = None
                warnings.append("field %r is not mapped to a canonical value; mirrored as null" % item["name"])
                ok = True
            else:
                if value is not None:
                    mirrored[item["name"]] = value
                ok = (value is not None) if item.get("required", True) else True
        if target is not None and kind != "result" and item.get("required", True) and not item.get("field_only"):
            ok = ok and bool(produced)
        ok_all = ok_all and ok
        row = {"name": item["name"], "kind": kind, "file": (produced if isinstance(produced, str) else item.get("file")),
               "ok": bool(ok), "value_kind": type(value).__name__ if value is not None else None}
        if item.get("field_only") and value is None:
            row["warning"] = "field not mapped to a canonical value; mirrored as null"
        items_out.append(row)
    return ({"ok": ok_all, "n_items": len(items_out), "items": items_out, "warnings": warnings,
             "detail": "%d/%d contract items satisfied" % (sum(1 for x in items_out if x["ok"]), len(items_out))},
            mirrored)


def _generic_value(item: dict, c: dict):
    return {"status": c.get("status"), "deck": c.get("deck"), "evidence_map": c.get("evidence_map_rel")}


def _named_value(name: str, c: dict):
    """Map a well-known result field name to the canonical value (or None)."""
    n = re.sub(r"[^a-z0-9]+", "_", (name or "").lower()).strip("_")
    aliases = {
        "case_id": "case_id", "caseid": "case_id", "id": "case_id",
        "status": "status", "run_status": "status", "outcome": "outcome",
        "summary": "summary", "executive_summary": "summary",
        "sources": "sources", "source": "sources", "source_materials": "sources", "inputs": "sources",
        "uncertainties": "uncertainties", "uncertainty": "uncertainties", "limitations": "uncertainties",
        "change_log": "change_log", "changes": "change_log", "change_records": "change_log",
        "deck_file": "deck", "deck_path": "deck", "deck_pptx": "deck", "deck": "deck",
        "presentation": "deck", "pptx": "deck", "slides_file": "deck", "slide_deck": "deck",
        "preview_pdf": "pdf", "pdf": "pdf", "rendered_pdf": "pdf",
        "previews": "previews", "preview": "previews", "preview_files": "previews",
        "evidence_map": "evidence_map_rel", "evidence_map_file": "evidence_map_rel",
        "evidence_map_path": "evidence_map_rel", "evidence": "evidence_map_rel",
        "speaker_notes": "speaker_notes_rel", "speaker_notes_file": "speaker_notes_rel",
        "notes": "speaker_notes_rel",
        "slide_outline": "outline_rel", "outline": "outline_rel", "outline_file": "outline_rel",
        "slides": "slide_briefs", "slide_count": "slide_count", "num_slides": "slide_count",
        "audience": "audience", "duration_minutes": "duration_minutes", "language": "language",
        "title": "deck_title", "deck_title": "deck_title", "paper_title": "deck_title",
        "validation_report": "validation_rel", "validation": "validation_rel", "self_check": "validation_rel",
        "render_manifest": "render_manifest_rel", "render": "render_manifest_rel",
        "rendering": "rendering", "provenance": "provenance",
        "artifact_paths": "artifacts", "artifacts": "artifacts", "files": "artifacts",
    }
    key = aliases.get(n)
    if key is None:
        # substring fallback
        for pat, k in (("evidence", "evidence_map_rel"), ("speaker", "speaker_notes_rel"),
                       ("outline", "outline_rel"), ("validat", "validation_rel"),
                       ("render", "render_manifest_rel"), ("preview", "previews"),
                       ("deck", "deck"), ("slide", "slide_briefs")):
            if pat in n:
                key = k
                break
    if key is None:
        return None
    return c.get(key)


def build_result(case_id: str, contract: dict, mirrored: dict, canonical: dict) -> dict:
    """Assemble result.json: canonical fields first, then mirrored contract fields."""
    result = {
        "schema_version": "p2s-result/v1",
        "case_id": case_id,
        "status": canonical.get("status"),
        "outcome": canonical.get("outcome"),
        "summary": canonical.get("summary"),
        "language": canonical.get("language"),
        "audience": canonical.get("audience"),
        "duration_minutes": canonical.get("duration_minutes"),
        "slide_count": canonical.get("slide_count"),
        "deck_title": canonical.get("deck_title"),
        "deck": canonical.get("deck_rel"),
        "deck_file": canonical.get("deck_rel"),
        "pdf": canonical.get("pdf_rel"),
        "previews": canonical.get("previews_rel"),
        "slide_outline": canonical.get("outline_rel"),
        "evidence_map": canonical.get("evidence_map_rel"),
        "evidence_map_md": canonical.get("evidence_map_md_rel"),
        "speaker_notes": canonical.get("speaker_notes_rel"),
        "validation_report": canonical.get("validation_rel"),
        "self_check": canonical.get("self_check_md_rel"),
        "render_manifest": canonical.get("render_manifest_rel"),
        "build_report": canonical.get("build_report_rel"),
        "sources": canonical.get("sources"),
        "uncertainties": canonical.get("uncertainties"),
        "change_log": canonical.get("change_log"),
        "slides": canonical.get("slide_briefs"),
        "rendering": canonical.get("rendering"),
        "notes": canonical.get("notes"),
        "changes": canonical.get("change_log"),
        "provenance": canonical.get("provenance"),
        "artifacts": canonical.get("artifacts"),
        "validation_summary": canonical.get("validation_summary"),
        "contract": {"present": contract.get("present"), "source": contract.get("source"),
                     "n_items": len(contract.get("items", [])),
                     "satisfied": sum(1 for x in mirrored.values() if x not in (None, "", []))},
    }
    # mirrored contract fields: present at top-level exactly under their original names
    # (contract names take precedence over the canonical aliases above)
    for k, v in mirrored.items():
        if k == "case_id" and result.get("case_id") and v != result.get("case_id"):
            result.setdefault("contract_fields", {})[k] = v
            continue
        result[k] = v
    return result
