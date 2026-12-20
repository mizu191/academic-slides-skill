#!/usr/bin/env python3
"""final_check.py -- 交付前终检 result.json、契约镜像和真实产物。

用法: python3 final_check.py <result.json> [output_dir] [case.json]
输出 <output_dir>/final_check.json；任一硬检查失败退出 1。成功稿必须有真实 PDF 和逐页 PNG。
"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

STANDARD_FIELDS = ["case_id", "status", "deck", "pages", "evidence_map", "rendering",
                   "versions", "change_log", "sources", "uncertainty", "limitations"]


def _resolve(out_dir, value):
    if not isinstance(value, str) or not value:
        return None
    return value if os.path.isabs(value) else os.path.join(out_dir, value)


def _contract_paths(node, prefix=""):
    """支持字段->类型映射、JSON Schema properties 及字段描述列表。"""
    paths = []
    if isinstance(node, dict):
        if isinstance(node.get("properties"), dict):
            for key, spec in node["properties"].items():
                child = prefix + "." + key if prefix else key
                paths.extend(_contract_paths(spec, child) or [child])
            return paths
        if "type" in node and not isinstance(node.get("type"), (dict, list)):
            return [prefix] if prefix else []
        for key, spec in node.items():
            if key in ("description", "title", "$schema", "required", "additionalProperties"):
                continue
            child = prefix + "." + key if prefix else key
            nested = _contract_paths(spec, child)
            paths.extend(nested if nested else [child])
    elif isinstance(node, list):
        for item in node:
            if isinstance(item, str):
                paths.append(prefix + "." + item if prefix else item)
            elif isinstance(item, dict) and item.get("name"):
                key = item["name"]
                paths.append(prefix + "." + key if prefix else key)
    return paths


def _get_path(obj, path):
    cur = obj
    for part in path.split("."):
        if not isinstance(cur, dict) or part not in cur:
            return False, None
        cur = cur[part]
    return True, cur


def _find_key(obj, key):
    if isinstance(obj, dict):
        if key in obj:
            return obj[key]
        for value in obj.values():
            found = _find_key(value, key)
            if found is not None:
                return found
    elif isinstance(obj, list):
        for value in obj:
            found = _find_key(value, key)
            if found is not None:
                return found
    return None


def _text_norm(value):
    return re.sub(r"\s+", " ", value or "").strip()


def _pptx_payload(path):
    slides, notes = {}, {}
    try:
        with zipfile.ZipFile(path) as archive:
            for name in archive.namelist():
                match = re.fullmatch(r"ppt/slides/slide(\d+)\.xml", name)
                note_match = re.fullmatch(r"ppt/notesSlides/notesSlide(\d+)\.xml", name)
                if not match and not note_match:
                    continue
                root = ET.fromstring(archive.read(name))
                text = _text_norm(" ".join(el.text or "" for el in root.iter()
                                           if el.tag.endswith("}t")))
                if match:
                    slides[int(match.group(1))] = text
                else:
                    notes[int(note_match.group(1))] = text
    except Exception:
        pass
    return slides, notes


def _template_parts_unchanged(source, deck):
    prefixes = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/")
    try:
        with zipfile.ZipFile(source) as before, zipfile.ZipFile(deck) as after:
            names = [n for n in before.namelist() if n.startswith(prefixes) and not n.endswith("/")]
            return bool(names) and all(n in after.namelist() and before.read(n) == after.read(n) for n in names)
    except Exception:
        return False


def _valid_pdf(path):
    try:
        with open(path, "rb") as handle:
            return handle.read(5) == b"%PDF-"
    except Exception:
        return False


def _valid_png(path):
    try:
        with open(path, "rb") as handle:
            return handle.read(8) == b"\x89PNG\r\n\x1a\n"
    except Exception:
        return False


def main(argv):
    if len(argv) < 2:
        print(__doc__, file=sys.stderr)
        return 2
    result_path = argv[1]
    out_dir = argv[2] if len(argv) > 2 else os.path.dirname(os.path.abspath(result_path))
    case_path = argv[3] if len(argv) > 3 else None
    report = {"ok": False, "checks": []}

    def add(name, ok, detail=""):
        report["checks"].append({"check": name, "status": "ok" if ok else "fail", "detail": str(detail)})

    try:
        with open(result_path, "r", encoding="utf-8") as handle:
            result = json.load(handle)
        add("result_valid_json", isinstance(result, dict))
    except Exception as exc:
        result = {}
        add("result_valid_json", False, exc)
    add("case_id_present", bool(result.get("case_id")))
    for field in STANDARD_FIELDS:
        add("field_" + field, field in result)
    add("status_valid", result.get("status") in ("success", "partial", "failed", "stuck"), result.get("status"))

    pages = result.get("pages") if isinstance(result.get("pages"), list) else []
    deck = result.get("deck") if isinstance(result.get("deck"), dict) else {}
    deck_path = _resolve(out_dir, deck.get("path") or "deck.pptx")
    deck_ok = False
    actual_slides = 0
    try:
        with zipfile.ZipFile(deck_path) as archive:
            slide_names = [n for n in archive.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)]
            actual_slides = len(slide_names)
            deck_ok = actual_slides > 0 and "ppt/presentation.xml" in archive.namelist()
    except Exception:
        pass
    add("editable_pptx_valid", deck_ok, deck_path)
    add("page_indices_contiguous", [p.get("index") for p in pages] == list(range(1, len(pages) + 1)))
    add("result_pptx_page_count", actual_slides == len(pages), "pptx=%d result=%d" % (actual_slides, len(pages)))
    add("deck_page_count", deck.get("pages") == actual_slides, "deck=%s pptx=%d" % (deck.get("pages"), actual_slides))
    add("pages_have_claim_title_notes", all(p.get("title") and p.get("claim") and p.get("speaker_notes") for p in pages))
    add("bullets_within_limit", all(len(p.get("bullets", []) or []) <= 5 for p in pages))
    slide_payload, notes_payload = _pptx_payload(deck_path)
    missing_content, missing_notes = [], []
    for page in pages:
        index = page.get("index")
        actual = slide_payload.get(index, "")
        required = [page.get("title"), page.get("claim")] + list(page.get("bullets", []) or [])
        required += [f.get("caption") for f in page.get("figures", []) or [] if f.get("caption")]
        table = page.get("table") or {}
        required += list(table.get("headers", []) or [])
        for row in table.get("rows", []) or []:
            required += [str(cell) for cell in row]
        absent = [_text_norm(str(text)) for text in required if text and _text_norm(str(text)) not in actual]
        if absent:
            missing_content.append({"page": index, "missing": absent[:10]})
        note = _text_norm(page.get("speaker_notes"))
        note_candidates = [notes_payload.get(index, "")] + list(notes_payload.values())
        if note and not any(note in candidate for candidate in note_candidates):
            missing_notes.append(index)
    add("pptx_visible_content_matches_result", not missing_content, missing_content)
    add("speaker_notes_embedded", not missing_notes, missing_notes)
    add("no_unresolved_contract", not result.get("contract_unresolved"), result.get("contract_unresolved", []))
    fidelity = {}
    fidelity_path = os.path.join(out_dir, "fidelity_report.json")
    if os.path.isfile(fidelity_path):
        try:
            with open(fidelity_path, "r", encoding="utf-8") as handle:
                fidelity = json.load(handle)
            add("fidelity_report_present", True)
        except Exception as exc:
            add("fidelity_report_present", False, exc)
    else:
        add("fidelity_report_present", False, fidelity_path)
    add("literal_evidence_and_numbers_pass", fidelity.get("quote_failure_count") == 0 and fidelity.get("number_failure_count") == 0,
        {"quotes": fidelity.get("quote_failure_count"), "numbers": fidelity.get("number_failure_count")})
    emap = result.get("evidence_map") if isinstance(result.get("evidence_map"), list) else []
    covered = {e.get("page") for e in emap}
    required_pages = [p.get("index") for p in pages if p.get("role") not in ("title", "references", "outline", "agenda")]
    add("evidence_covers_pages", all(i in covered for i in required_pages), [i for i in required_pages if i not in covered])
    add("evidence_has_source_quote", all(e.get("source_ref") and e.get("quote") for e in emap))
    for page in pages:
        for fig in page.get("figures", []) or []:
            path = _resolve(out_dir, fig.get("path"))
            add("figure_exists_page_%s" % page.get("index"), bool(path and os.path.isfile(path) and os.path.getsize(path) > 0), path)

    rendering = result.get("rendering") if isinstance(result.get("rendering"), dict) else {}
    pdf_path = _resolve(out_dir, rendering.get("pdf") or "deck.pdf")
    add("real_pdf_exists", bool(pdf_path and _valid_pdf(pdf_path)), pdf_path)
    previews = rendering.get("previews") if isinstance(rendering.get("previews"), list) else []
    preview_paths = [_resolve(out_dir, p) for p in previews]
    add("all_previews_real_png", len(preview_paths) == actual_slides and all(p and _valid_png(p) for p in preview_paths),
        "declared=%d valid=%d slides=%d" % (len(preview_paths), sum(bool(p and _valid_png(p)) for p in preview_paths), actual_slides))

    case = {}
    if case_path and os.path.exists(case_path):
        try:
            with open(case_path, "r", encoding="utf-8") as handle:
                case = json.load(handle)
            expected_id = case.get("case_id")
            add("case_id_matches_input", not expected_id or result.get("case_id") == expected_id)
            expected_count = _find_key(case.get("constraints", case), "slide_count")
            if expected_count is None:
                expected_count = _find_key(case.get("constraints", case), "page_count")
            if isinstance(expected_count, int):
                add("case_slide_count_matches", actual_slides == expected_count, "expected=%d actual=%d" % (expected_count, actual_slides))
            contract = case.get("output_contract") or case.get("result_schema") or case.get("expected_outputs") or case.get("outputs") or {}
            paths = _contract_paths(contract)
            missing = []
            for path in paths:
                exists, value = _get_path(result, path)
                if not exists or value is None:
                    missing.append(path)
            add("contract_fields_recursively_mirrored", not missing, missing)
            source_deck = None
            for key in ("starting_deck_pptx", "starting_deck", "source_deck", "existing_deck",
                        "template_pptx", "template", "master", "layout_template"):
                candidate = _find_key(case, key)
                if isinstance(candidate, str) and candidate.lower().endswith(".pptx") and os.path.isfile(candidate):
                    source_deck = candidate
                    break
            if source_deck:
                add("master_layout_theme_preserved", _template_parts_unchanged(source_deck, deck_path), source_deck)
            else:
                add("master_layout_theme_preserved", True, "案例未提供可定位的模板/起始稿")
        except Exception as exc:
            add("case_contract_readable", False, exc)
    else:
        add("case_contract_readable", False, "必须提供 /input/case.json 才能核验契约")
    run_log = _resolve(out_dir, result.get("run_log") or "run.log")
    add("run_log_exists", bool(run_log and os.path.isfile(run_log) and os.path.getsize(run_log) > 0), run_log)
    if result.get("status") != "success":
        add("partial_has_limits", bool(result.get("uncertainty") or result.get("limitations")))
    report["ok"] = all(c["status"] == "ok" for c in report["checks"])
    report["fail_count"] = sum(c["status"] != "ok" for c in report["checks"])
    output = os.path.join(out_dir, "final_check.json")
    with open(output, "w", encoding="utf-8") as handle:
        json.dump(report, handle, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": report["ok"], "fail_count": report["fail_count"], "report": output,
                      "fails": [c for c in report["checks"] if c["status"] != "ok"]}, ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
