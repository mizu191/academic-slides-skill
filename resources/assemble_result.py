#!/usr/bin/env python3
"""assemble_result.py -- 从真实中间产物自动组装 result.json 与 page_audit.json。

用法:
  python3 assemble_result.py CASE_JSON PLAN_JSON OUTPUT_DIR
      [--overrides contract_overrides.json] [--force-status partial]
      [--extra-limitation TEXT]

不生成论文内容，不猜测科学事实。契约字段按名称映射到已生成产物；无法映射的字段保留
null 并列入 uncertainty，可用 overrides JSON 显式提供后重跑。
"""
import argparse
import copy
import datetime
import glob
import json
import os
import re


def load_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except Exception:
        return copy.deepcopy(default)


def dump_json(path, value):
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(value, handle, ensure_ascii=False, indent=2)


def rel(path, out_dir):
    if not path:
        return path
    try:
        return os.path.relpath(path, out_dir).replace(os.sep, "/")
    except Exception:
        return path


def norm_key(value):
    return re.sub(r"[^a-z0-9]", "", (value or "").lower())


def deep_merge(base, overlay):
    if not isinstance(overlay, dict):
        return overlay
    result = dict(base or {})
    for key, value in overlay.items():
        result[key] = deep_merge(result.get(key), value) if isinstance(value, dict) else value
    return result


def contract_skeleton(spec):
    if isinstance(spec, dict):
        if "const" in spec:
            return spec["const"]
        if isinstance(spec.get("properties"), dict):
            return {k: contract_skeleton(v) for k, v in spec["properties"].items()}
        if spec.get("type") == "object":
            return {}
        if spec.get("type") == "array":
            return []
        return None
    return None


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("case")
    parser.add_argument("plan")
    parser.add_argument("output")
    parser.add_argument("--overrides")
    parser.add_argument("--force-status", choices=["success", "partial", "failed", "stuck"])
    parser.add_argument("--extra-limitation", action="append", default=[])
    args = parser.parse_args()
    out = os.path.abspath(args.output)
    case, plan = load_json(args.case, {}), load_json(args.plan, {})
    manifest = load_json(os.path.join(out, "manifest.json"), {})
    rendering_raw = load_json(os.path.join(out, "render", "render_manifest.json"), {})
    fidelity = load_json(os.path.join(out, "fidelity_report.json"), {})
    inventory = load_json(os.path.join(out, "case_inventory.json"), {})
    constraints = case.get("constraints", {}) if isinstance(case, dict) else {}
    pages = []
    evidence_map = []
    fidelity_pages = {p.get("index"): p for p in fidelity.get("pages", [])}
    for page in plan.get("deck", []):
        item = {k: copy.deepcopy(v) for k, v in page.items() if k not in ("figure", "table")}
        figures = []
        if page.get("figure"):
            fig = copy.deepcopy(page["figure"])
            figure_path = fig.get("path")
            provenance = os.path.splitext(figure_path)[0] + ".provenance.json" if figure_path else None
            if provenance and os.path.isfile(provenance):
                fig["provenance"] = rel(provenance, out)
            fig["path"] = rel(figure_path, out)
            figures.append(fig)
        item["figures"] = figures
        if page.get("table"):
            item["table"] = copy.deepcopy(page["table"])
        pages.append(item)
        quote_results = fidelity_pages.get(page.get("index"), {}).get("quotes", [])
        for ev in page.get("evidence", []) or []:
            matched = next((q for q in quote_results if q.get("ref") == ev.get("ref") and
                            (not q.get("quote") or q.get("quote")[:40] in ev.get("quote", ""))), None)
            evidence_map.append({"page": page.get("index"), "claim": page.get("claim"),
                "source_type": ev.get("type"), "source_ref": ev.get("ref"), "quote": ev.get("quote"),
                "paper_page": ev.get("paper_page"), "verified": bool(matched and matched.get("found"))})
    slide_count = manifest.get("slide_count", len(pages))
    deck = {"path": "deck.pptx", "pages": slide_count, "audience": plan.get("audience") or constraints.get("audience"),
            "minutes": plan.get("minutes") or constraints.get("minutes"), "title": plan.get("title"),
            "language": plan.get("language") or constraints.get("language"), "mode": manifest.get("mode"),
            "template": plan.get("template_pptx"), "starting_deck": plan.get("starting_deck_pptx")}
    rendering = {"ok": bool(rendering_raw.get("ok")), "pdf": "deck.pdf",
                 "previews": [str(p).replace(os.sep, "/") for p in rendering_raw.get("previews", [])],
                 "template": plan.get("template_pptx") or plan.get("starting_deck_pptx"),
                 "fonts_used": rendering_raw.get("fonts_used", []), "missing_fonts": rendering_raw.get("missing_fonts", []),
                 "checks": rendering_raw.get("checks", []), "errors": rendering_raw.get("errors", [])}
    versions = []
    for path in sorted(glob.glob(os.path.join(out, "deck_v*.pptx"))):
        versions.append({"file": os.path.basename(path), "note": "pipeline checkpoint", "status": "superseded"})
    if os.path.isfile(os.path.join(out, "deck.pptx")):
        versions.append({"file": "deck.pptx", "note": "final deliverable", "status": "deliverable"})
    changes = load_json(os.path.join(out, "change_log.json"), [])
    if not isinstance(changes, list):
        changes = []
    uncertainty, limitations = [], []
    for failure in fidelity.get("quote_failures", []):
        uncertainty.append("证据短引未逐字命中: page=%s ref=%s quote=%s" % (failure.get("page"), failure.get("ref"), failure.get("quote")))
    for failure in fidelity.get("number_failures", []):
        uncertainty.append("可见数字未在来源逐字命中: page=%s number=%s" % (failure.get("page"), failure.get("number")))
    for warning in rendering.get("checks", []):
        if warning.get("status") != "ok":
            uncertainty.append("渲染检查 %s: %s" % (warning.get("check"), warning.get("detail")))
    for error in rendering.get("errors", []):
        limitations.append("渲染: " + str(error))
    if rendering.get("missing_fonts"):
        uncertainty.append("渲染环境缺字体: " + ", ".join(rendering["missing_fonts"]))
    limitations.extend(args.extra_limitation)
    quote_failures = fidelity.get("quote_failure_count", len(fidelity.get("quote_failures", [])) or 0)
    number_failures = fidelity.get("number_failure_count", len(fidelity.get("number_failures", [])) or 0)
    core_ok = bool(manifest.get("ok") and rendering.get("ok") and not rendering.get("missing_fonts") and quote_failures == 0 and number_failures == 0 and
                   pages and all(p.get("speaker_notes") for p in pages))
    status = args.force_status or ("success" if core_ok else "partial")
    metrics = {"pages": len(pages), "pptx_pages": slide_count, "evidence_items": len(evidence_map),
               "verified_quotes": sum(1 for e in evidence_map if e["verified"]),
               "quote_failures": quote_failures, "number_failures": number_failures,
               "pages_with_notes": sum(bool(p.get("speaker_notes")) for p in pages),
               "figures": sum(len(p.get("figures", [])) for p in pages),
               "editable_tables": sum(bool(p.get("table")) for p in pages),
               "render_warnings": sum(c.get("status") != "ok" for c in rendering["checks"])}
    page_audit = [{"page": p.get("index"), "role": p.get("role"), "title": p.get("title"),
                   "claim": p.get("claim"), "evidence": [e for e in evidence_map if e["page"] == p.get("index")],
                   "figures": p.get("figures", []), "has_notes": bool(p.get("speaker_notes"))} for p in pages]
    dump_json(os.path.join(out, "page_audit.json"), {"case_id": case.get("case_id") or case.get("id"), "pages": page_audit,
                                                     "quality_metrics": metrics})
    artifacts = []
    for name in ("deck.pptx", "deck.pdf", "result.json", "manifest.json", "page_audit.json", "fidelity_report.json",
                 "final_check.json", "case_inventory.json", "run.log", "change_log.json"):
        if os.path.isfile(os.path.join(out, name)):
            artifacts.append(name)
    artifacts.extend(rendering["previews"])
    sources = [i.get("path") for i in inventory.get("input_files", []) if i.get("path")]
    if not sources:
        sources = [args.case]
    result = {"case_id": case.get("case_id") or case.get("id"), "status": status, "deck": deck, "pages": pages,
              "evidence_map": evidence_map, "rendering": rendering, "versions": versions,
              "diff": manifest.get("diff", []), "change_log": changes, "run_log": "run.log", "sources": sources,
              "uncertainty": uncertainty, "limitations": limitations, "page_audit": "page_audit.json",
              "quality_metrics": metrics, "artifacts": sorted(set(artifacts))}
    context = {"case_id": result["case_id"], "status": status, "outcome": status, "deck": deck,
               "deck_path": "deck.pptx", "pptx_path": "deck.pptx", "presentation_path": "deck.pptx",
               "pdf_path": "deck.pdf", "pages": pages, "slides": pages, "evidence_map": evidence_map,
               "evidence": evidence_map, "rendering": rendering, "render_record": rendering,
               "previews": rendering["previews"], "versions": versions, "diff": manifest.get("diff", []),
               "change_log": changes, "changes": changes, "run_log": "run.log", "sources": sources,
               "uncertainty": uncertainty, "limitations": limitations, "quality_metrics": metrics,
               "page_audit": page_audit, "artifacts": result["artifacts"], "editable_artifacts": ["deck.pptx"],
               "title": deck["title"], "audience": deck["audience"], "minutes": deck["minutes"],
               "language": deck["language"], "slide_count": slide_count, "page_count": slide_count,
               "template": rendering["template"], "fonts": rendering["fonts_used"],
               "missing_fonts": rendering["missing_fonts"], "main_result": deck}
    aliases = {"presentation": "deck", "editabledeck": "deck", "deckfile": "deck_path",
               "editablefile": "deck_path", "outputpptx": "deck_path", "exportpdf": "pdf_path",
               "renderedpages": "previews", "previewimages": "previews", "sourcemapping": "evidence_map",
               "citations": "evidence_map", "versionrecord": "versions", "changerecords": "change_log",
               "logs": "run_log", "logpath": "run_log", "errors": "limitations", "limits": "limitations",
               "audit": "page_audit", "quality": "quality_metrics", "outputfiles": "artifacts",
               "files": "artifacts", "completion": "status", "id": "case_id", "renderrecord": "rendering"}
    unresolved = []

    def resolve(spec, key, full_path):
        normalized = norm_key(key)
        lookup = {norm_key(k): v for k, v in context.items()}
        target = aliases.get(normalized, key)
        value = lookup.get(norm_key(target), lookup.get(normalized))
        if isinstance(spec, dict) and isinstance(spec.get("properties"), dict):
            obj = {}
            for child_key, child_spec in spec["properties"].items():
                child_path = full_path + "." + child_key if full_path else child_key
                obj[child_key] = resolve(child_spec, child_key, child_path)
            return obj
        if isinstance(spec, dict) and "type" not in spec:
            child_keys = [k for k in spec if k not in ("description", "title", "$schema", "required", "additionalProperties", "default")]
            if child_keys:
                return {child: resolve(spec[child], child, full_path + "." + child if full_path else child)
                        for child in child_keys}
        if value is None:
            if isinstance(spec, dict) and "default" in spec:
                return spec["default"]
            unresolved.append(full_path)
            return contract_skeleton(spec)
        kind = spec.get("type") if isinstance(spec, dict) else spec
        if kind in ("string", "str") and isinstance(value, (dict, list)):
            if norm_key(target) in ("deck", "mainresult"):
                return "deck.pptx"
            return json.dumps(value, ensure_ascii=False)
        if kind in ("integer", "int", "number") and isinstance(value, (int, float)):
            return value
        return copy.deepcopy(value)

    contract = case.get("output_contract") or case.get("result_schema") or case.get("expected_outputs") or case.get("outputs") or {}
    if isinstance(contract, dict):
        if isinstance(contract.get("properties"), dict):
            contract_values = resolve(contract, "result", "")
        else:
            contract_values = {}
            for key, spec in contract.items():
                if key in ("description", "title", "$schema", "required", "additionalProperties"):
                    continue
                contract_values[key] = resolve(spec, key, key)
        result = deep_merge(result, contract_values)
    elif isinstance(contract, list):
        values = {}
        for item in contract:
            key = item if isinstance(item, str) else item.get("name") if isinstance(item, dict) else None
            if key:
                values[key] = resolve(item if isinstance(item, dict) else {}, key, key)
        result = deep_merge(result, values)
    if unresolved:
        result["uncertainty"] = list(result.get("uncertainty", [])) + ["契约字段需人工映射: " + p for p in unresolved]
        result["contract_unresolved"] = unresolved
        if not args.force_status:
            result["status"] = "partial"
    if args.overrides:
        overrides = load_json(args.overrides, {})
        override_paths = []
        def collect_paths(obj, prefix=""):
            for k, v in obj.items():
                path = prefix + "." + k if prefix else k
                if isinstance(v, dict):
                    collect_paths(v, path)
                else:
                    override_paths.append(path)
        collect_paths(overrides)
        result = deep_merge(result, overrides)
        remaining = [p for p in unresolved if not any(p == op or p.startswith(op + ".") or op.startswith(p + ".") for op in override_paths)]
        result["uncertainty"] = [u for u in result.get("uncertainty", []) if not str(u).startswith("契约字段需人工映射:")]
        if remaining:
            result["uncertainty"] += ["契约字段需人工映射: " + p for p in remaining]
            result["contract_unresolved"] = remaining
        else:
            result.pop("contract_unresolved", None)
            if core_ok and not args.force_status:
                result["status"] = "success"
        result["change_log"] = list(result.get("change_log", [])) + [{"step": "contract_overrides", "what": args.overrides,
            "why": "explicit semantic mapping for case-specific output_contract", "file": args.overrides}]
    result["case_id"] = case.get("case_id") or case.get("id")
    if args.force_status:
        result["status"] = args.force_status
    def sync_status(obj):
        if isinstance(obj, dict):
            for key, value in list(obj.items()):
                if norm_key(key) in ("status", "outcome") and isinstance(value, str) and value in ("success", "partial", "failed", "stuck"):
                    obj[key] = result["status"]
                else:
                    sync_status(value)
        elif isinstance(obj, list):
            for value in obj:
                sync_status(value)
    sync_status(result)
    dump_json(os.path.join(out, "result.json"), result)
    print(json.dumps({"ok": True, "status": result.get("status"), "unresolved_contract": unresolved,
                      "pages": len(pages), "evidence": len(evidence_map), "result": os.path.join(out, "result.json")}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
