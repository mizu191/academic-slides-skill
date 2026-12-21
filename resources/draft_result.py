#!/usr/bin/env python3
"""draft_result.py -- 由真实产物生成 result.json 草稿，供作者复核后定稿。

用法: python3 draft_result.py /input/case.json /app/work/plan.json /app/output [--force]

读取 manifest.json、render/render_manifest.json、fidelity_report.json、case_inventory.json、
deck_v*.pptx 与 change_log.json，自动派生 pages / evidence_map / rendering / versions /
diff / run_log / sources，并递归镜像 output_contract。不会编造论文内容；映射不到的契约字段
保持 null 并写入 uncertainty，由作者补齐。已存在的 result.json 默认不覆盖。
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


def norm_key(value):
    return re.sub(r"[^a-z0-9]", "", (value or "").lower())


def rel(path, out_dir):
    try:
        return os.path.relpath(path, out_dir).replace(os.sep, "/")
    except Exception:
        return path


def deep_merge(base, overlay):
    result = dict(base or {})
    for key, value in (overlay or {}).items():
        result[key] = deep_merge(result.get(key), value) if isinstance(value, dict) else value
    return result


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("case")
    parser.add_argument("plan")
    parser.add_argument("output")
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args()
    out = os.path.abspath(args.output)
    result_path = os.path.join(out, "result.json")
    if os.path.isfile(result_path) and not args.force:
        print(json.dumps({"ok": True, "written": False, "reason": "result.json 已存在，未覆盖；使用 --force 重新生成草稿",
                          "result": result_path}, ensure_ascii=False))
        return 0
    case, plan = load_json(args.case, {}), load_json(args.plan, {})
    manifest = load_json(os.path.join(out, "manifest.json"), {})
    render = load_json(os.path.join(out, "render", "render_manifest.json"), {})
    fidelity = load_json(os.path.join(out, "fidelity_report.json"), {})
    inventory = load_json(os.path.join(out, "case_inventory.json"), {})
    constraints = case.get("constraints", {}) if isinstance(case, dict) else {}
    case_id = case.get("case_id") or case.get("id")

    pages, evidence_map = [], []
    fidelity_pages = {p.get("index"): p for p in fidelity.get("pages", [])}
    for page in plan.get("deck", []):
        item = {k: copy.deepcopy(v) for k, v in page.items() if k not in ("figure", "table")}
        figures = []
        fig = page.get("figure") or {}
        if fig.get("path"):
            entry = copy.deepcopy(fig)
            provenance = os.path.splitext(fig["path"])[0] + ".provenance.json"
            if os.path.isfile(provenance):
                entry["provenance"] = rel(provenance, out)
            entry["path"] = rel(fig["path"], out)
            figures.append(entry)
        item["figures"] = figures
        if page.get("table"):
            item["table"] = copy.deepcopy(page["table"])
        pages.append(item)
        quotes = fidelity_pages.get(page.get("index"), {}).get("quotes", [])
        for ev in page.get("evidence", []) or []:
            hit = next((q for q in quotes if q.get("quote") and ev.get("quote") and
                        norm_key(q["quote"])[:40] == norm_key(ev["quote"])[:40]), None)
            evidence_map.append({"page": page.get("index"), "claim": page.get("claim"), "source_type": ev.get("type"),
                                 "source_ref": ev.get("ref"), "quote": ev.get("quote"),
                                 "paper_page": ev.get("paper_page"), "verified": bool(hit and hit.get("found"))})

    slide_count = manifest.get("slide_count", len(pages))
    deck = {"path": "deck.pptx", "pages": slide_count, "audience": plan.get("audience") or constraints.get("audience"),
            "minutes": plan.get("minutes") or constraints.get("minutes"), "title": plan.get("title"),
            "language": plan.get("language") or constraints.get("language"), "mode": manifest.get("mode"),
            "template": plan.get("template_pptx"), "starting_deck": plan.get("starting_deck_pptx")}
    previews = [rel(p, out) if os.path.isabs(p) else str(p).replace(os.sep, "/") for p in render.get("previews", [])]
    rendering = {"pdf": "deck.pdf" if os.path.isfile(os.path.join(out, "deck.pdf")) else None, "previews": previews,
                 "template": plan.get("template_pptx") or plan.get("starting_deck_pptx"),
                 "fonts_used": render.get("fonts_used", []), "missing_fonts": render.get("missing_fonts", []),
                 "checks": render.get("checks", []), "errors": render.get("errors", [])}
    versions = [{"file": os.path.basename(p), "note": "历史版本", "status": "superseded"}
                for p in sorted(glob.glob(os.path.join(out, "deck_v*.pptx")))]
    if os.path.isfile(os.path.join(out, "deck.pptx")):
        versions.append({"file": "deck.pptx", "note": "交付版", "status": "deliverable"})
    change_log = load_json(os.path.join(out, "change_log.json"), [])
    change_log = [{"step": "generate", "what": "由 plan.json 生成/编辑 deck.pptx", "why": "初始交付", "file": "deck.pptx"}] \
        if not isinstance(change_log, list) or not change_log else change_log

    uncertainty, limitations = [], []
    for f in fidelity.get("quote_failures", []):
        uncertainty.append("证据短引未逐字命中: page=%s ref=%s quote=%s" % (f.get("page"), f.get("ref"), f.get("quote")))
    for f in fidelity.get("number_failures", []):
        uncertainty.append("可见数字未在来源逐字命中: page=%s number=%s" % (f.get("page"), f.get("number")))
    for c in rendering["checks"]:
        if c.get("status") not in ("ok", None):
            uncertainty.append("渲染检查 %s: %s" % (c.get("check"), c.get("detail")))
    for w in manifest.get("warnings", []):
        uncertainty.append("构建提示: " + str(w))
    for e in rendering["errors"]:
        limitations.append("渲染: " + str(e))
    q_fail, n_fail = fidelity.get("quote_failure_count", 0), fidelity.get("number_failure_count", 0)
    built = bool(manifest.get("ok") and pages)
    rendered = bool(render.get("ok") and rendering["pdf"] and len(previews) == slide_count)
    status = "success" if built and rendered and all(p.get("speaker_notes") for p in pages) else "partial"
    if status != "success":
        if not built:
            limitations.append("PPTX 尚未成功生成")
        if not rendered:
            limitations.append("PDF/PNG 预览尚未完整导出")
    if q_fail or n_fail:
        limitations.append("有 %d 条短引/%d 个数字未通过逐字核验，请回原文修正后重跑 verify_fidelity" % (q_fail, n_fail))

    result = {"case_id": case_id, "status": status, "deck": deck, "pages": pages, "evidence_map": evidence_map,
              "rendering": rendering, "versions": versions, "diff": manifest.get("diff", []), "change_log": change_log,
              "run_log": "run.log" if os.path.isfile(os.path.join(out, "run.log")) else None,
              "sources": [i.get("path") for i in inventory.get("input_files", [])] or [args.case],
              "uncertainty": uncertainty, "limitations": limitations,
              "artifacts": sorted(os.path.basename(p) for p in glob.glob(os.path.join(out, "*")) if os.path.isfile(p))}
    context = dict(result)
    context.update({"deck_path": "deck.pptx", "pptx_path": "deck.pptx", "pptx": "deck.pptx", "presentation": "deck.pptx",
                    "pdf_path": rendering["pdf"], "pdf": rendering["pdf"], "preview_images": previews, "images": previews,
                    "slides": pages, "evidence": evidence_map, "render_record": rendering, "previews": previews,
                    "changes": change_log, "errors": limitations, "limits": limitations, "logs": result["run_log"],
                    "title": deck["title"], "audience": deck["audience"], "minutes": deck["minutes"],
                    "language": deck["language"], "slide_count": slide_count, "page_count": slide_count,
                    "template": rendering["template"], "missing_fonts": rendering["missing_fonts"]})
    contract = case.get("output_contract") or case.get("result_schema") or case.get("expected_outputs") or case.get("outputs") or {}
    unresolved = []

    def lookup(key):
        normalized = norm_key(key)
        for k, v in context.items():
            if norm_key(k) == normalized:
                return v
        return None
    # 支持点路径与常见同义键
    def resolve_path(path, spec):
        cur = context
        for part in path.split("."):
            if isinstance(cur, dict) and part in cur:
                cur = cur[part]
            else:
                cur = lookup(part)
                if cur is None:
                    cur = lookup(path.split(".")[-1])  # 契约叶字段按同名产物取值
                if cur is None:
                    break
        if cur is None:
            if isinstance(spec, dict) and "default" in spec:
                return spec["default"]
            unresolved.append(path)
            return [] if isinstance(spec, dict) and spec.get("type") == "array" else ({} if isinstance(spec, dict) and spec.get("type") == "object" else None)
        if isinstance(spec, dict) and spec.get("type") == "string" and isinstance(cur, (dict, list)):
            return "deck.pptx" if "deck" in norm_key(path) else json.dumps(cur, ensure_ascii=False)
        return copy.deepcopy(cur)

    def walk(spec, path=""):
        if isinstance(spec, dict):
            if isinstance(spec.get("properties"), dict):
                return {k: walk(v, path + "." + k if path else k) for k, v in spec["properties"].items()}
            children = {k: v for k, v in spec.items() if isinstance(v, dict) and k not in ("description", "title", "$schema", "required", "default")}
            if children:
                return {k: walk(v, path + "." + k if path else k) for k, v in children.items()}
        return resolve_path(path, spec)

    if isinstance(contract, dict):
        contract_values = walk(contract)
        if not isinstance(contract_values, dict):
            contract_values = {}
        if not any(k in contract for k in ("properties", "type")):
            for key in contract:
                if key not in contract_values:
                    contract_values[key] = resolve_path(key, contract[key] if isinstance(contract[key], dict) else {})
        result = deep_merge(result, contract_values)
    elif isinstance(contract, list):
        for item in contract:
            key = item if isinstance(item, str) else (item.get("name") if isinstance(item, dict) else None)
            if key:
                result[key] = resolve_path(key, item if isinstance(item, dict) else {})
    if unresolved:
        result["uncertainty"] = list(result.get("uncertainty", [])) + \
            ["契约字段未能自动映射，请按真实产物补齐: " + ", ".join(dict.fromkeys(unresolved))]
    result["case_id"] = case_id
    result["status"] = status
    with open(result_path, "w", encoding="utf-8") as handle:
        json.dump(result, handle, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": True, "written": True, "status": status, "result": result_path, "pages": len(pages),
                      "evidence": len(evidence_map), "unresolved_contract": sorted(set(unresolved)),
                      "limitations": limitations}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
