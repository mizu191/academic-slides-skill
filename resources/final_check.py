#!/usr/bin/env python3
"""final_check.py -- 提交前终检: 校验 result.json 与产物目录的完整性。

用法:
    python3 final_check.py <result.json> [output_dir] [contract.json]

参数:
    result.json   最终结构化结果(含 case_id 与 output_contract 镜像字段)。
    output_dir    产物目录(默认 result.json 所在目录)。
    contract.json 可选: case.json 原文(含 output_contract); 提供时逐字段检查镜像。

检查项:
    1. result.json 是合法 JSON 且含非空 case_id。
    2. deck 文件存在(deck.pptx / deck 字段 path)。
    3. PDF/PNG 预览存在(rendering.pdf / rendering.previews)。
    4. 标准字段齐备: pages, evidence_map, rendering, versions, change_log, sources, uncertainty, limitations。
    5. 每页含 title 与 claim; evidence_map 覆盖每页(封面/参考文献页可无)。
    6. 若提供 contract.json, result.json 须含 output_contract 的每个字段(允许嵌套键按点号拼接检查顶层)。

输出: <output_dir>/final_check.json (逐项 pass/fail)。有 fail 时退出码 1, 全部 pass 退出码 0。
"""
import json
import os
import sys

STANDARD_FIELDS = ["case_id", "status", "deck", "pages", "evidence_map", "rendering",
                   "versions", "change_log", "sources", "uncertainty", "limitations"]


def main(argv):
    if len(argv) < 2:
        print(__doc__, file=sys.stderr)
        return 2
    result_path = argv[1]
    out_dir = argv[2] if len(argv) > 2 else os.path.dirname(os.path.abspath(result_path))
    contract_path = argv[3] if len(argv) > 3 else None

    report = {"ok": False, "checks": []}

    def add(name, ok, detail=""):
        report["checks"].append({"check": name, "status": "ok" if ok else "fail", "detail": detail})

    try:
        with open(result_path, "r", encoding="utf-8") as f:
            result = json.load(f)
        add("result_valid_json", True)
    except Exception as e:
        add("result_valid_json", False, str(e))
        result = {}

    add("case_id_present", bool(result.get("case_id")))

    for f in STANDARD_FIELDS:
        add("field_" + f, f in result)

    deck = result.get("deck") or {}
    deck_path = deck.get("path") or "deck.pptx"
    deck_abs = os.path.join(out_dir, deck_path)
    add("deck_exists", os.path.exists(deck_abs), deck_abs)

    rendering = result.get("rendering") or {}
    pdf = rendering.get("pdf")
    if pdf:
        add("pdf_exists", os.path.exists(os.path.join(out_dir, pdf)), pdf)
    previews = rendering.get("previews") or []
    found_png = sum(1 for p in previews if os.path.exists(os.path.join(out_dir, p)))
    add("previews_exist", found_png > 0, "found=%d/%d" % (found_png, len(previews)))

    pages = result.get("pages") or []
    emap = result.get("evidence_map") or []
    pages_with_claim = sum(1 for p in pages if p.get("claim") and p.get("title"))
    add("pages_have_claim_title", pages_with_claim == len(pages), "%d/%d" % (pages_with_claim, len(pages)))
    covered = {e.get("page") for e in emap}
    need_cov = [p.get("index") for p in pages if (p.get("role") not in ("title", "references", "outline", "agenda"))]
    missing_cov = [i for i in need_cov if i not in covered]
    add("evidence_covers_pages", not missing_cov, "missing pages=%s" % missing_cov)

    # 契约镜像检查(逐字段)
    if contract_path and os.path.exists(contract_path):
        try:
            with open(contract_path, "r", encoding="utf-8") as f:
                case = json.load(f)
            contract = case.get("output_contract") or case.get("outputs") or case.get("expected_outputs") or {}
            if isinstance(contract, dict):
                missing = [k for k in contract.keys() if k not in result]
                add("contract_fields_mirrored", not missing, "missing=%s" % missing)
            else:
                add("contract_fields_mirrored", True, "contract 非 dict, 跳过")
        except Exception as e:
            add("contract_fields_mirrored", False, str(e))
    else:
        add("contract_fields_mirrored", True, "未提供 contract.json, 跳过")

    report["ok"] = all(c["status"] == "ok" for c in report["checks"])
    report["fail_count"] = sum(1 for c in report["checks"] if c["status"] != "ok")
    out_path = os.path.join(out_dir, "final_check.json")
    try:
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("ERROR: 无法写报告: %s" % e, file=sys.stderr)
        return 1
    print(json.dumps({"ok": report["ok"], "fail_count": report["fail_count"],
                      "report": out_path,
                      "fails": [c for c in report["checks"] if c["status"] != "ok"]},
                     ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
