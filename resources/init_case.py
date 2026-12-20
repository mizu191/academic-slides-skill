#!/usr/bin/env python3
"""init_case.py -- 初始化可复核运行目录与诚实的 partial result.json。

用法: python3 init_case.py /input/case.json /app/output
仅用 Python 标准库；不会读取或生成论文答案，不会覆盖已有 result.json。
"""
import datetime
import json
import os
import sys


def _schema_value(spec):
    if isinstance(spec, dict):
        if isinstance(spec.get("properties"), dict):
            return {key: _schema_value(value) for key, value in spec["properties"].items()}
        kind = spec.get("type")
        if kind == "object":
            return {}
        if kind == "array":
            return []
        return None
    if isinstance(spec, list):
        return {}
    return None


def _contract_skeleton(contract):
    if isinstance(contract, dict):
        if isinstance(contract.get("properties"), dict):
            return _schema_value(contract)
        return {key: _contract_skeleton(value) if isinstance(value, dict) else None
                for key, value in contract.items()
                if key not in ("description", "title", "$schema", "required", "additionalProperties")}
    if isinstance(contract, list):
        result = {}
        for item in contract:
            if isinstance(item, str):
                result[item] = None
            elif isinstance(item, dict) and item.get("name"):
                result[item["name"]] = None
        return result
    return {}


def _tree(value, depth=0):
    if depth > 8:
        return "..."
    if isinstance(value, dict):
        return {str(key): _tree(child, depth + 1) for key, child in value.items()}
    if isinstance(value, list):
        return {"type": "list", "length": len(value), "item_example": _tree(value[0], depth + 1) if value else None}
    return {"type": type(value).__name__, "value": value if isinstance(value, (str, int, float, bool)) or value is None else str(value)}


def main(argv):
    if len(argv) < 3:
        print(__doc__, file=sys.stderr)
        return 2
    case_path, out_dir = argv[1], argv[2]
    try:
        with open(case_path, "r", encoding="utf-8") as handle:
            case = json.load(handle)
        os.makedirs(out_dir, exist_ok=True)
    except Exception as exc:
        print("ERROR: 无法初始化: %s" % exc, file=sys.stderr)
        return 2
    now = datetime.datetime.now(datetime.timezone.utc).isoformat()
    case_id = case.get("case_id") or case.get("id")
    inventory = {"case_id": case_id, "initialized_at": now, "case_path": case_path,
                 "case_structure": _tree(case),
                 "input_files": []}
    input_dir = os.path.dirname(os.path.abspath(case_path))
    for root, dirs, files in os.walk(input_dir):
        dirs[:] = [d for d in dirs if not d.startswith(".")]
        for name in sorted(files):
            path = os.path.join(root, name)
            try:
                inventory["input_files"].append({"path": path, "bytes": os.path.getsize(path)})
            except OSError:
                pass
    with open(os.path.join(out_dir, "case_inventory.json"), "w", encoding="utf-8") as handle:
        json.dump(inventory, handle, ensure_ascii=False, indent=2)
    with open(os.path.join(out_dir, "run.log"), "a", encoding="utf-8") as handle:
        handle.write("[%s] init case_id=%s case=%s output=%s\n" % (now, case_id, case_path, out_dir))
        handle.write("input_files=%s\n" % json.dumps(inventory["input_files"], ensure_ascii=False))
    result_path = os.path.join(out_dir, "result.json")
    if not os.path.exists(result_path):
        contract = case.get("output_contract") or case.get("result_schema") or case.get("expected_outputs") or case.get("outputs") or {}
        result = _contract_skeleton(contract)
        standard = {"case_id": case_id, "status": "partial", "deck": {}, "pages": [], "evidence_map": [],
                    "rendering": {}, "versions": [], "diff": [], "change_log": [], "run_log": "run.log",
                    "sources": [item["path"] for item in inventory["input_files"]],
                    "uncertainty": ["运行刚初始化，材料理解与最终产物尚未完成。"],
                    "limitations": ["这是超时保护用的 partial 结果；完成流程后必须由实际产物覆盖。"]}
        for key, value in standard.items():
            if key not in result or result[key] is None:
                result[key] = value
        result["case_id"] = case_id
        result["status"] = "partial"
        with open(result_path, "w", encoding="utf-8") as handle:
            json.dump(result, handle, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": True, "case_id": case_id, "output_dir": out_dir,
                      "result": result_path, "inventory": os.path.join(out_dir, "case_inventory.json")}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
