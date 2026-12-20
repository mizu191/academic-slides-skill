#!/usr/bin/env python3
"""verify_fidelity.py -- 校验幻灯片内容与论文原文的逐字一致性。

用法:
    python3 verify_fidelity.py <paper.txt> <plan.json> [fidelity_report.json] [extra_source.txt ...]

检查项:
  1. 每页 evidence[].quote 经空白归一化后, 是否为全部给定来源文本之一的子串(逐字)。
  2. 标题、claim、要点、图注和表格中的关键数字是否能在来源文本中找到。

输出: 报告 JSON (默认 <plan 同目录>/fidelity_report.json)。退出码 0=已产出报告(含告警),
      非 0=输入不可读。
说明: 这是"逐字忠实"的辅助检查, 不替代人工核对; 未命中可能是换行/连字符造成的,
      必须人工回看原文后再决定是否修改幻灯片。
"""
import json
import os
import re
import sys

NUMBER_RE = re.compile(r"\d+(?:[.,]\d+)?(?:\s*(?:%|‰|mm|cm|µm|μm|nm|mg|µg|μg|kg|g|mL|µL|μL|L|s|ms|min|h|°C|℃|K|Hz|kHz|MHz|GHz|Pa|kPa|MPa|GPa|M|mM|µM|μM|nM|Da|kDa|eV|keV|MeV|GeV|×|x|±))?")
# 只关心"更像精确值"的数字: 含小数点, 或 >= 3 位整数, 或带单位
def _interesting_number(tok):
    core = tok.strip()
    if any(u in core for u in ("%", "‰", "mm", "cm", "µm", "μm", "nm", "mg", "µg", "μg", "kg", "mL", "µL", "μL", "°C", "℃", "Hz", "kHz", "MHz", "GHz", "Pa", "kPa", "MPa", "GPa", "M", "mM", "µM", "μM", "nM", "Da", "kDa", "eV", "keV", "MeV", "GeV", "±", "×", "x")):
        return True
    num = re.sub(r"[^\d.,]", "", core)
    if "." in num or "," in num:
        return True
    digits = re.sub(r"\D", "", num)
    return len(digits) >= 3


def _norm(s):
    s = re.sub(r"\u00ad", "", s or "")  # 去软连字符
    s = re.sub(r"-\n\s*", "", s)        # 行尾连字符断词 -> 合并
    s = re.sub(r"[ \t\u00a0\u3000\f\v]+", " ", s)  # 各类空白 -> 单空格
    s = re.sub(r"\n+", " ", s)
    return s.strip()


def main(argv):
    if len(argv) < 3:
        print(__doc__, file=sys.stderr)
        return 2
    paper_path, plan_path = argv[1], argv[2]
    out_path = argv[3] if len(argv) > 3 else os.path.join(os.path.dirname(os.path.abspath(plan_path)), "fidelity_report.json")
    try:
        source_paths = [paper_path] + argv[4:]
        paper = ""
        for source_path in source_paths:
            with open(source_path, "r", encoding="utf-8", errors="replace") as f:
                paper += "\n" + f.read()
        paper = _norm(paper)
    except Exception as e:
        print("ERROR: 无法读 paper.txt: %s" % e, file=sys.stderr)
        return 2
    try:
        with open(plan_path, "r", encoding="utf-8") as f:
            plan = json.load(f)
    except Exception as e:
        print("ERROR: 无法读 plan.json: %s" % e, file=sys.stderr)
        return 2

    report = {"ok": False, "pages": [], "quote_failures": [], "number_failures": []}
    for page in plan.get("deck", []):
        idx = page.get("index")
        page_result = {"index": idx, "quotes": [], "numbers": []}
        for ev in page.get("evidence", []) or []:
            q = _norm(ev.get("quote", ""))
            found = bool(q) and q in paper
            page_result["quotes"].append({"ref": ev.get("ref"), "found": found, "quote": q[:80]})
            if not found:
                report["quote_failures"].append({"page": idx, "ref": ev.get("ref"), "quote": q[:80]})
        visible_texts = [page.get("title", ""), page.get("claim", "")] + list(page.get("bullets", []) or [])
        fig = page.get("figure") or {}
        visible_texts.append(fig.get("caption", ""))
        table = page.get("table") or {}
        visible_texts.append(table.get("caption", ""))
        for row in table.get("rows", []) or []:
            visible_texts.extend(str(cell) for cell in row)
        for text in visible_texts:
            for m in NUMBER_RE.finditer(str(text)):
                tok = m.group(0)
                if _interesting_number(tok) and _norm(tok) not in paper:
                    page_result["numbers"].append(tok)
                    report["number_failures"].append({"page": idx, "number": tok, "text": str(text)[:120]})
        report["pages"].append(page_result)

    report["ok"] = True
    report["quote_failure_count"] = len(report["quote_failures"])
    report["number_failure_count"] = len(report["number_failures"])
    try:
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("ERROR: 无法写报告: %s" % e, file=sys.stderr)
        return 1
    print(json.dumps({"ok": True, "report": out_path,
                      "quote_failures": report["quote_failure_count"],
                      "number_failures": report["number_failure_count"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
