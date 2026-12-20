#!/usr/bin/env python3
"""run_pipeline.py -- 一条命令执行 PPT 交付流水线与质量门。

示例:
  python3 run_pipeline.py --case /input/case.json --plan /app/work/plan.json \
    --paper-text /app/work/paper.txt --output /app/output \
    --source /app/work/data_table.txt --overrides /app/work/contract_overrides.json

任一硬质量门失败返回 1；仍保留真实产物、日志和 partial result.json。
"""
import argparse
import datetime
import glob
import json
import os
import shutil
import subprocess
import sys
import time


def dump(path, value):
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(value, handle, ensure_ascii=False, indent=2)


def load(path, default):
    try:
        with open(path, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except Exception:
        return default


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--case", required=True)
    parser.add_argument("--plan", required=True)
    parser.add_argument("--paper-text", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--source", action="append", default=[])
    parser.add_argument("--overrides")
    args = parser.parse_args()
    out = os.path.abspath(args.output)
    os.makedirs(out, exist_ok=True)
    resources = os.path.dirname(os.path.abspath(__file__))
    log_path = os.path.join(out, "run.log")
    change_path = os.path.join(out, "change_log.json")
    events = load(change_path, [])
    if not isinstance(events, list):
        events = []

    def run_step(name, command, why):
        started = time.monotonic()
        stamp = datetime.datetime.now(datetime.timezone.utc).isoformat()
        with open(log_path, "a", encoding="utf-8") as log:
            log.write("\n[%s] START %s\nCMD %s\n" % (stamp, name, " ".join(command)))
        try:
            proc = subprocess.run(command, capture_output=True, text=True, timeout=360)
            code, stdout, stderr = proc.returncode, proc.stdout, proc.stderr
        except Exception as exc:
            code, stdout, stderr = 125, "", str(exc)
        elapsed = round(time.monotonic() - started, 3)
        with open(log_path, "a", encoding="utf-8") as log:
            log.write("STDOUT\n%s\nSTDERR\n%s\nEND %s rc=%d seconds=%.3f\n" % (stdout[-12000:], stderr[-12000:], name, code, elapsed))
        events.append({"step": name, "what": " ".join(command), "why": why, "file": out,
                       "returncode": code, "seconds": elapsed, "timestamp": stamp})
        dump(change_path, events)
        print("[%s] rc=%d %.3fs" % (name, code, elapsed), flush=True)
        if stdout.strip():
            print(stdout.strip()[-2000:], flush=True)
        return code

    py = sys.executable
    run_step("init", [py, os.path.join(resources, "init_case.py"), args.case, out], "inventory and honest partial checkpoint")
    code = run_step("build", [py, os.path.join(resources, "build_deck.py"), args.plan, os.path.join(out, "deck.pptx")],
                    "generate editable deck while preserving master/theme")
    if code != 0:
        with open(log_path, "a", encoding="utf-8") as log:
            log.write("PIPELINE ABORT: build failed; partial result retained\n")
        dump(os.path.join(out, "pipeline_report.json"), {"ok": False, "failed_step": "build", "events": events})
        return 1
    existing = glob.glob(os.path.join(out, "deck_v*.pptx"))
    checkpoint = os.path.join(out, "deck_v%d.pptx" % (len(existing) + 1))
    shutil.copy2(os.path.join(out, "deck.pptx"), checkpoint)
    events.append({"step": "checkpoint", "what": os.path.basename(checkpoint), "why": "recoverable deck version",
                   "file": checkpoint, "returncode": 0})
    dump(change_path, events)
    fidelity_cmd = [py, os.path.join(resources, "verify_fidelity.py"), args.paper_text, args.plan,
                    os.path.join(out, "fidelity_report.json")] + list(args.source)
    fidelity_code = run_step("fidelity", fidelity_cmd, "literal evidence and visible-number verification")
    render_code = run_step("render", [py, os.path.join(resources, "render_verify.py"), os.path.join(out, "deck.pptx"),
                                      os.path.join(out, "render")], "real PDF and ordered per-page PNG previews")
    assemble_cmd = [py, os.path.join(resources, "assemble_result.py"), args.case, args.plan, out]
    if args.overrides:
        assemble_cmd += ["--overrides", args.overrides]
    assemble_code = run_step("assemble", assemble_cmd, "derive result.json and page audit from actual artifacts")
    final_cmd = [py, os.path.join(resources, "final_check.py"), os.path.join(out, "result.json"), out, args.case]
    final_code = run_step("final_check", final_cmd, "recursive contract and artifact quality gate")
    result_path = os.path.join(out, "result.json")
    if final_code != 0 and os.path.isfile(result_path):
        report = load(os.path.join(out, "final_check.json"), {})
        failed = [c.get("check") for c in report.get("checks", []) if c.get("status") != "ok"]
        retry = assemble_cmd + ["--force-status", "partial", "--extra-limitation", "final_check 未通过: " + ", ".join(failed)]
        run_step("assemble_partial", retry, "honest partial status after failed quality gate")
        run_step("final_check_recheck", final_cmd, "retain final diagnostics after partial status update")
    result = load(result_path, {})
    result["change_log"] = events
    result["pipeline_report"] = "pipeline_report.json"
    dump(result_path, result)
    ok = all(c == 0 for c in (fidelity_code, render_code, assemble_code, final_code)) and result.get("status") == "success"
    report = {"ok": ok, "status": result.get("status"), "case_id": result.get("case_id"),
              "returncodes": {"build": code, "fidelity": fidelity_code, "render": render_code,
                              "assemble": assemble_code, "final_check": final_code}, "events": events}
    dump(os.path.join(out, "pipeline_report.json"), report)
    print(json.dumps({"ok": ok, "status": result.get("status"), "result": result_path,
                      "report": os.path.join(out, "pipeline_report.json")}, ensure_ascii=False))
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
