#!/usr/bin/env python3
"""One-command pipeline: inspect → extract → build → render → finalize → validate.

Auto-discovers the real template / starting deck and the mode from /input
(task.md / material.json / workorder) so the agent cannot pass the wrong
--template/--starting/--mode. The agent still authors the content plan
(slide-plan.json) — this script fails with clear guidance when the plan is
missing and never invents slide content.

Usage:
  python3 run_pipeline.py --input /input --output /app/output \
      [--work /app/work] [--plan /app/output/slide-plan.json] \
      [--mode auto|create|edit|adapt] [--template T.pptx] [--starting S.pptx] \
      [--media-root /input] [--extra /app/output/result-extra.json]

Exit codes: 0 = all steps ok; 1 = a step failed / validation blockers;
2 = preconditions missing (input dir, plan, template/starting for the mode).
"""
import argparse
import json
import os
import subprocess
import sys

SCRIPTS = os.path.dirname(os.path.abspath(__file__))


def _run(script, args, timeout=600):
    cmd = [sys.executable, os.path.join(SCRIPTS, script)] + args
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        out = proc.stdout.strip()
        tail = out[-2000:] if len(out) > 2000 else out
        return {"step": script, "rc": proc.returncode, "stdout_tail": tail,
                "stderr_tail": (proc.stderr or "").strip()[-2000:]}
    except Exception as e:
        return {"step": script, "rc": -999, "stdout_tail": "", "stderr_tail": str(e)}


def _load(path):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return None


def _find_pptx(files, *keywords):
    cands = []
    for f in files or []:
        low = str(f.get("path", "")).lower()
        if low.endswith(".pptx") and any(k in low for k in keywords):
            cands.append(f["path"])
            break
    return cands[0] if cands else None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--output", default="/app/output")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--plan", default=None)
    ap.add_argument("--mode", default="auto", choices=["auto", "create", "edit", "adapt"])
    ap.add_argument("--template", default=None)
    ap.add_argument("--starting", default=None)
    ap.add_argument("--media-root", default=None)
    ap.add_argument("--extra", default=None)
    args = ap.parse_args()

    input_root = os.path.abspath(args.input)
    output_dir = os.path.abspath(args.output)
    work_dir = os.path.abspath(args.work)
    media_root = os.path.abspath(args.media_root) if args.media_root else input_root
    if not os.path.isdir(input_root):
        print(json.dumps({"ok": False, "error": "input directory not found: %s" % input_root,
                          "hint": "pass --input /input"}, ensure_ascii=False))
        return 2
    os.makedirs(output_dir, exist_ok=True)
    os.makedirs(work_dir, exist_ok=True)

    steps = []
    # leave a contract-shaped partial result.json from the first moment
    steps.append(_run("init_result.py", ["--case", os.path.join(input_root, "case.json"),
                                         "--output", output_dir]))
    # -------- read-only prep: constraints + source text ---------------------
    inspection_path = os.path.join(work_dir, "inputs-inspection.json")
    r = _run("inspect_inputs.py", ["--input", input_root, "--out", inspection_path])
    steps.append(r)
    inspection = _load(inspection_path) or {}
    req = inspection.get("requirements") or {}
    files = inspection.get("files") or []

    source_out = os.path.join(work_dir, "source-evidence.md")
    if os.path.isfile(os.path.join(SCRIPTS, "extract_source.py")):
        steps.append(_run("extract_source.py", [
            "--input", input_root, "--out", source_out,
            "--json", os.path.join(work_dir, "source-evidence.json")]))

    # -------- resolve mode + template + starting deck ----------------------
    mode = args.mode
    if mode == "auto":
        mode = (req.get("mode") or {}).get("value") or None
    template = args.template
    if not template:
        template = _find_pptx(files, "target-template", "template")
    starting = args.starting
    if not starting:
        starting = _find_pptx(files, "starting-deck", "starting")
    if template and not os.path.isabs(template):
        template = os.path.join(input_root, template)
    if starting and not os.path.isabs(starting):
        starting = os.path.join(input_root, starting)
    if not mode:
        mode = "create" if (template and not starting) else ("edit" if starting else "create")

    plan_path = os.path.abspath(args.plan) if args.plan else os.path.join(output_dir, "slide-plan.json")
    if not os.path.isfile(plan_path):
        print(json.dumps({
            "ok": False,
            "error": "slide-plan.json not found: %s" % plan_path,
            "hint": ("Author the content plan first (see SKILL.md plan schema); "
                     "extracted source text is at %s" % source_out),
            "mode": mode,
            "template": template,
            "starting": starting,
            "requirements": req,
        }, ensure_ascii=False, indent=2))
        return 2
    if mode == "create" and not (template and os.path.isfile(template)):
        print(json.dumps({"ok": False, "error": "create mode needs a real template .pptx",
                          "template": template, "requirements": req}, ensure_ascii=False))
        return 2
    if mode in ("edit", "adapt") and not (starting and os.path.isfile(starting)):
        print(json.dumps({"ok": False, "error": "%s mode needs the real starting deck .pptx" % mode,
                          "starting": starting, "requirements": req}, ensure_ascii=False))
        return 2

    # -------- build ---------------------------------------------------------
    pptx_out = os.path.join(output_dir, "presentation.pptx")
    md_args = ["--plan", plan_path, "--mode", mode, "--media-root", media_root, "--out", pptx_out]
    if mode == "create":
        md_args += ["--template", template]
    else:
        md_args += ["--starting", starting]
    r = _run("make_deck.py", md_args)
    steps.append(r)
    build_ok = r["rc"] == 0

    # Even on build failure keep going so finalize/validate record an honest
    # failed/partial result rather than stale artifacts.
    steps.append(_run("render_export.py", ["--output", output_dir]))
    fin_args = ["--case", os.path.join(input_root, "case.json"), "--output", output_dir]
    extra = args.extra or os.path.join(output_dir, "result-extra.json")
    if os.path.isfile(extra):
        fin_args += ["--extra", extra]
    steps.append(_run("finalize.py", fin_args))
    val_args = ["--output", output_dir, "--case", os.path.join(input_root, "case.json"),
                "--report", os.path.join(output_dir, "validation.json")]
    if mode == "create" and template:
        val_args += ["--template", template]
    if mode in ("edit", "adapt") and starting:
        val_args += ["--starting", starting]
    r = _run("validate_delivery.py", val_args)
    steps.append(r)
    validation = _load(os.path.join(output_dir, "validation.json")) or {}
    result = _load(os.path.join(output_dir, "result.json")) or {}
    required_steps = {"inspect_inputs.py", "make_deck.py", "finalize.py"}
    steps_ok = all(s["rc"] == 0 for s in steps if s["step"] in required_steps)
    ok = bool(build_ok and validation.get("ok") and steps_ok)
    summary = {
        "ok": ok,
        "mode": mode,
        "template": template,
        "starting": starting,
        "plan": plan_path,
        "output": output_dir,
        "work": work_dir,
        "source_evidence": source_out if os.path.isfile(source_out) else None,
        "result_status": result.get("status"),
        "validation_ok": validation.get("ok"),
        "blockers": validation.get("blockers") or [],
        "warnings": validation.get("warnings") or [],
        "steps": [{"step": s["step"], "rc": s["rc"]} for s in steps],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
