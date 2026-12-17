#!/usr/bin/env python3
"""Write an honest initial partial result.json before any build work.

Preserves the real case_id and every output_contract root field so a timeout
or early failure still leaves a valid contract-shaped result (status=partial,
undelivered artifacts null) instead of no result.json at all. Never overwrites
an existing result.json unless --force is passed.

Usage:
  python3 init_result.py --case /input/case.json --output /app/output
"""
import argparse
import json
import os


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", default="/input/case.json")
    ap.add_argument("--output", default="/app/output")
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args()

    out_path = os.path.join(args.output, "result.json")
    if os.path.isfile(out_path) and not args.force:
        print(json.dumps({"ok": True, "skipped": True, "out": out_path,
                          "reason": "result.json already exists"}))
        return 0
    try:
        with open(args.case, "r", encoding="utf-8") as fh:
            case = json.load(fh)
    except Exception as e:
        print(json.dumps({"ok": False, "error": "cannot read case.json: %s" % e}))
        return 1
    case_id = case.get("case_id") or case.get("caseId") or ""
    contract = case.get("output_contract") or {}
    result = {"case_id": case_id}
    for k, v in contract.items():
        result[k] = v
    result.update({
        "status": "partial",
        "editable_source": None,
        "export_artifact": None,
        "previews": [],
        "sources": [],
        "uncertainties": [],
        "changes": [],
        "compliance_checks": [],
        "content_map": [],
        "slide_plan": None,
        "claim_source_ledger": None,
        "change_log": None,
        "validation": None,
        "exceptions": ["initialized: deck not built yet"],
        "build_status": None,
        "render_report": None,
    })
    os.makedirs(args.output, exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump(result, fh, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": True, "out": out_path, "status": "partial", "case_id": case_id},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
