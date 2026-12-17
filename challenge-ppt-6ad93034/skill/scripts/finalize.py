#!/usr/bin/env python3
"""Assemble the contract-complete result.json from the real case + observed artifacts.

Reads /input/case.json for case_id + output_contract, discovers real artifacts under
--output, merges an optional result-extra.json (sources/uncertainties/changes/
compliance_checks/content_map), and writes result.json.

Status is computed from what this run actually produced:
  * build-status.json ok=false -> failed (stale files from an earlier run never count)
  * editable + export + previews + validation ok -> complete
  * some artifact present -> partial
  * nothing -> failed

Usage:
  python3 finalize.py --case /input/case.json --output /app/output \
      [--extra /app/output/result-extra.json]
"""
import argparse
import json
import os


def _load_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return default


def discover(outdir):
    def abs_or_none(*seg):
        p = os.path.join(outdir, *seg)
        return os.path.abspath(p) if os.path.isfile(p) else None

    previews_dir = os.path.join(outdir, "previews")
    previews = []
    if os.path.isdir(previews_dir):
        previews = sorted(
            os.path.abspath(os.path.join(previews_dir, f))
            for f in os.listdir(previews_dir) if f.lower().endswith(".png"))
    return {
        "editable_source": abs_or_none("presentation.pptx"),
        "export_artifact": abs_or_none("presentation.pdf"),
        "previews": previews,
        "slide_plan": abs_or_none("slide-plan.json"),
        "claim_source_ledger": abs_or_none("claim-source-ledger.json"),
        "change_log": abs_or_none("change-log.json"),
        "validation": abs_or_none("validation.json"),
        "build_status": abs_or_none("build-status.json"),
        "render_report": abs_or_none("render-report.json"),
    }


def derive_content_map(plan, pptx_path=None):
    outline = []
    if pptx_path and os.path.isfile(pptx_path):
        try:
            import posixpath
            import re
            import zipfile
            from xml.etree import ElementTree as ET
            a_ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
            p_ns = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
            with zipfile.ZipFile(pptx_path) as z:
                pres = ET.fromstring(z.read("ppt/presentation.xml"))
                names = z.namelist()
                parts = sorted(n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n))
                rels = "ppt/_rels/presentation.xml.rels"
                if rels in names:
                    relmap = {}
                    for r in ET.fromstring(z.read(rels)):
                        relmap[r.get("Id")] = posixpath.normpath(
                            posixpath.join("ppt", r.get("Target"))).lstrip("/")
                    ordered = []
                    for node in pres.findall(".//" + p_ns + "sldId"):
                        rid = None
                        for k, v in node.items():
                            if k.endswith("}id"):
                                rid = v
                                break
                        if rid is None:
                            rid = node.get("id")
                        if rid in relmap:
                            ordered.append(relmap[rid])
                    if ordered:
                        parts = ordered
                for i, part in enumerate(parts):
                    root = ET.fromstring(z.read(part))
                    title = ""
                    has_table = root.find(".//" + a_ns + "tbl") is not None
                    has_pic = root.find(".//" + p_ns + "pic") is not None
                    for sp in root.findall(".//" + p_ns + "sp"):
                        ph = sp.find(".//" + p_ns + "ph")
                        if ph is not None and ph.get("type") in ("title", "ctrTitle"):
                            title = "".join(t.text or "" for t in sp.findall(".//" + a_ns + "t"))
                            break
                    outline.append({"slide_index": i, "title": title, "role": "",
                                    "citations": [], "has_table": has_table,
                                    "has_figure": has_pic, "duration_sec": None})
        except Exception:
            outline = []
    if not outline and isinstance(plan, dict):
        for i, spec in enumerate(plan.get("slides") or []):
            outline.append({
                "slide_index": i,
                "title": spec.get("title") or "",
                "role": spec.get("role") or "",
                "citations": spec.get("citations") or [],
                "has_table": bool(spec.get("table")),
                "has_figure": bool(spec.get("figure")),
                "duration_sec": spec.get("duration_sec") or spec.get("time_sec"),
            })
        return outline
    # overlay plan metadata (notes/citations/durations) onto the real slide outline
    if outline and isinstance(plan, dict):
        specs = {}
        for i, spec in enumerate(plan.get("slides") or []):
            idx = spec.get("slide_index", i)
            if isinstance(idx, int) and 0 <= idx < len(outline):
                specs[idx] = spec
        for i, row in enumerate(outline):
            spec = specs.get(i) or {}
            if spec.get("title") and not row.get("title"):
                row["title"] = spec["title"]
            row["role"] = spec.get("role") or row.get("role") or ""
            row["citations"] = spec.get("citations") or row.get("citations") or []
            row["duration_sec"] = spec.get("duration_sec") or spec.get("time_sec")
            if spec.get("table"):
                row["has_table"] = True
            if spec.get("figure"):
                row["has_figure"] = True
    return outline


def derive_compliance(build_status, validation, artifacts):
    checks = []
    if isinstance(build_status, dict):
        checks.append({
            "requirement": "build_completed",
            "status": "pass" if build_status.get("ok") is True else "fail",
            "evidence": build_status.get("error") or build_status.get("timestamp"),
        })
        checks.append({
            "requirement": "template_faithful",
            "status": "pass" if build_status.get("template_faithful") else "warn",
            "evidence": build_status.get("engine"),
        })
    checks.append({
        "requirement": "editable_pptx_present",
        "status": "pass" if artifacts.get("editable_source") else "fail",
        "evidence": artifacts.get("editable_source"),
    })
    checks.append({
        "requirement": "pdf_export_present",
        "status": "pass" if artifacts.get("export_artifact") else "fail",
        "evidence": artifacts.get("export_artifact"),
    })
    checks.append({
        "requirement": "previews_present",
        "status": "pass" if artifacts.get("previews") else "fail",
        "evidence": len(artifacts.get("previews") or []),
    })
    if isinstance(validation, dict):
        checks.append({
            "requirement": "validation_ok",
            "status": "pass" if validation.get("ok") else "fail",
            "evidence": validation.get("blockers") or [],
        })
    return checks


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--extra")
    args = ap.parse_args()

    case = _load_json(args.case, {}) or {}
    case_id = case.get("case_id") or case.get("caseId") or ""
    contract = case.get("output_contract") or {}

    extra = {}
    if args.extra and os.path.isfile(args.extra):
        extra = _load_json(args.extra, {}) or {}

    artifacts = discover(args.output)
    build_status = _load_json(artifacts["build_status"], None) if artifacts["build_status"] else None
    validation = _load_json(artifacts["validation"], None) if artifacts["validation"] else None
    plan = _load_json(artifacts["slide_plan"], None) if artifacts["slide_plan"] else None
    change_log = _load_json(artifacts["change_log"], None) if artifacts["change_log"] else None
    ledger = _load_json(artifacts["claim_source_ledger"], None) if artifacts["claim_source_ledger"] else None
    if isinstance(ledger, dict):
        ledger = ledger.get("entries") or ledger.get("claims") or []

    editable = artifacts["editable_source"] is not None
    export = artifacts["export_artifact"] is not None
    previews = len(artifacts["previews"]) > 0
    build_ok = not (isinstance(build_status, dict) and build_status.get("ok") is False)
    validation_ok = not (isinstance(validation, dict) and validation.get("ok") is False)

    missing_objects = []
    if isinstance(change_log, list):
        missing_objects = [e for e in change_log
                           if isinstance(e, dict) and e.get("status") == "missing"]

    if not build_ok:
        status = "failed"
    elif editable and export and previews and validation_ok and not missing_objects:
        status = "complete"
    elif editable or export:
        status = "partial"
    else:
        status = "failed"

    result = {"case_id": case_id}
    for k, v in contract.items():
        result[k] = v
    result["status"] = status
    result["editable_source"] = artifacts["editable_source"] or result.get("editable_source")
    result["export_artifact"] = artifacts["export_artifact"] or result.get("export_artifact")
    result["previews"] = artifacts["previews"] or result.get("previews", [])
    result["sources"] = extra.get("sources") or (ledger if isinstance(ledger, list) else [])
    result["uncertainties"] = extra.get("uncertainties", [])
    if extra.get("changes"):
        result["changes"] = extra["changes"]
    elif isinstance(change_log, list):
        result["changes"] = change_log
    else:
        result["changes"] = []
    if extra.get("compliance_checks"):
        result["compliance_checks"] = extra["compliance_checks"]
    else:
        result["compliance_checks"] = derive_compliance(build_status, validation, artifacts)
    result["content_map"] = extra.get("content_map") or derive_content_map(plan, artifacts["editable_source"])
    result["slide_plan"] = artifacts["slide_plan"]
    result["claim_source_ledger"] = artifacts["claim_source_ledger"]
    result["change_log"] = artifacts["change_log"]
    result["validation"] = artifacts["validation"]
    exceptions = list(extra.get("exceptions") or [])
    if isinstance(build_status, dict) and build_status.get("ok") is False:
        err = "Build failed: %s" % (build_status.get("error") or "unknown error")
        if err not in exceptions:
            exceptions.append(err)
    if isinstance(build_status, dict):
        for w in build_status.get("warnings") or []:
            if w and w not in exceptions:
                exceptions.append(w)
    result["exceptions"] = exceptions
    result["build_status"] = artifacts["build_status"]
    result["render_report"] = artifacts["render_report"]

    out_path = os.path.join(args.output, "result.json")
    with open(out_path, "w", encoding="utf-8") as fh:
        json.dump(result, fh, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": True, "out": out_path, "status": status,
                      "editable": editable, "export": export, "previews": previews},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
