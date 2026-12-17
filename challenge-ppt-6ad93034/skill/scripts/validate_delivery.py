#!/usr/bin/env python3
"""Delivery contract check (stdlib only).

Verifies result.json's case_id + output_contract, the PPTX/PDF/PNG artifacts, and —
when slide-plan.json is present (full pipeline) — that:
  * the built deck's slide count matches the plan;
  * each planned table/figure is actually present (editable <a:tbl> / real <p:pic>);
  * a table or figure does not cover body text (create mode is a blocker; other modes
    are a warning unless the plan is create);
  * requested edits actually matched (change-log replacements > 0);
  * notes carry the planned text/citation map;
  * claim-source-ledger.json and change-log.json exist and are non-empty;
  * time budget matches the sum of per-slide durations (warning when durations absent).

It also backfills result.json["validation"] and never treats a failed build
(build-status.json ok=false) as complete.

Usage:
  python3 validate_delivery.py --output /app/output --case /input/case.json \
      --report /app/output/validation.json [--template T.pptx] [--starting S.pptx]
"""
import argparse
import json
import os
import posixpath
import re
import struct
import zipfile
from xml.etree import ElementTree as ET

PLACEHOLDER_CASE_IDS = {"", "runtime-assigned", "placeholder", "unknown", "case_id"}
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
EMU_PER_IN = 914400


def _load_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return default


def _rels(z, part):
    folder, name = posixpath.split(part)
    rel_part = posixpath.join(folder, "_rels", name + ".rels")
    if rel_part not in z.namelist():
        return {}
    out = {}
    try:
        for r in ET.fromstring(z.read(rel_part)):
            target = r.get("Target")
            if not target:
                continue
            out[r.get("Id")] = (
                (r.get("Type") or "").split("/")[-1],
                posixpath.normpath(posixpath.join(folder, target)).lstrip("/"),
                r.get("TargetMode"),
            )
    except Exception:
        pass
    return out


def _shape_geom(node):
    xfrm = None
    sp_pr = node.find(P_NS + "spPr")
    if sp_pr is not None:
        xfrm = sp_pr.find(A_NS + "xfrm")
    if xfrm is None:
        # graphicFrame / pic / group shapes carry <p:xfrm><a:off/><a:ext/></p:xfrm>
        xfrm = node.find(P_NS + "xfrm")
    if xfrm is None:
        grp = node.find(P_NS + "grpSpPr")
        if grp is not None:
            xfrm = grp.find(A_NS + "xfrm")
    if xfrm is None:
        xfrm = node.find(".//" + A_NS + "xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(A_NS + "off")
    ext = xfrm.find(A_NS + "ext")
    if off is None or ext is None:
        return None
    try:
        return (int(off.get("x", 0)), int(off.get("y", 0)),
                int(ext.get("cx", 0)), int(ext.get("cy", 0)))
    except Exception:
        return None


def _all_text(node):
    return "".join(t.text or "" for t in node.findall(".//" + A_NS + "t"))


def parse_pptx(path):
    info = {"ok": False, "slides": [], "error": None}
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            if "[Content_Types].xml" not in names or "ppt/presentation.xml" not in names:
                info["error"] = "not a valid OOXML package"
                return info
            pres = ET.fromstring(z.read("ppt/presentation.xml"))
            rels = _rels(z, "ppt/presentation.xml")
            sld_ids = pres.findall(".//" + P_NS + "sldIdLst/" + P_NS + "sldId")
            slide_parts = []
            for sid in sld_ids:
                rid = sid.get(R_NS + "id")
                if rid and rid in rels:
                    slide_parts.append(rels[rid][1])
            if not slide_parts:
                # fall back to part order
                slide_parts = sorted(n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n))
            for index, part in enumerate(slide_parts):
                try:
                    root = ET.fromstring(z.read(part))
                except Exception:
                    continue
                shapes = []
                for node in list(root.iter()):
                    tag = node.tag.split("}")[-1]
                    if tag not in ("sp", "graphicFrame", "pic", "cxnSp"):
                        continue
                    geom = _shape_geom(node)
                    if geom is None:
                        continue
                    kind = "text"
                    if tag == "pic":
                        kind = "picture"
                    elif node.find(".//" + A_NS + "tbl") is not None:
                        kind = "table"
                    elif tag == "graphicFrame":
                        kind = "graphic"
                    is_title = False
                    ph = node.find(".//" + P_NS + "ph")
                    if ph is not None:
                        ptype = ph.get("type") or ""
                        if ptype in ("title", "ctrTitle"):
                            is_title = True
                        elif ptype == "" and ph.get("idx") == "0":
                            is_title = True
                    text = _all_text(node)
                    if kind == "text" and not text.strip():
                        continue
                    shapes.append({"kind": kind, "title": is_title,
                                   "left": geom[0], "top": geom[1],
                                   "width": geom[2], "height": geom[3],
                                   "text": text})
                notes_text = ""
                slide_rels = _rels(z, part)
                for typ, target, mode in slide_rels.values():
                    if typ == "notesSlide" and mode != "External":
                        try:
                            nroot = ET.fromstring(z.read(target))
                            body_text = ""
                            for sp in nroot.findall(".//" + P_NS + "sp"):
                                ph = sp.find(".//" + P_NS + "ph")
                                if ph is not None and (ph.get("type") == "body" or ph.get("type") is None):
                                    body_text = _all_text(sp)
                                    break
                            notes_text = body_text or _all_text(nroot)
                        except Exception:
                            pass
                        break
                has_table = any(s["kind"] == "table" for s in shapes)
                has_pic = any(s["kind"] == "picture" for s in shapes)
                tables = []
                for s in shapes:
                    if s["kind"] == "table":
                        tables.append(s["text"])
                info["slides"].append({
                    "index": index, "part": part, "shapes": shapes,
                    "notes": notes_text, "has_table": has_table,
                    "has_picture": has_pic, "table_texts": tables,
                    "title": next((s["text"] for s in shapes if s["title"] and s["text"].strip()), ""),
                })
            info["ok"] = len(info["slides"]) > 0
            if not info["ok"]:
                info["error"] = "no slides in presentation"
            return info
    except Exception as e:
        info["error"] = "unreadable pptx: %s" % e
        return info


def check_pdf(path):
    if not path or not os.path.isfile(path):
        return {"ok": False, "id": "pdf-present", "detail": "presentation.pdf missing"}
    try:
        with open(path, "rb") as fh:
            head = fh.read(1024)
        if not head.startswith(b"%PDF"):
            return {"ok": False, "id": "pdf-header", "detail": "not a PDF"}
        with open(path, "rb") as fh:
            data = fh.read()
        pages = len(re.findall(rb"/Type\s*/Page\b", data))
        return {"ok": pages > 0, "id": "pdf-pages", "detail": "", "pages": pages}
    except Exception as e:
        return {"ok": False, "id": "pdf-header", "detail": "unreadable pdf: %s" % e}


def check_png(path):
    if not path or not os.path.isfile(path):
        return {"ok": False, "id": "png", "detail": "png missing: %s" % path}
    try:
        with open(path, "rb") as fh:
            sig = fh.read(8)
            if sig != b"\x89PNG\r\n\x1a\n":
                return {"ok": False, "id": "png", "detail": "not a PNG: %s" % path}
            fh.seek(16)
            w, h = struct.unpack(">II", fh.read(8))
            return {"ok": w > 0 and h > 0, "id": "png", "detail": "",
                    "width": w, "height": h}
    except Exception as e:
        return {"ok": False, "id": "png", "detail": "unreadable png: %s" % e}


def _intersection_area(a, b):
    ax0, ay0, ax1, ay1 = a["left"], a["top"], a["left"] + a["width"], a["top"] + a["height"]
    bx0, by0, bx1, by1 = b["left"], b["top"], b["left"] + b["width"], b["top"] + b["height"]
    w = max(0, min(ax1, bx1) - max(ax0, bx0))
    h = max(0, min(ay1, by1) - max(ay0, by0))
    return w * h


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--output", required=True)
    ap.add_argument("--case")
    ap.add_argument("--report", default=None)
    ap.add_argument("--template")
    ap.add_argument("--starting")
    args = ap.parse_args()

    result_path = os.path.join(args.output, "result.json")
    checks = []
    blockers = []
    warnings = []
    result = _load_json(result_path, None)
    if result is None:
        result = {}
        blockers.append("result-present: result.json missing")

    case_id = result.get("case_id", "")
    if case_id in PLACEHOLDER_CASE_IDS or case_id is None:
        blockers.append("case-id: placeholder case_id %r" % case_id)
    else:
        checks.append({"ok": True, "id": "case-id", "detail": case_id})

    contract = result.get("output_contract") or {}
    for f in contract.keys():
        checks.append({"ok": True, "id": "contract-field", "detail": f})
    for req in ("editable_source", "export_artifact", "content_map", "compliance_checks", "exceptions"):
        if req not in result:
            blockers.append("contract-field-missing: %s" % req)
    if result.get("content_map") is None:
        blockers.append("content-map: content_map is null")

    build_status = _load_json(os.path.join(args.output, "build-status.json"), None)
    if isinstance(build_status, dict):
        if build_status.get("ok") is False:
            blockers.append("build-failed: %s" % (build_status.get("error") or "build-status ok=false"))
        else:
            checks.append({"ok": True, "id": "build-status", "detail": build_status.get("engine", "")})
    else:
        warnings.append("build-status.json absent (artifact-only validation)")

    plan = _load_json(os.path.join(args.output, "slide-plan.json"), None)
    ledger = _load_json(os.path.join(args.output, "claim-source-ledger.json"), None)
    change_log = _load_json(os.path.join(args.output, "change-log.json"), None)
    full_pipeline = isinstance(plan, dict)
    if full_pipeline:
        if ledger is None:
            blockers.append("ledger-missing: claim-source-ledger.json missing")
        elif isinstance(ledger, list) and not ledger:
            blockers.append("ledger-empty: claim-source-ledger.json has no entries")
        if change_log is None:
            blockers.append("change-log-missing: change-log.json missing")
        elif isinstance(change_log, list) and not change_log:
            blockers.append("change-log-empty: change-log.json has no entries")
    else:
        if ledger is None:
            warnings.append("claim-source-ledger.json absent")
        if change_log is None:
            warnings.append("change-log.json absent")

    # ---- PPTX structural checks -------------------------------------------
    pptx_path = result.get("editable_source")
    pptx = parse_pptx(pptx_path) if pptx_path else {"ok": False, "error": "presentation.pptx missing", "slides": []}
    if not pptx.get("ok"):
        blockers.append("pptx-ooxml: %s" % (pptx.get("error") or "invalid pptx"))
        slides = []
    else:
        slides = pptx["slides"]
        checks.append({"ok": True, "id": "pptx-ooxml", "detail": "",
                       "slides": len(slides),
                       "editable_tables": sum(1 for s in slides if s["has_table"]),
                       "notes_slides": sum(1 for s in slides if s["notes"])})

    pdf = check_pdf(result.get("export_artifact"))
    if not pdf["ok"]:
        blockers.append("pdf: %s" % pdf["detail"])
    else:
        checks.append(pdf)
        if slides and pdf.get("pages") and pdf["pages"] != len(slides):
            blockers.append("pdf-pages-mismatch: pdf %s pages vs pptx %s slides" % (pdf["pages"], len(slides)))

    previews = result.get("previews") or []
    if not previews:
        blockers.append("previews: no preview PNGs listed")
    else:
        bad = []
        numbers = []
        for p in previews:
            chk = check_png(p)
            if not chk["ok"]:
                bad.append(chk["detail"])
            m = re.search(r"slide-(\d+)\.png$", str(p))
            numbers.append(int(m.group(1)) if m else None)
        if bad:
            blockers.append("previews-invalid: %s" % "; ".join(bad[:3]))
        if slides and (len(previews) != len(slides) or numbers != list(range(1, len(slides) + 1))):
            blockers.append("previews-sequence: %d previews %s vs %d slides" % (
                len(previews), numbers, len(slides)))
        prev_dir = os.path.join(args.output, "previews")
        actual = sorted(f for f in os.listdir(prev_dir) if f.lower().endswith(".png")) if os.path.isdir(prev_dir) else []
        if len(actual) != len(previews):
            blockers.append("previews-stale: previews dir has %d files but result lists %d" % (
                len(actual), len(previews)))

    # ---- plan-driven checks ------------------------------------------------
    if full_pipeline:
        plan_slides = plan.get("slides") or []
        # detect mode: create plans have slides and no edits/results_slide; edit/adapt usually have edits or results_slide
        has_edits = bool(plan.get("edits"))
        has_results_ref = ("results_slide" in plan) or bool(plan.get("table")) or bool(plan.get("figure"))
        plan_mode = plan.get("mode") or ("edit" if has_edits or has_results_ref else "create")
        create_like = plan_mode == "create" and not has_edits and not has_results_ref
        if create_like and plan_slides:
            if len(slides) != len(plan_slides):
                blockers.append("slide-count: plan has %d slides but deck has %d" % (
                    len(plan_slides), len(slides)))
            for i, spec in enumerate(plan_slides):
                if i >= len(slides):
                    break
                sl = slides[i]
                if spec.get("table") and not sl["has_table"]:
                    blockers.append("table-missing: slide %d has no editable table" % (i + 1))
                if spec.get("figure") and not sl["has_picture"]:
                    blockers.append("figure-missing: slide %d has no embedded picture" % (i + 1))

        # requested edits must have matched
        if isinstance(change_log, list):
            for entry in change_log:
                if isinstance(entry, dict) and entry.get("action") == "replace_text":
                    if entry.get("replacements") == 0:
                        blockers.append("edit-not-applied: slide %s %r -> %r" % (
                            entry.get("slide_index"), entry.get("find"), entry.get("replace")))
                if isinstance(entry, dict) and entry.get("status") == "missing":
                    blockers.append("object-missing: slide %s %s %s" % (
                        entry.get("slide_index"), entry.get("action"), entry.get("path")))
                if isinstance(entry, dict) and entry.get("action") == "skip_results_objects":
                    blockers.append("results-objects-skipped: %s" % entry.get("error"))

        # notes / citation map presence
        for spec in plan_slides:
            idx = spec.get("slide_index")
            if idx is None:
                continue
            if not isinstance(idx, int) or idx < 0 or idx >= len(slides):
                continue
            notes = slides[idx]["notes"]
            cits = spec.get("citations") or []
            locs = []
            for c in cits:
                if isinstance(c, dict):
                    if c.get("locator"):
                        locs.append(str(c["locator"]))
                elif str(c).strip():
                    locs.append(str(c).strip())
            if locs:
                missing = [loc for loc in locs if loc not in notes]
                if missing:
                    blockers.append("citation-map-missing: slide %d notes lack %s" % (idx + 1, missing))
            if spec.get("notes") and str(spec["notes"]).strip():
                base, _ = str(spec["notes"]).split("\nCitation map:")[0], None
                if base.strip() and base.split("\n")[0].strip() not in notes:
                    blockers.append("notes-missing: slide %d planned notes not found" % (idx + 1))

        # geometry: objects must not cover body text
        image_area = 0
        for i, sl in enumerate(slides):
            texts = [s for s in sl["shapes"] if s["kind"] == "text" and not s["title"] and s["text"].strip()]
            objs = [s for s in sl["shapes"] if s["kind"] in ("table", "picture")]
            for obj in objs:
                for t in texts:
                    area = _intersection_area(obj, t)
                    if area > 0.05 * EMU_PER_IN * EMU_PER_IN:
                        msg = "object-covers-text: slide %d %s overlaps %r by %.2f in^2" % (
                            i + 1, obj["kind"], t["text"][:40], area / float(EMU_PER_IN * EMU_PER_IN))
                        if create_like:
                            blockers.append(msg)
                        else:
                            warnings.append(msg)

        # citation / source verifiability
        case_dir = os.path.dirname(os.path.abspath(args.case)) if args.case else "/input"
        material_exts = (".pdf", ".txt", ".md", ".docx", ".tex", ".csv", ".xlsx", ".json")
        materials = []
        for base in (case_dir, "/input"):
            if base and os.path.isdir(base):
                for root, _dirs, files in os.walk(base):
                    for f in files:
                        if f.lower().endswith(material_exts):
                            materials.append(os.path.join(root, f))
                if materials:
                    break
        sources = set()
        for spec in plan_slides:
            for c in spec.get("citations") or []:
                if isinstance(c, dict) and c.get("source"):
                    sources.add(str(c["source"]))
        if isinstance(ledger, list):
            for e in ledger:
                if isinstance(e, dict) and e.get("source"):
                    sources.add(str(e["source"]))
        for src in sorted(sources):
            candidates = [src, os.path.join(case_dir, src), os.path.join("/input", src),
                          os.path.join(case_dir, os.path.basename(src)),
                          os.path.join("/input", os.path.basename(src))]
            if not any(os.path.isfile(c) for c in candidates):
                warnings.append("citation-source-missing: %s" % src)
        if not sources:
            non_task = [m for m in materials
                        if os.path.basename(m) not in ("case.json", "task.md")]
            if not non_task:
                warnings.append("citation-source-unverified: no paper/material document supplied for citations")
        if isinstance(ledger, list) and ledger:
            verified = [e for e in ledger if isinstance(e, dict) and e.get("verified") is True]
            if not verified:
                warnings.append("ledger-unverified: no claim marked verified with a source quote")

        # time budget
        budget = plan.get("time_budget_min")
        durations = [s.get("duration_sec") or s.get("time_sec") for s in plan_slides]
        if budget is not None:
            if all(d is not None for d in durations) and plan_slides:
                total = sum(float(d) for d in durations)
                if abs(total - float(budget) * 60) > 1.0:
                    blockers.append("time-budget: sum duration_sec %.1f != budget %.1f sec" % (
                        total, float(budget) * 60))
            else:
                warnings.append("time-budget: per-slide duration_sec missing; cannot verify %.1f min budget" % float(budget))

        # template fidelity when template supplied
        if args.template and create_like and not os.path.isfile(args.template):
            blockers.append("template-missing: %s" % args.template)
        elif args.template and create_like and os.path.isfile(args.template):
            try:
                with zipfile.ZipFile(args.template) as tz, zipfile.ZipFile(pptx_path) as oz:
                    tp = ET.fromstring(tz.read("ppt/presentation.xml"))
                    op = ET.fromstring(oz.read("ppt/presentation.xml"))
                    ts = tp.find(".//" + P_NS + "sldSz")
                    osz = op.find(".//" + P_NS + "sldSz")
                    if ts is not None and osz is not None and (
                            ts.get("cx") != osz.get("cx") or ts.get("cy") != osz.get("cy")):
                        blockers.append("template-size: slide size differs from template")
                    t_masters = sum(1 for n in tz.namelist() if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n))
                    o_masters = sum(1 for n in oz.namelist() if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n))
                    if t_masters != o_masters:
                        blockers.append("template-masters: master count %d != template %d" % (o_masters, t_masters))
            except Exception as e:
                warnings.append("template-fidelity: could not compare (%s)" % e)

    blockers = list(dict.fromkeys(blockers))
    warnings = list(dict.fromkeys(warnings))
    ok = not blockers
    report = {"ok": ok, "checks": checks, "blockers": blockers, "warnings": warnings,
              "summary": {"slides": len(slides), "pdf_pages": pdf.get("pages"),
                          "previews": len(previews),
                          "editable_tables": sum(1 for s in slides if s["has_table"]) if slides else 0}}
    report_path = args.report or os.path.join(args.output, "validation.json")
    os.makedirs(os.path.dirname(report_path) or ".", exist_ok=True)
    with open(report_path, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=2)

    # backfill result.json with this validation report and keep status honest
    if os.path.isfile(result_path):
        try:
            with open(result_path, "r", encoding="utf-8") as fh:
                res = json.load(fh)
            res["validation"] = os.path.abspath(report_path)
            if isinstance(build_status, dict) and build_status.get("ok") is False:
                res["status"] = "failed"
            elif not ok and res.get("status") == "complete":
                res["status"] = "partial"
            if not ok:
                exceptions = res.get("exceptions") or []
                for b in blockers:
                    if b not in exceptions:
                        exceptions.append("validation: " + b)
                res["exceptions"] = exceptions
            if warnings:
                exceptions = res.get("exceptions") or []
                for w in warnings:
                    tag = "validation warning: " + w
                    if tag not in exceptions:
                        exceptions.append(tag)
                res["exceptions"] = exceptions
            with open(result_path, "w", encoding="utf-8") as fh:
                json.dump(res, fh, ensure_ascii=False, indent=2)
        except Exception:
            pass

    print(json.dumps(report, ensure_ascii=False))
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
