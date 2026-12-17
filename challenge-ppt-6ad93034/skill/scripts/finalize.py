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


PLACEHOLDER_CASE_IDS = {"", "runtime-assigned", "placeholder", "unknown", "case_id"}


def _cite_list(slide):
    out = []
    for c in (slide or {}).get("citations") or []:
        if isinstance(c, dict):
            loc = str(c.get("locator") or c.get("claim_id") or "").strip()
            if loc:
                out.append(loc)
        elif str(c).strip():
            out.append(str(c).strip())
    return out


def _first_existing(paths):
    for p in paths:
        if p and os.path.isfile(p):
            return p
    return None


def _case_dir(case_path):
    if case_path:
        d = os.path.dirname(os.path.abspath(case_path))
        if os.path.isdir(d):
            return d
    return "/input" if os.path.isdir("/input") else None


def _find_base_decks(case_dir):
    template = starting = None
    if case_dir and os.path.isdir(case_dir):
        template = _first_existing([
            os.path.join(case_dir, "target-template.pptx"),
            os.path.join(case_dir, "template.pptx"),
        ])
        starting = _first_existing([
            os.path.join(case_dir, "starting-deck.pptx"),
            os.path.join(case_dir, "starting.pptx"),
        ])
        for f in sorted(os.listdir(case_dir)):
            low = f.lower()
            if not low.endswith(".pptx"):
                continue
            full = os.path.join(case_dir, f)
            if template is None and "template" in low:
                template = full
            if starting is None and "starting" in low:
                starting = full
    return template, starting


def _theme_info(path):
    import re as _re
    import zipfile as _zf
    from xml.etree import ElementTree as _ET
    p_ns = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    info = {"ok": False, "masters": 0, "layouts": 0, "themes": [],
            "latin": [], "ea": [], "cs": [], "color_scheme": 0,
            "footer_placeholders": 0, "slide_width": 0, "slide_height": 0}
    try:
        with _zf.ZipFile(path) as z:
            names = z.namelist()
            info["masters"] = sum(1 for n in names if _re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n))
            info["layouts"] = sum(1 for n in names if _re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n))
            info["themes"] = sorted(n for n in names if _re.match(r"ppt/theme/theme\d+\.xml$", n))
            if "ppt/presentation.xml" in names:
                pres = _ET.fromstring(z.read("ppt/presentation.xml"))
                sld = pres.find(".//" + p_ns + "sldSz")
                if sld is not None:
                    info["slide_width"] = int(sld.get("cx", 0) or 0)
                    info["slide_height"] = int(sld.get("cy", 0) or 0)
            if info["themes"]:
                text = z.read(info["themes"][0]).decode("utf-8", "replace")
                info["latin"] = _re.findall(r'<a:latin\b[^>]*typeface="([^"]+)"', text)[:8]
                info["ea"] = _re.findall(r'<a:ea\b[^>]*typeface="([^"]+)"', text)[:8]
                info["cs"] = _re.findall(r'<a:cs\b[^>]*typeface="([^"]+)"', text)[:8]
                info["color_scheme"] = len(_re.findall(r"<a:(?:srgbClr|sysClr)\b", text))
            footer = 0
            for n in names:
                if _re.match(r"ppt/(slideMasters/slideMaster\d+|slideLayouts/slideLayout\d+|slides/slide\d+)\.xml$", n):
                    xml = z.read(n).decode("utf-8", "replace")
                    footer += len(_re.findall(r'<p:ph\b[^>]*type="(?:ftr|dt|sldNum)"', xml))
            info["footer_placeholders"] = footer
            info["ok"] = True
    except Exception as e:
        info["error"] = str(e)
    return info


def _compare_parts(base_path, out_path):
    """Return (ok|None, evidence) comparing masters/layouts/theme/sldSz to base."""
    import re as _re
    import zipfile as _zf
    from xml.etree import ElementTree as _ET
    p_ns = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    diffs = []
    ev = []
    try:
        with _zf.ZipFile(base_path) as bz, _zf.ZipFile(out_path) as oz:
            bnames, onames = set(bz.namelist()), set(oz.namelist())
            for label, pat in (("masters", r"ppt/slideMasters/slideMaster\d+\.xml$"),
                               ("layouts", r"ppt/slideLayouts/slideLayout\d+\.xml$")):
                b = sorted(n for n in bnames if _re.match(pat, n))
                o = sorted(n for n in onames if _re.match(pat, n))
                ev.append("%s=%d" % (label, len(o)))
                if len(b) != len(o):
                    diffs.append("%s %d!=%d" % (label, len(o), len(b)))
            b_sz = _ET.fromstring(bz.read("ppt/presentation.xml")).find(".//" + p_ns + "sldSz")
            o_sz = _ET.fromstring(oz.read("ppt/presentation.xml")).find(".//" + p_ns + "sldSz")
            if b_sz is not None and o_sz is not None:
                ev.append("sldSz=%sx%s" % (o_sz.get("cx"), o_sz.get("cy")))
                if (b_sz.get("cx"), b_sz.get("cy")) != (o_sz.get("cx"), o_sz.get("cy")):
                    diffs.append("slide size changed")
            for n in sorted(bnames):
                if _re.match(r"ppt/theme/theme\d+\.xml$", n):
                    if n not in onames:
                        diffs.append("missing %s" % n)
                    elif bz.read(n) != oz.read(n):
                        diffs.append("%s bytes changed" % n)
            ev.append("theme_bytes_checked=%d" % sum(1 for n in bnames if _re.match(r"ppt/theme/theme\d+\.xml$", n)))
    except Exception as e:
        return None, "could not compare parts: %s" % e
    return (len(diffs) == 0, "; ".join(ev + (["diffs: " + ", ".join(diffs)] if diffs else [])))


def _png_size(path):
    try:
        with open(path, "rb") as fh:
            head = fh.read(24)
        if len(head) >= 24 and head[:8] == b"\x89PNG\r\n\x1a\n" and head[12:16] == b"IHDR":
            return (int.from_bytes(head[16:20], "big"), int.from_bytes(head[20:24], "big"))
    except Exception:
        pass
    return None


def refresh_compliance(result_path, output_dir=None, case_path=None):
    """(Re)compute comprehensive compliance_checks from observed artifacts.

    Called by finalize.py after writing result.json and by validate_delivery.py
    after validation, so the final result.json always carries up-to-date
    pass/fail/unknown checks with observed evidence.
    """
    output_dir = output_dir or os.path.dirname(os.path.abspath(result_path))
    result = _load_json(result_path, {}) or {}
    case = _load_json(case_path, {}) if case_path else {}
    case_dir = _case_dir(case_path)
    try:
        import validate_delivery as _vd
    except Exception:
        _vd = None
    task_req = {}
    if _vd is not None:
        try:
            task_req = _vd._load_task_requirements(case_dir) or {}
        except Exception:
            task_req = {}
    validation = _load_json(result.get("validation") or os.path.join(output_dir, "validation.json"), None)
    if isinstance(validation, dict) and isinstance(validation.get("task_requirements"), dict) and not task_req:
        task_req = validation["task_requirements"]
    build_status = _load_json(os.path.join(output_dir, "build-status.json"), None)
    plan = _load_json(os.path.join(output_dir, "slide-plan.json"), None)
    change_log = _load_json(os.path.join(output_dir, "change-log.json"), None)
    ledger = _load_json(os.path.join(output_dir, "claim-source-ledger.json"), None)
    if isinstance(ledger, dict):
        ledger = ledger.get("entries") or ledger.get("claims") or []
    pptx_path = result.get("editable_source") or os.path.join(output_dir, "presentation.pptx")
    if not os.path.isfile(pptx_path):
        pptx_path = os.path.join(output_dir, "presentation.pptx")
    parsed = None
    if _vd is not None and os.path.isfile(pptx_path):
        try:
            parsed = _vd.parse_pptx(pptx_path)
        except Exception:
            parsed = None
    slides_info = (parsed or {}).get("slides") or []
    slide_count = len(slides_info)
    plan_slides = plan.get("slides") if isinstance(plan, dict) else None
    if not isinstance(plan_slides, list):
        plan_slides = []
    build_mode = build_status.get("mode") if isinstance(build_status, dict) else None
    plan_mode = plan.get("mode") if isinstance(plan, dict) else None
    task_mode = (task_req.get("mode") or {}).get("value")
    mode = task_mode or build_mode or plan_mode
    if not mode and isinstance(plan, dict):
        mode = "edit" if plan.get("edits") or plan.get("results_slide") is not None else "create"
    template, starting = _find_base_decks(case_dir)
    base_deck = starting if mode in ("edit", "adapt") and starting else template
    checks = []

    def add(requirement, status, evidence):
        checks.append({"requirement": requirement, "status": status, "evidence": evidence})

    # 1. build completed
    if isinstance(build_status, dict):
        add("build_completed", "pass" if build_status.get("ok") is not False else "fail",
            build_status.get("engine") or build_status.get("error") or "")
    else:
        add("build_completed", "unknown", "build-status.json absent")

    # 2. result contract
    cid = result.get("case_id", "")
    contract = case.get("output_contract") or {}
    missing_contract = [k for k in contract.keys() if k not in result]
    if cid in PLACEHOLDER_CASE_IDS or not cid:
        add("output_contract", "fail", "placeholder/missing case_id %r" % cid)
    elif missing_contract:
        add("output_contract", "fail", "missing output_contract fields: %s" % missing_contract)
    else:
        add("output_contract", "pass", "case_id=%s; contract_fields=%s" % (cid, sorted(contract.keys())))

    # 3. mode
    if task_mode and (build_mode or plan_mode):
        observed = build_mode or plan_mode
        add("mode", "pass" if observed == task_mode else "fail",
            "task=%s observed=%s" % (task_mode, observed))
    elif mode:
        add("mode", "pass", "observed=%s" % mode)
    else:
        add("mode", "unknown", "no mode recorded in build-status.json or slide-plan.json")

    # 4. audience
    task_aud = (task_req.get("audience") or {}).get("value")
    plan_aud = plan.get("audience") if isinstance(plan, dict) else None
    if task_aud and plan_aud:
        ok_aud = (str(task_aud).strip().lower() in str(plan_aud).strip().lower() or
                  str(plan_aud).strip().lower() in str(task_aud).strip().lower())
        add("audience", "pass" if ok_aud else "fail", "task=%r plan=%r" % (task_aud, plan_aud))
    elif plan_aud:
        add("audience", "pass", "plan=%r" % plan_aud)
    elif task_aud:
        add("audience", "unknown", "task requires audience %r; plan does not declare it" % task_aud)
    else:
        add("audience", "unknown", "no audience requirement or plan field found")

    # 5. time allocation
    task_budget = (task_req.get("time_budget_min") or {}).get("value")
    plan_budget = plan.get("time_budget_min") if isinstance(plan, dict) else None
    durations = [s.get("duration_sec") or s.get("time_sec") for s in plan_slides] if plan_slides else []
    ref_budget = task_budget if task_budget is not None else plan_budget
    if (ref_budget is not None and plan_budget is not None and task_budget is not None
            and abs(float(plan_budget) - float(task_budget)) > 0.01):
        add("time_allocation", "fail", "plan budget %.1f != task budget %.1f min" % (
            float(plan_budget), float(task_budget)))
    elif ref_budget is not None:
        if durations and len(plan_slides) == slide_count and all(d is not None for d in durations):
            total = sum(float(d) for d in durations)
            expected = float(ref_budget) * 60
            add("time_allocation", "pass" if abs(total - expected) <= 1.0 else "fail",
                "sum_duration_sec=%.1f budget_sec=%.1f across %d slides" % (total, expected, len(durations)))
        else:
            add("time_allocation", "unknown",
                "budget=%.1f min but per-slide duration_sec missing/incomplete" % float(ref_budget))
    else:
        add("time_allocation", "unknown", "no time budget declared in task or plan")

    # 6. exact slide count
    task_count = (task_req.get("slide_count") or {}).get("value")
    plan_declared = plan.get("slide_count") if isinstance(plan, dict) else None
    expected_count = task_count if task_count is not None else (
        plan_declared if plan_declared is not None else (
            len(plan_slides) if mode == "create" and plan_slides else None))
    if expected_count is None:
        add("exact_slide_count", "unknown", "deck has %d slides; no task/plan count to compare" % slide_count)
    else:
        add("exact_slide_count", "pass" if slide_count == int(expected_count) else "fail",
            "deck=%d expected=%s" % (slide_count, expected_count))

    # 7. source preservation (edit/adapt)
    if mode in ("edit", "adapt"):
        if starting and os.path.isfile(pptx_path) and _vd is not None:
            sb, _sw = _vd._starting_preservation(starting, pptx_path, change_log)
            if sb:
                add("source_preservation", "fail", "; ".join(sb))
            else:
                touched = sorted({e.get("slide_index") for e in (change_log or [])
                                  if isinstance(e, dict) and isinstance(e.get("slide_index"), int)})
                add("source_preservation", "pass",
                    "untouched slide XML byte-identical to starting deck; touched slides=%s" % touched)
        else:
            add("source_preservation", "unknown", "starting deck not found or pptx unreadable")
    else:
        add("source_preservation", "pass", "create mode: no starting deck to preserve")

    # 8. template / master / layout inheritance
    tinfo = _theme_info(pptx_path) if os.path.isfile(pptx_path) else {"ok": False}
    if base_deck and os.path.isfile(base_deck) and os.path.isfile(pptx_path):
        ok_parts, ev_parts = _compare_parts(base_deck, pptx_path)
        if ok_parts is None:
            add("template_master_layout_inheritance", "unknown", ev_parts)
        else:
            add("template_master_layout_inheritance", "pass" if ok_parts else "fail", ev_parts)
    else:
        add("template_master_layout_inheritance", "unknown",
            "base template/starting deck not found; output masters=%s layouts=%s themes=%s" % (
                tinfo.get("masters"), tinfo.get("layouts"), len(tinfo.get("themes") or [])))

    # 9. fonts
    if tinfo.get("ok") and (tinfo.get("latin") or tinfo.get("ea") or tinfo.get("cs")):
        add("fonts", "pass", "theme latin=%s ea=%s cs=%s" % (
            tinfo.get("latin"), tinfo.get("ea"), tinfo.get("cs")))
    elif tinfo.get("ok"):
        add("fonts", "fail", "no theme font faces found")
    else:
        add("fonts", "unknown", "pptx unreadable")

    # 10. colours
    if tinfo.get("ok"):
        add("colours", "pass" if (tinfo.get("color_scheme") or 0) > 0 else "fail",
            "theme colour entries=%s" % tinfo.get("color_scheme"))
    else:
        add("colours", "unknown", "pptx unreadable")

    # 11. footers
    if tinfo.get("ok"):
        base_info = _theme_info(base_deck) if base_deck and os.path.isfile(base_deck) else None
        if base_info and base_info.get("ok"):
            bf = base_info.get("footer_placeholders", 0)
            of = tinfo.get("footer_placeholders", 0)
            add("footers", "pass" if of >= bf else "fail",
                "footer placeholders output=%s base=%s (inherited via master/layouts)" % (of, bf))
        else:
            add("footers", "pass", "footer placeholders=%s (no base deck to compare)" % tinfo.get("footer_placeholders"))
    else:
        add("footers", "unknown", "pptx unreadable")

    # 12. notes
    actual_notes = [i for i, s in enumerate(slides_info) if (s.get("notes") or "").strip()]
    if plan_slides:
        if mode == "create" and len(plan_slides) == slide_count:
            required_notes = [i for i, s in enumerate(plan_slides)
                              if (s.get("notes") or "").strip() or _cite_list(s)]
            missing_notes = [i + 1 for i in required_notes if i not in actual_notes]
            add("notes", "fail" if missing_notes else "pass",
                "notes_slides=%d required=%d missing=%s" % (len(actual_notes), len(required_notes), missing_notes))
        else:
            required_notes = []
            for s in plan_slides:
                idx = s.get("slide_index")
                if isinstance(idx, int) and ((s.get("notes") or "").strip() or _cite_list(s)):
                    required_notes.append(idx)
            missing_notes = [i + 1 for i in required_notes if i not in actual_notes]
            add("notes", "fail" if missing_notes else "pass",
                "notes_slides=%d planned_note_slides=%d missing=%s" % (
                    len(actual_notes), len(required_notes), missing_notes))
    else:
        add("notes", "pass" if actual_notes else "unknown", "notes_slides=%d" % len(actual_notes))

    # 13. evidence mapping
    ledger_list = ledger if isinstance(ledger, list) else []
    verified_entries = [e for e in ledger_list if isinstance(e, dict)
                        and (e.get("locator") or e.get("quote") or e.get("source"))]
    missing_locators = []
    planned_citation_slides = []
    for pos, s in enumerate(plan_slides):
        cites = _cite_list(s)
        if not cites:
            continue
        idx = s.get("slide_index")
        if not isinstance(idx, int):
            idx = pos if mode == "create" else None
        if idx is None:
            continue
        planned_citation_slides.append(idx)
        notes = ""
        if 0 <= idx < len(slides_info):
            notes = slides_info[idx].get("notes") or ""
        for loc in cites:
            if loc and loc not in notes:
                missing_locators.append({"slide": idx + 1, "locator": loc})
    if not ledger_list:
        add("evidence_mapping", "fail", "claim-source-ledger.json missing or empty")
    elif missing_locators:
        add("evidence_mapping", "fail", "citation locators missing from notes: %s" % missing_locators)
    else:
        add("evidence_mapping", "pass",
            "ledger_entries=%d with_locator_or_source=%d; planned_citation_slides=%s all locators in notes" % (
                len(ledger_list), len(verified_entries), planned_citation_slides))

    # 14. editability
    planned_tables = sum(1 for s in plan_slides if s.get("table"))
    if isinstance(plan, dict) and plan.get("table") and planned_tables == 0:
        planned_tables = 1
    actual_tables = sum(1 for s in slides_info if s.get("has_table"))
    if parsed is not None and parsed.get("ok") and os.path.isfile(pptx_path):
        if planned_tables and actual_tables < 1:
            add("editability", "fail", "planned editable table missing; actual tables=0")
        else:
            add("editability", "pass",
                "pptx_ooxml ok; slides=%d editable_tables=%d planned_tables=%d" % (
                    slide_count, actual_tables, planned_tables))
    else:
        add("editability", "fail" if not os.path.isfile(pptx_path) else "unknown",
            "pptx missing or unreadable")

    # 15. export
    pdf = result.get("export_artifact")
    if pdf and os.path.isfile(pdf):
        try:
            import re as _re
            with open(pdf, "rb") as fh:
                data = fh.read()
            pages = len(_re.findall(rb"/Type\s*/Page\b", data))
            ok_pdf = data.startswith(b"%PDF") and pages > 0 and (slide_count == 0 or pages == slide_count)
            add("export", "pass" if ok_pdf else "fail",
                "pdf_pages=%d deck_slides=%d header_ok=%s" % (pages, slide_count, data.startswith(b"%PDF")))
        except Exception as e:
            add("export", "fail", "pdf unreadable: %s" % e)
    else:
        add("export", "fail", "presentation.pdf missing")

    # 16. rendering (per-slide PNG previews)
    previews = result.get("previews") or []
    if previews:
        valid = [p for p in previews if _png_size(p)]
        ok_prev = len(previews) == slide_count and len(valid) == len(previews)
        add("rendering", "pass" if ok_prev else "fail",
            "previews=%d valid_png=%d deck_slides=%d" % (len(previews), len(valid), slide_count))
    else:
        add("rendering", "fail", "no previews/slide-*.png produced")

    # 17. validation
    if isinstance(validation, dict):
        add("validation_ok", "pass" if validation.get("ok") else "fail",
            "blockers=%s warnings=%s" % (validation.get("blockers"), validation.get("warnings")))
    else:
        add("validation_ok", "unknown", "validation.json not yet generated")

    result["compliance_checks"] = checks
    with open(result_path, "w", encoding="utf-8") as fh:
        json.dump(result, fh, ensure_ascii=False, indent=2)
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
    explicit_compliance = extra.get("compliance_checks")
    if explicit_compliance:
        result["compliance_checks"] = explicit_compliance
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
    if not explicit_compliance:
        try:
            result["compliance_checks"] = refresh_compliance(out_path, args.output, args.case)
        except Exception as e:
            result["exceptions"] = list(result.get("exceptions") or []) + [
                "compliance-refresh: %s" % e]
            with open(out_path, "w", encoding="utf-8") as fh:
                json.dump(result, fh, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": True, "out": out_path, "status": status,
                      "editable": editable, "export": export, "previews": previews,
                      "compliance_checks": len(result.get("compliance_checks") or [])},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
