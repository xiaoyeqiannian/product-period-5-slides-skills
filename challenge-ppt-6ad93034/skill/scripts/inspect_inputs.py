#!/usr/bin/env python3
"""Read-only input inventory + real PPTX package inspection (stdlib only).

Walks /input, reads case.json / task.md / material / workorder, and opens real
PPTX packages with zipfile to report slide size, theme fonts/colours, master and
layout counts and existing slide/notes counts. This is also the template-fidelity
oracle used to falsify "did the deck inherit the template?".

Usage:
  python3 inspect_inputs.py --input /input --out /app/work/inputs-inspection.json
"""
import argparse
import ast
import json
import os
import re
import zipfile


def _text_of(value):
    """Flatten a parsed JSON value or raw task dict into newline text."""
    if isinstance(value, str):
        return value
    if isinstance(value, dict):
        if "raw" in value and isinstance(value["raw"], str):
            return value["raw"]
        return "\n".join("%s: %s" % (k, _text_of(v)) for k, v in value.items())
    if isinstance(value, list):
        return "\n".join(_text_of(v) for v in value)
    if value is None:
        return ""
    return str(value)


def _parse_table_cells_obj(obj, out):
    """Find a literal cells matrix inside material/workorder JSON, if present."""
    if isinstance(obj, dict):
        for key in ("cells", "table_cells", "tableCells"):
            val = obj.get(key)
            if isinstance(val, list) and val and all(isinstance(r, list) for r in val):
                out.append([[str(c) for c in row] for row in val])
        tbl = obj.get("table")
        if isinstance(tbl, dict):
            _parse_table_cells_obj(tbl, out)
        for v in obj.values():
            if isinstance(v, (dict, list)):
                _parse_table_cells_obj(v, out)
    elif isinstance(obj, list):
        for v in obj:
            if isinstance(v, (dict, list)):
                _parse_table_cells_obj(v, out)


def parse_requirements(task_text, material_obj=None, workorder_obj=None, files=None):
    """Best-effort structured extraction of task constraints (never invents one).

    Only returns a field when an explicit pattern/key was actually found; each
    parsed value includes the matched evidence text or source, so the agent can
    verify it against the raw task.
    """
    text = task_text or ""
    req = {"source_text_chars": len(text)}
    # ---- mode --------------------------------------------------------------
    m = re.search(r"\bmode\b\s*[:=]\s*(create|edit|adapt)\b", text, re.I)
    if m:
        req["mode"] = {"value": m.group(1).lower(), "evidence": m.group(0)}
    else:
        mode_val, mode_ev = None, None
        # natural-language fallback: only when an explicit action verb + deck object
        for pat, val in (
            (r"\b(?:adapt|convert|transform)\b[^.\n]{0,80}\b(?:slide|deck|presentation)\b", "adapt"),
            (r"\b(?:edit|modify|update|revise|fix)\b[^.\n]{0,80}\b(?:slide|deck|presentation|table)\b", "edit"),
            (r"\b(?:create|build|generate|make|produce)\b[^.\n]{0,80}\b(?:slide|deck|presentation)\b", "create"),
        ):
            mm = re.search(pat, text, re.I)
            if mm:
                mode_val, mode_ev = val, mm.group(0)[:160]
                break
        if not mode_val:
            for pat, val in ((r"(改编|适配|转换)", "adapt"),
                             (r"(编辑|修改|修订)", "edit"),
                             (r"(创建|生成|新建|制作)", "create")):
                cm = re.search(pat, text)
                if cm:
                    mode_val, mode_ev = val, cm.group(0)
                    break
        if mode_val:
            req["mode"] = {"value": mode_val, "evidence": mode_ev}
    # ---- audience ----------------------------------------------------------
    m = re.search(r"\baudience\b\s*[:=]\s*([^.\n;]+)", text, re.I)
    if m:
        req["audience"] = {"value": m.group(1).strip(), "evidence": m.group(0)}
    # ---- time budget -------------------------------------------------------
    for pat in (r"\btime\b\s*[:=]\s*(\d+(?:\.\d+)?)\s*(?:min(?:ute)?s?)\b",
                r"\btime\s+budget\b[^0-9\n]{0,20}(\d+(?:\.\d+)?)",
                r"(\d+(?:\.\d+)?)\s*[\s-]*min(?:ute)?s?\b"):
        m = re.search(pat, text, re.I)
        if m:
            try:
                req["time_budget_min"] = {"value": float(m.group(1)) if "." in m.group(1) else int(m.group(1)),
                                          "evidence": m.group(0)}
            except Exception:
                pass
            break
    if "time_budget_min" not in req:
        cm = re.search(r"(\d+(?:\.\d+)?)\s*分钟", text)
        if cm:
            req["time_budget_min"] = {
                "value": float(cm.group(1)) if "." in cm.group(1) else int(cm.group(1)),
                "evidence": cm.group(0)}
    # ---- exact slide count -------------------------------------------------
    for pat in (r"\bslides?\b\s*[:=]\s*(\d+)\b",
                r"\bexactly\s+(\d+)\s+slides?\b",
                r"\b(\d+)[\s-]+slides?\b",
                r"\b(\d+)[\s-]+pages?\b"):
        m = re.search(pat, text, re.I)
        if m:
            try:
                req["slide_count"] = {"value": int(m.group(1)), "evidence": m.group(0)}
            except Exception:
                pass
            break
    if "slide_count" not in req:
        for cm in re.finditer(r"(\d+)\s*(?:页|张)\s*(?:幻灯片|PPT|ppt)?", text):
            if "第" in text[max(0, cm.start() - 3):cm.start()]:
                continue
            req["slide_count"] = {"value": int(cm.group(1)), "evidence": cm.group(0)}
            break
    # ---- language ----------------------------------------------------------
    m = re.search(r"\blanguage\b\s*[:=]\s*([A-Za-z][A-Za-z-]*)", text, re.I)
    if not m:
        m = re.search(r"\bin\s+(English|Chinese|Spanish|French|German|Japanese)\b", text, re.I)
    if not m:
        m = re.search(r"(中文|汉语)", text)
        if m:
            req["language"] = {"value": "chinese", "evidence": m.group(0)}
    if m and "language" not in req:
        val = m.group(1)
        if m.lastindex and m.lastindex >= 1 and m.groups():
            val = m.group(m.lastindex)
        req["language"] = {"value": val.lower(), "evidence": m.group(0)}
    # ---- requested edits (edit/adapt) -------------------------------------
    edits = []
    seen = set()
    change_hint = re.compile(r"\b(change|replace|update|edit)\b|改为|改成|替换为|变为|更新为", re.I)
    for sent in re.split(r"(?<=[.!?;])\s+|\n+", text):
        if not change_hint.search(sent):
            continue
        slide_m = re.search(r"\bslide\s+(\d+)\b|第\s*(\d+)\s*页", sent, re.I)
        if slide_m:
            slide_no = int(slide_m.group(1) or slide_m.group(2))
        else:
            slide_no = None
        pairs = []
        for pat in (r"\bchange\s+['\"]?([^'\"\s,;]+)['\"]?\s*(?:->|→|=>|\bto\b)\s*['\"]?([^'\"\s,;]+)",
                    r"\b(?:from\s+)?['\"]?([A-Za-z0-9][\w.,%+-]*)['\"]?\s*(?:->|→|=>)\s*['\"]?([A-Za-z0-9][\w.,%+-]*)",
                    r"\bfrom\s+['\"]?([^'\"\s,;]+)['\"]?\s+to\s+['\"]?([^'\"\s,;]+)",
                    r"(?:将|把)\s*['\"]?([^'\"\s,;，；。！？]+)['\"]?\s*(?:改为|改成|替换为|变为|更新为)\s*['\"]?([^'\"\s,;，；。！？]+)",
                    r"['\"]?([A-Za-z0-9][\w.,%+-]*)['\"]?\s*(?:改为|改成|替换为|变为|更新为)\s*['\"]?([A-Za-z0-9][\w.,%+-]*)['\"]?"):
            for pm in re.finditer(pat, sent, re.I):
                pairs.append((pm.group(1).strip().rstrip(".,;。！？、"),
                              pm.group(2).strip().rstrip(".,;。！？、")))
        if not pairs:
            continue
        # an explicit "only"/"leave unchanged" sentence still expresses the edit;
        # drop generic word pairs when a numeric pair exists in the same sentence.
        numeric = [p for p in pairs if re.search(r"\d", p[0]) and re.search(r"\d", p[1])]
        use = numeric or pairs[:1]
        for find, repl in use:
            if not find or not repl or find.lower() == repl.lower():
                continue
            key = (slide_no, find, repl)
            if key in seen:
                continue
            seen.add(key)
            row = {"find": find, "replace": repl, "evidence": sent.strip()[:240]}
            if slide_no is not None:
                row["slide_number"] = slide_no
                row["slide_index"] = slide_no - 1
            edits.append(row)
    if edits:
        req["edits"] = edits
    # ---- literal table cells ----------------------------------------------
    cells_list = []
    for obj in (material_obj, workorder_obj):
        if isinstance(obj, (dict, list)):
            _parse_table_cells_obj(obj, cells_list)
    row_map = {}
    for rm in re.finditer(r"\brow\s*(\d+)\s*=\s*(\[[^\]]*\])", text, re.I):
        try:
            val = ast.literal_eval(rm.group(2))
            if isinstance(val, list):
                row_map[int(rm.group(1))] = [str(c) for c in val]
                req.setdefault("table_cells_evidence", []).append(rm.group(0))
        except Exception:
            continue
    if row_map:
        cells_list.append([row_map[k] for k in sorted(row_map)])
    for cm in re.finditer(r"\bcells?\s*[:=]\s*(\[\[.*?\]\])", text, re.I):
        try:
            val = ast.literal_eval(cm.group(1))
            if isinstance(val, list) and val and all(isinstance(r, list) for r in val):
                cells_list.append([[str(c) for c in r] for r in val])
        except Exception:
            continue
    for cells in cells_list:
        req["table_cells"] = {"value": cells,
                              "evidence": req.get("table_cells_evidence") or "material/workorder cells"}
        break
    m = re.search(r"\b(\d+)\s*[x×]\s*(\d+)\s*(?:table|summary|result)", text, re.I)
    if m:
        req["table_shape"] = {"value": [int(m.group(1)), int(m.group(2))], "evidence": m.group(0)}
    # ---- pptx file names referenced by the task ---------------------------
    pptx_names = sorted(set(re.findall(r"[A-Za-z0-9_./-]+\.pptx", text, re.I)))
    if pptx_names:
        req["pptx_references"] = pptx_names
    # existing files under input (relative paths)
    if files is not None:
        cols = [f["path"] for f in files if str(f.get("path", "")).lower().endswith(".pptx")]
        if cols:
            req["available_pptx"] = cols
    return req


def _read_text(path, limit=200000):
    try:
        with open(path, "r", encoding="utf-8", errors="replace") as fh:
            return fh.read(limit)
    except Exception as e:
        return f"[unreadable: %s]" % e


def _xml_tag(text, tag):
    m = re.search(r"<%s\b([^>]*)>" % tag, text)
    if not m:
        return {}
    attrs = dict(re.findall(r'([\w:]+)="([^"]*)"', m.group(1)))
    return attrs


def inspect_pptx(path):
    if not os.path.isfile(path):
        return {"exists": False}
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            slds = [n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)]
            layouts = [n for n in names if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)]
            masters = [n for n in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)]
            themes = [n for n in names if re.match(r"ppt/theme/theme\d+\.xml$", n)]
            notes = [n for n in names if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)]
            pres = z.read("ppt/presentation.xml").decode("utf-8", "replace") if "ppt/presentation.xml" in names else ""
            theme_xml = z.read(themes[0]).decode("utf-8", "replace") if themes else ""
            sld_sz = _xml_tag(pres, "p:sldSz")
            latin = re.findall(r'<a:latin\b[^>]*typeface="([^"]+)"', theme_xml)
            ea = re.findall(r'<a:ea\b[^>]*typeface="([^"]+)"', theme_xml)
            cs = re.findall(r'<a:cs\b[^>]*typeface="([^"]+)"', theme_xml)
            # tables: any real editable <a:tbl> in a slide?
            tables = 0
            for s in slds:
                try:
                    if b"<a:tbl" in z.read(s):
                        tables += 1
                except Exception:
                    pass
            return {
                "exists": True,
                "slide_count": len(slds),
                "layout_count": len(layouts),
                "master_count": len(masters),
                "theme_count": len(themes),
                "notes_slide_count": len(notes),
                "slide_width_emu": int(sld_sz.get("cx", 0) or 0),
                "slide_height_emu": int(sld_sz.get("cy", 0) or 0),
                "latin_fonts": latin[:8],
                "ea_fonts": ea[:8],
                "cs_fonts": cs[:8],
                "slides_with_editable_table": tables,
                "_text_present": b"<a:t" in z.read("ppt/presentation.xml", "x") if False else True,
            }
    except Exception as e:
        return {"exists": True, "error": str(e)}


def _inspect_ppts(base):
    out = {}
    for root, _dirs, files in os.walk(base):
        for f in sorted(files):
            if f.lower().endswith(".pptx"):
                full = os.path.join(root, f)
                rel = os.path.relpath(full, base)
                out[rel] = inspect_pptx(full)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--out", default="/app/work/inputs-inspection.json")
    args = ap.parse_args()

    result = {
        "input_root": os.path.abspath(args.input),
        "case": None,
        "task": None,
        "material": None,
        "workorder": None,
        "files": [],
        "pptx": {},
    }
    for root, dirs, files in os.walk(args.input):
        dirs.sort()
        for f in sorted(files):
            full = os.path.join(root, f)
            rel = os.path.relpath(full, args.input)
            result["files"].append({"path": rel, "size": os.path.getsize(full)})
    case_json = os.path.join(args.input, "case.json")
    if os.path.isfile(case_json):
        try:
            result["case"] = json.loads(_read_text(case_json))
        except Exception as e:
            result["case"] = {"_read_error": str(e)}
    for name, key in (("task.md", "task"), ("task.json", "task"),
                      ("material.json", "material"),
                      ("artifacts/slide-workorder.json", "workorder"),
                      ("slide-workorder.json", "workorder"),
                      ("workorder.json", "workorder")):
        p = os.path.join(args.input, name)
        if os.path.isfile(p):
            if name.endswith(".json"):
                try:
                    result[key] = json.loads(_read_text(p))
                except Exception as e:
                    result[key] = {"_read_error": str(e)}
            else:
                result[key] = {"raw": _read_text(p)}

    # fall back to any nested workorder/material file when canonical names differ
    if result["workorder"] is None or result["material"] is None:
        for root, dirs, files in os.walk(args.input):
            dirs.sort()
            for f in sorted(files):
                low = f.lower()
                if result["material"] is None and low.startswith("material") and low.endswith(".json"):
                    try:
                        result["material"] = json.loads(_read_text(os.path.join(root, f)))
                    except Exception:
                        pass
                if result["workorder"] is None and "workorder" in low and low.endswith(".json"):
                    try:
                        result["workorder"] = json.loads(_read_text(os.path.join(root, f)))
                    except Exception:
                        pass

    # structured task constraints (best effort; evidence-backed, never invented)
    task_text = _text_of(result.get("task"))
    task_text += "\n" + _text_of(result.get("material")) + "\n" + _text_of(result.get("workorder"))
    result["requirements"] = parse_requirements(
        task_text, result.get("material"), result.get("workorder"), result["files"])

    result["pptx"] = _inspect_ppts(args.input)
    os.makedirs(os.path.dirname(args.out) or ".", exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as fh:
        json.dump(result, fh, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": True, "out": args.out, "pptx": result["pptx"],
                      "requirements": result["requirements"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())