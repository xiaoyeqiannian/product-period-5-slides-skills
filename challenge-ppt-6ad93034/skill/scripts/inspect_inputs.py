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
import json
import os
import re
import zipfile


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
                      ("slide-workorder.json", "workorder")):
        p = os.path.join(args.input, name)
        if os.path.isfile(p):
            if name.endswith(".json"):
                try:
                    result[key] = json.loads(_read_text(p))
                except Exception as e:
                    result[key] = {"_read_error": str(e)}
            else:
                result[key] = {"raw": _read_text(p)}

    result["pptx"] = _inspect_ppts(args.input)
    os.makedirs(os.path.dirname(args.out) or ".", exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as fh:
        json.dump(result, fh, ensure_ascii=False, indent=2)
    print(json.dumps({"ok": True, "out": args.out, "pptx": result["pptx"]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())