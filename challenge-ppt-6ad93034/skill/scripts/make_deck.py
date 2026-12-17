#!/usr/bin/env python3
"""Deterministic, template-faithful academic deck builder/editor.

Primary path (python-pptx available): reuse the real template PPTX (create) or the
real starting deck (edit/adapt) so slide size, theme, masters and layouts are
inherited, then fill content, editable tables, figures and speaker notes.

Key guarantees:
  * create mode emits exactly len(plan["slides"]) slides (extra template slides removed);
  * a slide may carry both a results table and a source figure; they are laid out
    side-by-side without overlapping each other or the body text;
  * edit mode touches only the requested slide / target table, preserves all other
    slide and table XML, and replaces text across split runs without losing formatting;
  * notes are updated paragraph-wise so untouched pages keep byte-identical notes XML
    and untouched paragraphs keep their run formatting;
  * a failed build writes build-status.json {"ok": false} so finalize/validate never
    mistake stale artifacts for this run's output.

Usage:
  python3 make_deck.py --plan slide-plan.json \
      [--template target-template.pptx] [--starting starting-deck.pptx] \
      --mode create|edit|adapt --media-root /input --out presentation.pptx
"""
import argparse
import copy
import datetime
import hashlib
import json
import os
import re
import shutil
import zipfile

EMU_IN = 914400
HAS_PPTX = False
try:
    from pptx import Presentation
    from pptx.enum.text import PP_ALIGN
    from pptx.util import Inches, Pt, Emu
    HAS_PPTX = True
except Exception:  # pragma: no cover - degradation path
    Presentation = None


# --------------------------------------------------------------------------- #
# generic helpers
# --------------------------------------------------------------------------- #
def _utc_now():
    return datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _write_json(path, obj):
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)


def _read_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _resolve_path(p, media_root):
    """Resolve a figure path against media_root and the cwd (case-root aware)."""
    if not p:
        return None
    cands = [p]
    if media_root:
        cands.append(os.path.join(media_root, p))
        m = re.sub(r"^(?:input[/\\]+)+", "", p.lstrip("/"))
        if m != p:
            cands.append(os.path.join(media_root, m))
        cands.append(os.path.join(media_root, os.path.basename(p)))
    cands.append(os.path.abspath(p))
    for c in cands:
        if os.path.isfile(c):
            return os.path.abspath(c)
    return None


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


def _cite_map(slide):
    cits = _cite_list(slide)
    return "Citation map: " + "; ".join(cits) if cits else ""


def _split_citation_map(text):
    """Split 'body' from an existing trailing 'Citation map:' line."""
    text = text or ""
    marker = "\nCitation map:"
    idx = text.find(marker)
    if idx >= 0:
        return text[:idx], text[idx + len(marker):].strip()
    if text.startswith("Citation map:"):
        return "", text[len("Citation map:"):].strip()
    return text, None


def _remove_paragraph(p):
    el = p._p
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _remove_shape(shape):
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


# --------------------------------------------------------------------------- #
# python-pptx helpers
# --------------------------------------------------------------------------- #
def _find_placeholder(slide, idxs):
    try:
        for ph in slide.placeholders:
            if ph.placeholder_format.idx in idxs and ph.has_text_frame:
                return ph
    except Exception:
        pass
    return None


def _pick_layout(prs, preferred):
    layouts = list(prs.slide_layouts)
    if preferred:
        for lay in layouts:
            if lay.name and preferred.lower() in lay.name.lower():
                return lay
    for want in ("title and content", "title and text", "section header",
                 "title only", "two content", "blank"):
        for lay in layouts:
            if lay.name and want in lay.name.lower():
                return lay
    return layouts[0] if layouts else None


def _set_title(slide, text, prs):
    title = _find_placeholder(slide, (0, 13))
    if title is not None:
        title.text_frame.text = text or ""
        return title
    if not text:
        return None
    box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4),
                                   prs.slide_width - Inches(1.0), Inches(0.9))
    tf = box.text_frame
    tf.text = text
    tf.paragraphs[0].font.size = Pt(30)
    tf.paragraphs[0].font.bold = True
    return box


def _set_body(slide, bullets, prs, top=None, left=None, width=None, height=None):
    body = _find_placeholder(slide, (1, 2, 14, 15))
    if body is not None:
        shape = body
        if top is None:
            top = body.top if body.top is not None else Inches(1.5)
        if left is None:
            left = body.left if body.left is not None else Inches(0.6)
        if width is None:
            width = body.width if body.width is not None else prs.slide_width - Inches(1.2)
        if height is None:
            height = prs.slide_height - top - Inches(0.4)
        if (body.left != left or body.top != top or
                body.width != width or body.height != height):
            # set all four explicitly: python-pptx writes a partial xfrm if only
            # height is assigned to an inherited placeholder (width would become 0)
            body.left = left
            body.top = top
            body.width = width
            body.height = height
        tf = body.text_frame
        tf.clear()
    else:
        top = top if top is not None else Inches(1.5)
        left = left if left is not None else Inches(0.6)
        width = width if width is not None else prs.slide_width - Inches(1.2)
        height = height if height is not None else prs.slide_height - top - Inches(0.4)
        shape = slide.shapes.add_textbox(left, top, width, height)
        tf = shape.text_frame
        tf.word_wrap = True
        tf.clear()
    bullets = bullets or []
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = str(b)
        p.level = 0
        for run in p.runs:
            run.font.size = Pt(18)
    return shape, top, left, width, height


def _table_shape(table_spec):
    if table_spec.get("cells") is not None:
        rows = [[str(c) for c in row] for row in table_spec["cells"]]
        return len(rows), max((len(r) for r in rows), default=1)
    headers = table_spec.get("headers") or []
    rows = table_spec.get("rows") or []
    merge = bool(table_spec.get("merge_label_value"))
    if merge:
        n_rows = (1 if headers else 0) + len(rows)
        return n_rows, 2
    n_rows = (1 if headers else 0) + len(rows)
    n_cols = max(len(headers), max((len(r) for r in rows), default=1), 1)
    return n_rows, n_cols


def _needed_table_height(table_spec):
    n_rows, _ = _table_shape(table_spec)
    return max(Inches(0.7), int(Inches(0.42) * max(1, n_rows)))


def _clear_all_tables(slide):
    for shape in list(slide.shapes):
        if getattr(shape, "has_table", False) and shape.has_table:
            try:
                _remove_shape(shape)
            except Exception:
                pass


def _clear_non_placeholder_text(slide):
    """Remove residual sample text boxes / table content on reused template slides."""
    for shape in list(slide.shapes):
        try:
            if getattr(shape, "has_table", False) and shape.has_table:
                _remove_shape(shape)
                continue
            if getattr(shape, "has_text_frame", False) and shape.has_text_frame and not shape.is_placeholder:
                if shape.text.strip():
                    shape.text_frame.text = ""
        except Exception:
            continue


def _find_target_table(slide, target_name):
    tables = [sh for sh in slide.shapes if getattr(sh, "has_table", False) and sh.has_table]
    if target_name:
        for sh in tables:
            if sh.name == target_name:
                return sh
    return tables[0] if tables else None


def _add_table(slide, table_spec, top, left, width, height=None):
    """Add a real editable <a:tbl> at the given geometry.

    table_spec supports:
      * cells: literal matrix rendered verbatim (highest precedence)
      * headers + rows (+ optional merge_label_value/unit)
    """
    if not table_spec:
        return None
    if table_spec.get("cells") is not None:
        table_spec = dict(table_spec)
        table_spec["rows"] = [[str(c) for c in row] for row in table_spec["cells"]]
        table_spec["headers"] = []
        table_spec["merge_label_value"] = False
    headers = table_spec.get("headers") or []
    rows = table_spec.get("rows") or []
    merge = bool(table_spec.get("merge_label_value"))
    if not rows and not headers:
        return None
    n_rows, n_cols = _table_shape(table_spec)
    if n_rows < 1:
        return None
    target_h = int(height) if height else _needed_table_height(table_spec)
    if target_h < Inches(0.35):
        target_h = Inches(0.35)
    tf_shape = slide.shapes.add_table(n_rows, n_cols, int(left), int(top), int(width), target_h)
    table = tf_shape.table
    row_h = max(1, int(target_h / n_rows))
    for r in range(n_rows):
        try:
            table.rows[r].height = row_h
        except Exception:
            pass
    try:
        tf_shape.height = row_h * n_rows
    except Exception:
        pass
    col_w = max(1, int(width / n_cols))
    for c in range(n_cols):
        try:
            table.columns[c].width = col_w
        except Exception:
            pass

    def cell(r, c, text):
        tc = table.cell(r, c)
        tc.text = str(text)
        for p in tc.text_frame.paragraphs:
            for run in p.runs:
                run.font.size = Pt(13)

    ri = 0
    if merge:
        if headers:
            cell(0, 0, headers[0] if len(headers) > 0 else "Item")
            cell(0, 1, headers[1] if len(headers) > 1 else "")
            ri = 1
        for r in rows:
            label = r[0] if len(r) > 0 else ""
            value = r[1] if len(r) > 1 else ""
            unit = r[2] if len(r) > 2 else table_spec.get("unit", "")
            cell(ri, 0, f"{label} {value}".strip())
            cell(ri, 1, unit)
            ri += 1
    else:
        if headers:
            for c, h in enumerate(headers):
                cell(0, c, h)
            ri = 1
        for r in rows:
            for c in range(n_cols):
                cell(ri, c, r[c] if c < len(r) else "")
            ri += 1
    return tf_shape


def _add_figure(slide, fig, top, left, max_width, max_height, media_root, prs):
    """Insert a real source figure keeping aspect ratio and caption.

    Returns (picture, error). On a missing/unreadable file returns (None, reason)
    so the caller can record an honest failure instead of a fake success.
    """
    raw = (fig or {}).get("path")
    path = _resolve_path(raw, media_root)
    if not path:
        return None, "figure not found: %s" % (raw,)
    caption = (fig or {}).get("caption") or ""
    loc = (fig or {}).get("locator") or ""
    cap_h = Inches(0.42) if caption else 0
    avail_h = int(max(Inches(0.6), max_height - cap_h))
    max_width = int(max_width)
    try:
        pic = slide.shapes.add_picture(path, int(left), int(top), width=max_width)
        if pic.height > avail_h:
            ratio = pic.width / float(pic.height)
            pic.height = avail_h
            pic.width = int(avail_h * ratio)
        if pic.width > max_width:
            ratio = pic.height / float(pic.width)
            pic.width = max_width
            pic.height = int(max_width * ratio)
        right_limit = int(prs.slide_width - Inches(0.25))
        bottom_limit = int(prs.slide_height - Inches(0.2))
        if pic.left + pic.width > right_limit:
            ratio = pic.height / float(pic.width)
            pic.width = max(1, right_limit - int(pic.left))
            pic.height = int(pic.width * ratio)
        if pic.top + pic.height + cap_h > bottom_limit:
            ratio = pic.width / float(pic.height)
            pic.height = max(1, bottom_limit - int(pic.top) - int(cap_h))
            pic.width = int(pic.height * ratio)
    except Exception as e:
        return None, "figure insert failed: %s" % e
    if caption:
        cap = slide.shapes.add_textbox(int(pic.left), int(pic.top + pic.height + Inches(0.06)),
                                       max(int(pic.width), int(Inches(3))), cap_h)
        cap.text_frame.word_wrap = True
        cap.text_frame.text = (caption + (f"  ({loc})" if loc else "")).strip()
        for p in cap.text_frame.paragraphs:
            for run in p.runs:
                run.font.size = Pt(11)
    return pic, None


def _update_notes(slide, spec, slide_index):
    """Update speaker notes paragraph-wise, preserving untouched paragraphs.

    Returns a change-log entry when something actually changed, else None.
    """
    has_notes = bool(spec.get("notes") is not None and str(spec.get("notes")).strip() != "")
    has_cites = bool(_cite_list(spec))
    if not has_notes and not has_cites:
        return None
    try:
        tf = slide.notes_slide.notes_text_frame
    except Exception:
        return None
    existing = tf.text
    existing_base, existing_cite = _split_citation_map(existing)
    new_cite = _cite_map(spec)
    if has_notes:
        base, _ = _split_citation_map(str(spec.get("notes")))
    else:
        base = existing_base
    final = base + (("\n" + new_cite) if new_cite else "")
    if final == existing:
        return None
    if base == existing_base:
        # keep existing narrative paragraphs (and run formatting); only adjust the
        # trailing Citation map paragraph.
        cite_paras = [p for p in tf.paragraphs if p.text.startswith("Citation map:")]
        if new_cite:
            if cite_paras:
                cite_paras[0].text = new_cite
                for extra in cite_paras[1:]:
                    _remove_paragraph(extra)
            else:
                p = tf.add_paragraph()
                p.text = new_cite
        else:
            for p in cite_paras:
                _remove_paragraph(p)
    else:
        tf.text = base
        if new_cite:
            p = tf.add_paragraph()
            p.text = new_cite
    return {
        "slide_index": slide_index,
        "action": "update_notes",
        "notes_changed": base != existing_base,
        "citation_map": new_cite or None,
        "before": existing,
        "after": final,
    }


# --------------------------------------------------------------------------- #
# text replacement (cross-run, format-preserving)
# --------------------------------------------------------------------------- #
def _collect_text_frames(slide):
    """Yield every text frame on a slide: top-level shapes, groups and table cells."""
    frames = []

    def walk(shapes):
        for shape in shapes:
            try:
                if getattr(shape, "has_table", False) and shape.has_table:
                    for row in shape.table.rows:
                        for cell in row.cells:
                            frames.append(cell.text_frame)
                    continue
                subs = getattr(shape, "shapes", None)
                if subs is not None:
                    walk(subs)
                    continue
                if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
                    frames.append(shape.text_frame)
            except Exception:
                continue

    walk(slide.shapes)
    return frames


def _locate_run(runs, offset, is_end):
    """Return (run_index, offset_inside_run) for a char offset in concat(run.text)."""
    cum = 0
    if is_end:
        for i, r in enumerate(runs):
            n = len(r.text or "")
            if offset <= cum + n and n > 0:
                return i, offset - cum
            cum += n
        return len(runs) - 1, len(runs[-1].text or "") if runs else 0
    for i, r in enumerate(runs):
        n = len(r.text or "")
        if offset < cum + n:
            return i, offset - cum
        cum += n
    return len(runs) - 1, len(runs[-1].text or "") if runs else 0


def _replace_text_in_paragraph(para, find, replace):
    if not find:
        return 0
    count = 0
    search_from = 0
    while True:
        runs = list(para.runs)
        if not runs:
            return count
        concat = "".join(r.text or "" for r in runs)
        idx = concat.find(find, search_from)
        if idx < 0:
            return count
        end = idx + len(find)
        si, so = _locate_run(runs, idx, is_end=False)
        ei, eo = _locate_run(runs, end, is_end=True)
        if si == ei:
            text = runs[si].text or ""
            runs[si].text = text[:so] + replace + text[eo:]
        else:
            s_text = runs[si].text or ""
            e_text = runs[ei].text or ""
            runs[si].text = s_text[:so] + replace
            for k in range(si + 1, ei):
                runs[k].text = ""
            runs[ei].text = e_text[eo:]
        count += 1
        if replace == find:
            return count
        search_from = idx + len(replace)


def _replace_text_on_slide(slide, find, replace):
    n = 0
    for tf in _collect_text_frames(slide):
        for para in tf.paragraphs:
            n += _replace_text_in_paragraph(para, find, replace)
    return n


# --------------------------------------------------------------------------- #
# create mode
# --------------------------------------------------------------------------- #
def _trim_existing_slides(prs, keep):
    sld_id_lst = prs.slides._sldIdLst
    existing = list(sld_id_lst)
    for sld_id in existing[keep:]:
        r_id = sld_id.rId
        try:
            prs.part.drop_rel(r_id)
        except Exception:
            pass
        sld_id_lst.remove(sld_id)


def _create_layout(prs, slide, spec):
    body = _find_placeholder(slide, (1, 2, 14, 15))
    content_top = body.top if (body is not None and body.top is not None) else Inches(1.5)
    left = body.left if (body is not None and body.left is not None) else Inches(0.6)
    width = body.width if (body is not None and body.width is not None) else prs.slide_width - Inches(1.2)
    has_obj = bool(spec.get("table") or spec.get("figure"))
    bullets = spec.get("bullets") or []
    if has_obj:
        if bullets:
            body_h = min(Inches(2.3), int(Inches(0.5) * len(bullets) + Inches(0.25)))
        else:
            body_h = Inches(0.2)
        objects_top = content_top + body_h + Inches(0.15)
    else:
        body_h = prs.slide_height - content_top - Inches(0.4)
        objects_top = None
    avail_h = prs.slide_height - (objects_top if objects_top is not None else content_top) - Inches(0.35)
    return content_top, left, width, body_h, objects_top, max(Inches(1.0), avail_h)


def build_create(prs, plan, media_root, out, change_log):
    specs = plan.get("slides") or []
    declared = plan.get("slide_count")
    if declared is not None and int(declared) != len(specs):
        raise RuntimeError("plan slide_count %s != len(slides) %d" % (declared, len(specs)))
    existing = list(prs.slides)
    keep = min(len(existing), len(specs))
    _trim_existing_slides(prs, keep)
    for i, spec in enumerate(specs):
        if i < keep:
            slide = prs.slides[i]
            _clear_non_placeholder_text(slide)
        else:
            layout = _pick_layout(prs, spec.get("layout"))
            slide = prs.slides.add_slide(layout) if layout is not None else prs.slides.add_slide(prs.slide_layouts[0])
        title = spec.get("title") or (spec.get("deck_title") if spec.get("role") == "title" else "") or ""
        _set_title(slide, title, prs)
        content_top, left, width, body_h, objects_top, avail_h = _create_layout(prs, slide, spec)
        if spec.get("role") == "title":
            sub = spec.get("subtitle") or ""
            _set_body(slide, [sub] if sub else [], prs, top=content_top, left=left,
                      width=width, height=prs.slide_height - content_top - Inches(0.4))
        else:
            _set_body(slide, spec.get("bullets") or [], prs, top=content_top, left=left,
                      width=width, height=body_h)
            table_spec = spec.get("table")
            fig_spec = spec.get("figure")
            if table_spec and fig_spec:
                gap = Inches(0.25)
                table_w = int(width * 0.42)
                fig_w = width - table_w - gap
                th = min(avail_h, _needed_table_height(table_spec))
                _add_table(slide, table_spec, objects_top, left, table_w, th)
                change_log.append({"slide_index": i, "action": "add_results_table",
                                   "reason": spec.get("table_reason", ""),
                                   "geometry": {"top": int(objects_top), "left": int(left),
                                                "width": int(table_w), "height": int(th)}})
                pic, err = _add_figure(slide, fig_spec, objects_top, left + table_w + gap,
                                       fig_w, avail_h, media_root, prs)
                if pic is not None:
                    change_log.append({"slide_index": i, "action": "add_figure",
                                       "path": fig_spec.get("path"), "status": "embedded"})
                else:
                    change_log.append({"slide_index": i, "action": "add_figure",
                                       "path": fig_spec.get("path"), "status": "missing", "error": err})
            elif table_spec:
                th = min(avail_h, _needed_table_height(table_spec))
                _add_table(slide, table_spec, objects_top, left, width, th)
                change_log.append({"slide_index": i, "action": "add_results_table",
                                   "reason": spec.get("table_reason", ""),
                                   "geometry": {"top": int(objects_top), "left": int(left),
                                                "width": int(width), "height": int(th)}})
            elif fig_spec:
                pic, err = _add_figure(slide, fig_spec, objects_top, left, width, avail_h, media_root, prs)
                if pic is not None:
                    change_log.append({"slide_index": i, "action": "add_figure",
                                       "path": fig_spec.get("path"), "status": "embedded"})
                else:
                    change_log.append({"slide_index": i, "action": "add_figure",
                                       "path": fig_spec.get("path"), "status": "missing", "error": err})
        note_entry = _update_notes(slide, spec, i)
        if note_entry:
            change_log.append(note_entry)
        change_log.append({"slide_index": i, "action": "build_slide",
                           "title": title, "role": spec.get("role", ""),
                           "has_table": bool(spec.get("table")),
                           "has_figure": bool(spec.get("figure")),
                           "has_notes": bool(slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip())})
    actual = len(prs.slides)
    if actual != len(specs):
        raise RuntimeError("create mode produced %d slides for a %d-slide plan" % (actual, len(specs)))
    prs.save(out)
    return out


# --------------------------------------------------------------------------- #
# edit / adapt mode
# --------------------------------------------------------------------------- #
def _resolve_results_slide(prs, plan):
    rs = plan.get("results_slide")
    slides = list(prs.slides)
    if isinstance(rs, int) and 0 <= rs < len(slides):
        return rs
    if plan.get("table"):
        target_name = plan.get("table_target_name") or "Results"
        for i, s in enumerate(slides):
            for sh in s.shapes:
                if getattr(sh, "has_table", False) and sh.has_table and sh.name == target_name:
                    return i
        for i, s in enumerate(slides):
            for sh in s.shapes:
                if getattr(sh, "has_table", False) and sh.has_table:
                    return i
    return -1


def _is_title_shape(sh):
    try:
        if sh.is_placeholder and sh.placeholder_format.idx in (0, 13):
            return True
    except Exception:
        pass
    try:
        # plain-text templates often use a textbox as the title: top band heuristic
        if int(sh.top) < int(Inches(1.35)) and int(sh.height) <= int(Inches(1.5)):
            return True
    except Exception:
        pass
    return False


def _max_text_bottom(slide, exclude_title=True):
    bottom = Inches(1.3)
    for sh in slide.shapes:
        try:
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.text.strip():
                if exclude_title and _is_title_shape(sh):
                    continue
                b = int(sh.top) + int(sh.height)
                if b > bottom:
                    bottom = b
        except Exception:
            continue
    return bottom


def _clear_body_text(slide):
    removed = []
    for sh in list(slide.shapes):
        try:
            if _is_title_shape(sh):
                continue
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.text.strip():
                removed.append(sh.text)
                sh.text_frame.text = ""
        except Exception:
            continue
    return removed


def build_edit(prs, plan, media_root, out, change_log, mode="edit"):
    edits = plan.get("edits") or []
    slides = list(prs.slides)
    for edit in edits:
        idx = int(edit.get("slide_index", 0))
        if 0 <= idx < len(slides):
            slide = slides[idx]
            find = str(edit.get("find", ""))
            replace = str(edit.get("replace", ""))
            matched = _replace_text_on_slide(slide, find, replace) if find else 0
            change_log.append({
                "slide_index": idx, "action": "replace_text",
                "find": find, "replace": replace,
                "replacements": matched, "reason": edit.get("reason", ""),
                "attribution_note": edit.get("attribution_note", ""),
            })
        else:
            change_log.append({"slide_index": idx, "action": "replace_text",
                               "find": edit.get("find", ""), "replace": edit.get("replace", ""),
                               "replacements": 0, "error": "slide_index out of range"})

    target = _resolve_results_slide(prs, plan)
    if target < 0 and (plan.get("table") or plan.get("figure")):
        change_log.append({"slide_index": None, "action": "skip_results_objects",
                           "error": "results_slide missing and no Results table found"})
    elif 0 <= target < len(slides) and (plan.get("table") or plan.get("figure")):
        slide = slides[target]
        table_spec = plan.get("table")
        fig_spec = plan.get("figure")
        table_reason = plan.get("table_reason", "")
        figure_reason = plan.get("figure_reason", "")

        # adapt mode: a new results table replaces stale conflicting body text
        if mode == "adapt" and table_spec and not plan.get("keep_results_body"):
            removed = _clear_body_text(slide)
            if removed:
                change_log.append({"slide_index": target, "action": "clear_stale_results_text",
                                   "removed": removed,
                                   "reason": "replaced by editable results table to avoid conflicting values"})

        target_table = None
        target_geometry = None
        if table_spec:
            target_name = plan.get("table_target_name") or "Results"
            target_table = _find_target_table(slide, target_name)
            if target_table is not None:
                target_geometry = (int(target_table.left), int(target_table.top),
                                   int(target_table.width), int(target_table.height))
                target_table_name = target_table.name
                _remove_shape(target_table)
            else:
                target_table_name = None

        body_bottom = _max_text_bottom(slide)
        objects_top = max(Inches(1.5), body_bottom + Inches(0.12))
        avail_w = prs.slide_width - Inches(1.2)
        avail_h = prs.slide_height - objects_top - Inches(0.35)
        if avail_h < Inches(1.0):
            objects_top = Inches(1.5)
            avail_h = prs.slide_height - objects_top - Inches(0.35)

        table_box = None
        if table_spec:
            if target_geometry is not None:
                tl, tt, tw, th = target_geometry
                tl = max(0, min(tl, prs.slide_width - Inches(0.5)))
                tt = max(0, min(tt, prs.slide_height - Inches(0.4)))
                tw = max(Inches(1.0), min(tw, prs.slide_width - tl - Inches(0.1)))
                th = max(Inches(0.35), min(th, prs.slide_height - tt - Inches(0.1)))
            else:
                tl, tt, tw = Inches(0.6), objects_top, avail_w
                th = min(avail_h, _needed_table_height(table_spec))
            _add_table(slide, table_spec, tt, tl, tw, th)
            table_box = (tl, tt, tw, th)
            change_log.append({"slide_index": target, "action": "replace_results_table",
                               "reason": table_reason,
                               "replaced_target": target_table_name,
                               "geometry": {"top": int(tt), "left": int(tl),
                                            "width": int(tw), "height": int(th)}})
        if fig_spec:
            if table_box is not None:
                tl, tt, tw, th = table_box
                right_left = tl + tw + Inches(0.25)
                right_w = prs.slide_width - right_left - Inches(0.35)
                below_top = tt + th + Inches(0.15)
                below_h = prs.slide_height - below_top - Inches(0.35)
                if right_w >= Inches(3.0):
                    pic, err = _add_figure(slide, fig_spec, tt, right_left, right_w,
                                           max(Inches(1.0), prs.slide_height - tt - Inches(0.35)),
                                           media_root, prs)
                else:
                    pic, err = _add_figure(slide, fig_spec, below_top, tl, tw,
                                           max(Inches(1.0), below_h), media_root, prs)
            else:
                pic, err = _add_figure(slide, fig_spec, objects_top, Inches(0.6), avail_w,
                                       avail_h, media_root, prs)
            if pic is not None:
                change_log.append({"slide_index": target, "action": "replace_results_figure",
                                   "path": fig_spec.get("path"), "status": "embedded",
                                   "reason": figure_reason})
            else:
                change_log.append({"slide_index": target, "action": "replace_results_figure",
                                   "path": fig_spec.get("path"), "status": "missing",
                                   "error": err, "reason": figure_reason})

    for note_spec in (plan.get("slides") or []):
        idx = int(note_spec.get("slide_index", -1))
        if 0 <= idx < len(slides):
            entry = _update_notes(slides[idx], note_spec, idx)
            if entry:
                change_log.append(entry)

    prs.save(out)
    return out


# --------------------------------------------------------------------------- #
# stdlib fallback: preserve the package, substitute requested text on target slides
# --------------------------------------------------------------------------- #
def _slide_part_order(zin):
    """Map zero-based slide index -> ppt/slides/slideN.xml using presentation.xml rels."""
    import posixpath
    from xml.etree import ElementTree as ET
    main = "ppt/presentation.xml"
    rels = "ppt/_rels/presentation.xml.rels"
    if main not in zin.namelist() or rels not in zin.namelist():
        return []
    relmap = {}
    for r in ET.fromstring(zin.read(rels)):
        relmap[r.get("Id")] = posixpath.normpath(posixpath.join("ppt", r.get("Target"))).lstrip("/")
    order = []
    for node in ET.fromstring(zin.read(main)).findall("{*}sldIdLst/{*}sldId"):
        rid = None
        for k, v in node.items():
            if k.endswith("}id"):  # r:id, never the plain numeric slide id
                rid = v
                break
        if rid is None:
            rid = node.get("id")
        if rid in relmap:
            order.append(relmap[rid])
    return order


def _zip_text_substitute(out, src, edits, slide_order, change_log):
    from xml.etree import ElementTree as ET
    by_slide = {}
    for e in edits:
        idx = int(e.get("slide_index", 0))
        by_slide.setdefault(idx, []).append(e)
    tmp = out + ".tmp"
    replaced = {}
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(tmp, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            idx = None
            for i, part in enumerate(slide_order):
                if part == item.filename:
                    idx = i
                    break
            if idx is not None and idx in by_slide:
                try:
                    root = ET.fromstring(data)
                    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
                    text_nodes = root.findall(".//" + ns + "t")
                    for e in by_slide[idx]:
                        f, r = str(e.get("find", "")), str(e.get("replace", ""))
                        if not f:
                            continue
                        for node in text_nodes:
                            if node.text and f in node.text:
                                node.text = node.text.replace(f, r)
                                replaced[idx] = replaced.get(idx, 0) + 1
                    data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                except Exception:
                    pass
            zout.writestr(item, data)
    shutil.move(tmp, out)
    for idx, e in by_slide.items():
        for item in e:
            change_log.append({"slide_index": idx, "action": "replace_text",
                               "find": item.get("find", ""), "replace": item.get("replace", ""),
                               "replacements": replaced.get(idx, 0),
                               "reason": item.get("reason", ""),
                               "engine": "stdlib-fallback"})
    return replaced


def build_fallback_zip(plan, template, starting, mode, out, change_log):
    if mode == "create":
        raise SystemExit("make_deck: create mode requires python-pptx (stdlib fallback cannot rebuild the template)")
    src = starting or template
    if not src or not os.path.isfile(src):
        raise SystemExit("make_deck: fallback needs --template or --starting zip; unavailable")
    edits = plan.get("edits") or []
    if edits:
        with zipfile.ZipFile(src, "r") as zin:
            slide_order = _slide_part_order(zin)
        _zip_text_substitute(out, src, edits, slide_order, change_log)
    else:
        shutil.copyfile(src, out)
    change_log.append({"action": "fallback_zip", "note": "python-pptx missing; template copied and target-slide text substituted only",
                       "template_faithful": False})
    return out


# --------------------------------------------------------------------------- #
# ledger + build status
# --------------------------------------------------------------------------- #
def _build_ledger(plan, out):
    """Write/merge claim-source-ledger.json from plan-supplied or derived claims."""
    path = os.path.join(os.path.dirname(os.path.abspath(out)), "claim-source-ledger.json")
    existing = []
    if os.path.isfile(path):
        try:
            data = _read_json(path)
            if isinstance(data, list):
                existing = data
            elif isinstance(data, dict):
                existing = data.get("entries") or data.get("claims") or []
        except Exception:
            existing = []
    supplied = plan.get("ledger")
    entries = []
    if isinstance(supplied, list) and supplied:
        entries = [dict(e) for e in supplied if isinstance(e, dict)]
    else:
        for i, spec in enumerate(plan.get("slides") or []):
            cites = spec.get("citations") or []
            locs = _cite_list(spec)
            src_info = {}
            for c in cites:
                if isinstance(c, dict):
                    src_info = c
                    break
            loc = locs[0] if locs else ""
            source = ""
            quote = ""
            verified = False
            if isinstance(src_info, dict):
                source = str(src_info.get("source") or src_info.get("file") or "")
                quote = str(src_info.get("quote") or src_info.get("evidence") or "")
                verified = bool(src_info.get("verified", bool(source)))
            claims = []
            if spec.get("title"):
                claims.append(str(spec["title"]))
            for b in spec.get("bullets") or []:
                claims.append(str(b))
            if spec.get("table"):
                t = spec["table"]
                if t.get("cells") is not None:
                    claims.append("results table: " + " | ".join(
                        " / ".join(str(c) for c in row) for row in t["cells"]))
                elif t.get("rows"):
                    claims.append("results table: " + " | ".join(
                        " / ".join(str(c) for c in row) for row in t["rows"]))
            if spec.get("figure"):
                claims.append("figure: " + str((spec["figure"] or {}).get("caption") or ""))
            if not claims and loc:
                claims = [loc]
            for claim in claims:
                entries.append({
                    "slide_index": i,
                    "claim": claim,
                    "locator": loc,
                    "source": source,
                    "quote": quote,
                    "verified": verified,
                })
    seen = {(e.get("slide_index"), e.get("claim"), e.get("locator")) for e in existing}
    merged = list(existing)
    for e in entries:
        key = (e.get("slide_index"), e.get("claim"), e.get("locator"))
        if key not in seen:
            merged.append(e)
            seen.add(key)
    if merged:
        _write_json(path, merged)
    return path if os.path.isfile(path) else None


def _write_build_status(out, status):
    path = os.path.join(os.path.dirname(os.path.abspath(out)), "build-status.json")
    _write_json(path, status)
    return path


def _sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--template")
    ap.add_argument("--starting")
    ap.add_argument("--mode", default="create", choices=["create", "edit", "adapt"])
    ap.add_argument("--media-root", default="/input")
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    os.makedirs(os.path.dirname(os.path.abspath(args.out)) or ".", exist_ok=True)
    status = {"ok": False, "mode": args.mode, "out": os.path.abspath(args.out),
              "timestamp": _utc_now(), "engine": "python-pptx" if HAS_PPTX else "stdlib-fallback",
              "template_faithful": HAS_PPTX, "warnings": []}
    try:
        plan = _read_json(args.plan)
        plan_copy = os.path.join(os.path.dirname(os.path.abspath(args.out)), "slide-plan.json")
        if os.path.abspath(args.plan) != os.path.abspath(plan_copy):
            _write_json(plan_copy, plan)
        change_log = []
        if HAS_PPTX:
            if args.mode == "create":
                if not args.template or not os.path.isfile(args.template):
                    raise SystemExit("make_deck: create mode needs --template (missing %s)" % (args.template or ""))
                prs = Presentation(args.template)
                build_create(prs, plan, args.media_root, args.out, change_log)
            else:
                src = args.starting or args.template
                if not src or not os.path.isfile(src):
                    raise SystemExit("make_deck: %s mode needs --starting (missing %s)" % (args.mode, src or ""))
                prs = Presentation(src)
                build_edit(prs, plan, args.media_root, args.out, change_log, mode=args.mode)
        else:
            build_fallback_zip(plan, args.template, args.starting, args.mode, args.out, change_log)
        _write_json(os.path.join(os.path.dirname(os.path.abspath(args.out)), "change-log.json"), change_log)
        ledger = _build_ledger(plan, args.out)
        status.update({
            "ok": True,
            "sha256": _sha256_file(args.out),
            "ledger": ledger,
            "warnings": [e.get("error") for e in change_log if e.get("status") == "missing" and e.get("error")],
        })
        _write_build_status(args.out, status)
        print(json.dumps({"ok": True, "out": args.out,
                          "engine": "python-pptx" if HAS_PPTX else "stdlib-fallback",
                          "template_faithful": HAS_PPTX}, ensure_ascii=False))
        return 0
    except SystemExit as e:
        status["error"] = str(e)
        _write_build_status(args.out, status)
        raise
    except Exception as e:
        status["error"] = "%s: %s" % (type(e).__name__, e)
        _write_build_status(args.out, status)
        raise SystemExit("make_deck: %s" % status["error"])


if __name__ == "__main__":
    raise SystemExit(main())
