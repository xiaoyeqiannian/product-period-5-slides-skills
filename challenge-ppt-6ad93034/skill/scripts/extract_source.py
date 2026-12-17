#!/usr/bin/env python3
"""Extract page-anchored source text and media inventory from /input.

Reads the real supplied documents (PDF first, then text/markdown/LaTeX/CSV/JSON)
and writes one Markdown evidence file with explicit page markers so the agent can
quote exact snippets and locators into claim-source-ledger.json instead of
guessing. Never invents text: when no real extractor is available it records the
limitation instead of fabricating content.

PDF engines, in order:
  1. `pdftotext -layout` (poppler; page-separated by form feed) — exact pages;
  2. `pypdf` / `PyPDF2` / `pdfminer.six` when importable — exact pages;
  3. a small stdlib FlateDecode text extractor — best effort, page bounds marked
     approximate (always recorded in the JSON summary warnings).

Usage:
  python3 extract_source.py --input /input --out /app/work/source-evidence.md \
      [--json /app/work/source-evidence.json] [--max-pages 200]
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import zlib

TEXT_EXTS = (".md", ".txt", ".tex", ".csv", ".tsv", ".json", ".yaml", ".yml")
MEDIA_EXTS = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".emf", ".wmf", ".bmp")
SKIP_NAMES = {"case.json"}  # task.md is useful context; case.json is contract metadata


def _read_text(path, limit=4 * 1024 * 1024):
    try:
        with open(path, "r", encoding="utf-8", errors="replace") as fh:
            return fh.read(limit)
    except Exception as e:
        return "[unreadable: %s]" % e


def _decode_pdf_string(raw):
    """Decode a PDF literal string token body (without parentheses)."""
    out = bytearray()
    i = 0
    n = len(raw)
    while i < n:
        c = raw[i]
        if c == 92 and i + 1 < n:  # backslash escape
            nxt = raw[i + 1]
            mapping = {ord("n"): 10, ord("r"): 13, ord("t"): 9,
                       ord("b"): 8, ord("f"): 12,
                       ord("("): 40, ord(")"): 41, ord("\\"): 92}
            if nxt in mapping:
                out.append(mapping[nxt])
                i += 2
            elif 48 <= nxt <= 55:  # octal
                j = i + 1
                oct_digits = ""
                while j < n and len(oct_digits) < 3 and 48 <= raw[j] <= 55:
                    oct_digits += chr(raw[j])
                    j += 1
                try:
                    out.append(int(oct_digits, 8) & 0xFF)
                except Exception:
                    pass
                i = j
            else:
                out.append(nxt)
                i += 2
        else:
            out.append(c)
            i += 1
    return out.decode("latin-1", "replace")


def _extract_text_ops(stream_bytes):
    """Pull text from PDF content-stream Tj/TJ operators (best effort)."""
    try:
        text = stream_bytes.decode("latin-1", "replace")
    except Exception:
        return ""
    chunks = []
    # literal strings (...) followed by Tj / ' / " or inside [...] TJ
    token_re = re.compile(r"\((?:\\.|[^\\()])*\)")
    for m in token_re.finditer(text):
        after = text[m.end():m.end() + 8]
        if re.match(r"\s*(Tj|TJ|'|\")", after):
            raw = m.group(0)[1:-1]
            chunks.append(_decode_pdf_string(raw))
    # also handle simple array TJ strings
    for arr in re.findall(r"\[[^\]]*\]\s*TJ", text):
        parts = [_decode_pdf_string(m.group(0)[1:-1]) for m in token_re.finditer(arr)]
        if parts:
            chunks.append("".join(parts))
    joined = "".join(("\n" if c.endswith("\n") else c) for c in chunks)
    return joined


def _pdf_stdlib(path, max_pages):
    """Minimal stdlib PDF text extraction; page boundaries are approximate."""
    try:
        with open(path, "rb") as fh:
            data = fh.read()
    except Exception as e:
        return None, 0, "unreadable pdf: %s" % e
    page_count = len(re.findall(rb"/Type\s*/Page\b", data))
    text_parts = []
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", data, re.S):
        body = m.group(1)
        try:
            decoded = zlib.decompress(body)
        except Exception:
            decoded = body
        chunk = _extract_text_ops(decoded)
        if chunk.strip():
            text_parts.append(chunk)
    text = "\n".join(text_parts).strip()
    if not text:
        return None, page_count, "no extractable text (image-only or unsupported encoding)"
    approx = max(1, min(page_count or len(text_parts), max_pages))
    # split evenly as an approximation; caller records this as approximate
    size = max(1, len(text) // approx + 1)
    pages = [text[i:i + size] for i in range(0, len(text), size)][:max_pages]
    return pages, page_count, "stdlib approximation (page boundaries approximate)"


def extract_pdf(path, max_pages):
    """Return (pages list[str], page_count, engine, warning)."""
    pdftotext = shutil.which("pdftotext")
    if pdftotext:
        try:
            proc = subprocess.run(
                [pdftotext, "-layout", "-enc", "UTF-8", path, "-"],
                capture_output=True, timeout=120)
            if proc.returncode == 0:
                out = proc.stdout.decode("utf-8", "replace")
                pages = out.split("\f")
                while pages and not pages[-1].strip():
                    pages.pop()
                if pages:
                    page_count = len(pages)
                    if page_count > max_pages:
                        pages = pages[:max_pages]
                    return pages, page_count, "pdftotext", ""
                # valid PDF with no text layer -> try python engines / report
        except Exception as e:
            warn = "pdftotext failed: %s" % e
        else:
            warn = "pdftotext produced no text"
    else:
        warn = "pdftotext not installed"

    for mod_name, loader in (("pypdf", "PdfReader"), ("PyPDF2", "PdfReader")):
        try:
            mod = __import__(mod_name)
            reader = getattr(mod, loader)(path)
            pages = []
            total = len(reader.pages)
            for i in range(min(total, max_pages)):
                try:
                    pages.append(reader.pages[i].extract_text() or "")
                except Exception:
                    pages.append("")
            if any(p.strip() for p in pages):
                return pages, total, mod_name, warn
        except Exception:
            continue

    pages, total, note = _pdf_stdlib(path, max_pages)
    if pages:
        return pages, total, "stdlib", (warn + "; " if warn else "") + note
    return [], total, "none", "; ".join(x for x in (warn, note) if x)


def collect_inputs(root):
    docs = []
    media = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames.sort()
        for f in sorted(filenames):
            full = os.path.join(dirpath, f)
            rel = os.path.relpath(full, root)
            low = f.lower()
            if low in SKIP_NAMES:
                continue
            if low.endswith(".pdf") or low.endswith(TEXT_EXTS):
                docs.append((rel, full, low))
            elif low.endswith(MEDIA_EXTS):
                try:
                    size = os.path.getsize(full)
                except Exception:
                    size = None
                media.append({"path": rel, "size_bytes": size})
    return docs, media


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--out", default="/app/work/source-evidence.md")
    ap.add_argument("--json", default=None)
    ap.add_argument("--max-pages", type=int, default=200)
    ap.add_argument("--max-chars-per-doc", type=int, default=300000)
    args = ap.parse_args()

    input_root = os.path.abspath(args.input)
    if not os.path.isdir(input_root):
        print(json.dumps({"ok": False, "error": "input directory not found: %s" % input_root}))
        return 2

    docs, media = collect_inputs(input_root)
    summary = {"ok": True, "input_root": input_root, "out": os.path.abspath(args.out),
               "documents": [], "media": media, "warnings": []}
    lines = ["# Source evidence (extracted from real supplied files)", "",
             "Input root: `%s`" % input_root, ""]
    if media:
        lines.append("## Supplied media files (real paths under input root)")
        for m in media:
            lines.append("- `%s` (%s bytes)" % (m["path"], m["size_bytes"]))
        lines.append("")
    if not docs:
        summary["warnings"].append("no documents found under input root")
        lines.append("_No documents found._")

    for rel, full, low in docs:
        entry = {"path": rel, "bytes": os.path.getsize(full) if os.path.isfile(full) else None}
        lines.append("## Document: `%s`" % rel)
        if low.endswith(".pdf"):
            pages, total, engine, warn = extract_pdf(full, args.max_pages)
            entry.update({"type": "pdf", "engine": engine, "pages_total": total,
                          "pages_extracted": len(pages)})
            if warn:
                entry["warning"] = warn
                summary["warnings"].append("%s: %s" % (rel, warn))
            if not pages:
                lines.append("_No text could be extracted from this PDF (image-only or unsupported). "
                             "Do not invent its content; record the limitation._")
                lines.append("")
            for i, page_text in enumerate(pages):
                lines.append("### page %d" % (i + 1))
                txt = page_text.strip("\n")
                if len(txt) > args.max_chars_per_doc:
                    txt = txt[:args.max_chars_per_doc] + "\n[truncated]"
                lines.append(txt if txt.strip() else "_[empty page text]_")
                lines.append("")
        else:
            txt = _read_text(full)
            if len(txt) > args.max_chars_per_doc:
                txt = txt[:args.max_chars_per_doc] + "\n[truncated]"
            entry.update({"type": low.lstrip("."), "chars": len(txt)})
            lines.append("```text")
            lines.append(txt.rstrip("\n"))
            lines.append("```")
            lines.append("")
        summary["documents"].append(entry)

    out_path = os.path.abspath(args.out)
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines).rstrip() + "\n")
    json_path = args.json
    if json_path:
        json_path = os.path.abspath(json_path)
        os.makedirs(os.path.dirname(json_path) or ".", exist_ok=True)
        with open(json_path, "w", encoding="utf-8") as fh:
            json.dump(summary, fh, ensure_ascii=False, indent=2)
    summary["out"] = out_path
    print(json.dumps(summary, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
