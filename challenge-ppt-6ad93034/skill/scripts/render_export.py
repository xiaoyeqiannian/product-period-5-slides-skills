#!/usr/bin/env python3
"""Export the saved deck to PDF and render per-slide PNGs (stdlib + soffice/pdftoppm).

Real renders only — it calls the Office exporter and a PDF rasterizer. If either tool
is missing or fails, it reports the exact error and exit code instead of pretending.

Stale previews from an earlier run are removed before rendering, and the PDF page
count / PNG count are checked against the saved PPTX slide count.

Usage:
  python3 render_export.py --output /app/output
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import zipfile


def _which(*names):
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    return None


def _pptx_slide_count(path):
    try:
        with zipfile.ZipFile(path) as z:
            main = z.read("ppt/presentation.xml").decode("utf-8", "replace")
            return len(re.findall(r"<p:sldId\b", main))
    except Exception:
        return None


def _pdf_page_count(path):
    try:
        with open(path, "rb") as fh:
            data = fh.read()
        return len(re.findall(rb"/Type\s*/Page\b", data))
    except Exception:
        return None


def render(outdir):
    pptx = os.path.join(outdir, "presentation.pptx")
    report = {"ok": True, "pptx": pptx, "pdf": None, "previews": [], "errors": [],
              "slides": None, "pdf_pages": None}
    prevdir = os.path.join(outdir, "previews")
    # always start from a clean preview directory so stale pages cannot linger
    if os.path.isdir(prevdir):
        shutil.rmtree(prevdir, ignore_errors=True)
    pdf = os.path.join(outdir, "presentation.pdf")
    if os.path.isfile(pdf):
        try:
            os.remove(pdf)
        except Exception:
            pass
    if not os.path.isfile(pptx):
        report["ok"] = False
        report["errors"].append("presentation.pptx missing")
        return report
    slides = _pptx_slide_count(pptx)
    report["slides"] = slides

    soffice = _which("soffice", "libreoffice")
    if not soffice:
        report["ok"] = False
        report["errors"].append("soffice/libreoffice not found")
        return report

    pdfdir = os.path.join(outdir, ".pdfexport")
    if os.path.isdir(pdfdir):
        shutil.rmtree(pdfdir, ignore_errors=True)
    os.makedirs(pdfdir, exist_ok=True)
    profile = os.path.join(outdir, ".lo-profile")
    os.makedirs(profile, exist_ok=True)
    lo_env = {**os.environ, "HOME": os.path.join(outdir, ".lo-home")}
    os.makedirs(lo_env["HOME"], exist_ok=True)
    proc = subprocess.run(
        [soffice, "--headless",
         "-env:UserInstallation=file://" + os.path.abspath(profile),
         "--convert-to", "pdf", "--outdir", pdfdir, pptx],
        capture_output=True, text=True, timeout=180, env=lo_env)
    if proc.returncode != 0:
        report["ok"] = False
        report["errors"].append("soffice export failed rc=%s: %s" % (
            proc.returncode, (proc.stderr or proc.stdout)[:800]))
        return report
    produced = [f for f in os.listdir(pdfdir) if f.lower().endswith(".pdf")]
    if not produced:
        report["ok"] = False
        report["errors"].append("soffice produced no PDF")
        return report
    shutil.move(os.path.join(pdfdir, produced[0]), pdf)
    report["pdf"] = pdf
    pdf_pages = _pdf_page_count(pdf)
    report["pdf_pages"] = pdf_pages
    if slides is not None and pdf_pages is not None and pdf_pages != slides:
        report["ok"] = False
        report["errors"].append("pdf page count %s != pptx slide count %s" % (pdf_pages, slides))

    pdftoppm = _which("pdftoppm")
    if not pdftoppm:
        report["ok"] = False
        report["errors"].append("pdftoppm not found (PDF ok, PNGs skipped)")
        return report
    os.makedirs(prevdir, exist_ok=True)
    proc = subprocess.run(
        [pdftoppm, "-png", "-r", "110", pdf, os.path.join(prevdir, "slide")],
        capture_output=True, text=True, timeout=180)
    if proc.returncode != 0:
        report["ok"] = False
        report["errors"].append("pdftoppm failed rc=%s: %s" % (
            proc.returncode, (proc.stderr or proc.stdout)[:800]))
    report["previews"] = sorted(
        f for f in os.listdir(prevdir) if f.lower().endswith(".png"))
    if slides is not None and len(report["previews"]) != slides:
        report["ok"] = False
        report["errors"].append("png count %d != pptx slide count %s" % (len(report["previews"]), slides))
    return report


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--output", required=True)
    args = ap.parse_args()
    report = render(args.output)
    with open(os.path.join(args.output, "render-report.json"), "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=2)
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
