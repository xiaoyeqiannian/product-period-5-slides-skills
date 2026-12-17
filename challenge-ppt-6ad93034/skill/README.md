# academic-slides-evidence-template

Agent-invocable Skill for turning real research materials (paper, workorder,
template, starting deck) into an **editable, template-faithful, evidence-mapped**
academic slide deck, with genuine PDF/PNG exports and an honest, contract-complete
`result.json`.

## What it does

1. **Inventory** the real `/input` (case, task, material, workorder, paper, actual
   PPTX packages) with `scripts/inspect_inputs.py` — including evidence-backed
   `requirements` (mode, audience, time budget, exact slide count, language,
   requested edits, literal table cells) and slide size/theme fonts/master/layout
   counts/existing slides (a template-fidelity oracle). `scripts/extract_source.py`
   writes the real page-anchored source text (`pdftotext -layout`, with
   `pypdf`/stdlib fallbacks recorded) and supplied media paths to
   `/app/work/source-evidence.md` so quotes/locators come from the actual files.
2. **Evidence ledger first**: the agent reads `source-evidence.md` and writes one row
   per atomic claim (exact number + unit + sign + locator + source) into
   `claim-source-ledger.json` **before** authoring. `make_deck.py` also derives and
   merges a ledger entry for every planned claim/citation so the file can never be
   silently absent.
3. **Template-faithful build/edit** with `scripts/make_deck.py`:
   - create — start from the real `target-template.pptx`, inherit its slide size,
     theme, masters and layouts, and emit **exactly** `len(plan["slides"])` slides
     (extra template slides are removed, so a 3-page template + 5-page plan is 5
     pages, never 7);
   - edit/adapt — start from the real `starting-deck.pptx`, preserve every untouched
     page and untouched table verbatim, replace requested text **across split runs**
     without losing run formatting, and touch only the named target table
     (`table_target_name`, default `Results`);
   - Real editable `<a:tbl>` results tables (literal `cells` matrix or headers+rows),
     original source figures with captions, speaker notes updated paragraph-wise
     (untouched notes XML stays byte-identical; a trailing `Citation map:` line is
     appended/replaced without rewriting the narrative), and a `change-log.json`
     that records every edit/table/figure/notes change.
   - A figure and a table on the same slide are laid out side-by-side; body text
     sits above them, and a replacement table keeps the target table's original
     geometry so it never grows over body text.
4. **Export + render** with `scripts/render_export.py` (soffice → PDF, pdftoppm → PNGs).
   Stale previews from an earlier run are deleted before rendering; PDF page count,
   PNG count and PPTX slide count are cross-checked.
5. **Contract-complete `result.json`** (`scripts/finalize.py`) and a mechanical
   check (`scripts/validate_delivery.py`). A failed build writes
   `build-status.json` with `ok:false`, so existing old files can never be reported
   as this run's `complete` output.

## Requirements

- `python3` (3.8+), stdlib only for all scripts except `make_deck.py`.
- `python-pptx` for the primary build/edit path (degrades to a ZIP-copy text
  substitution when absent, and records degraded template fidelity; create mode
  requires python-pptx and fails honestly when it is unavailable).
- `soffice` / `libreoffice` and `pdftoppm` for genuine PDF/PNG export; optional
  `pdftotext` (poppler) gives exact page-anchored source extraction (`extract_source.py`
  falls back to `pypdf`/stdlib and records the limitation).

## Usage

```bash
python3 scripts/inspect_inputs.py --input /input --out /app/work/inputs-inspection.json
python3 scripts/extract_source.py --input /input --out /app/work/source-evidence.md \
    --json /app/work/source-evidence.json
# agent reads source-evidence.md and writes claim-source-ledger.json + slide-plan.json
python3 scripts/run_pipeline.py --input /input --output /app/output --work /app/work \
    [--plan /app/output/slide-plan.json] [--extra /app/output/result-extra.json]
# or step-by-step:
python3 scripts/make_deck.py --plan /app/output/slide-plan.json \
    --template <target-template.pptx> --starting <starting-deck.pptx> \
    --mode create|edit|adapt --media-root /input --out /app/output/presentation.pptx
python3 scripts/render_export.py --output /app/output
python3 scripts/finalize.py --case /input/case.json --output /app/output [--extra /app/output/result-extra.json]
python3 scripts/validate_delivery.py --output /app/output --case /input/case.json \
    --report /app/output/validation.json [--template <target-template.pptx>] [--starting <starting-deck.pptx>]
```

`make_deck.py` writes `build-status.json`, `slide-plan.json` (copy), `change-log.json`
and `claim-source-ledger.json` next to the deck. `validate_delivery.py` backfills
`result.json["validation"]`, refreshes comprehensive `compliance_checks`, and
downgrades a `complete` status when blockers exist. It also enforces parsed
`task.md` constraints (exact slide count, time budget, requested edits, literal
table cells), checks untouched slide XML byte-equality for edit/adapt, and verifies
template masters/layouts/theme bytes when a template/starting deck is found.

See `SKILL.md` for the full runbook and `examples/minimal-call.md` for a minimal call.

## slide-plan.json schema (author the plan after reading the material)

```json
{
  "deck_title": "Attention Is All You Need — 8-minute overview",
  "audience": "ML reading group",
  "time_budget_min": 8,
  "slide_count": 2,
  "slides": [
    {
      "role": "results",
      "title": "Training and comparison",
      "bullets": ["Base 27.3 / Big 28.4 EN-DE BLEU from Table 2"],
      "duration_sec": 240,
      "notes": "Base 27.3 and Big 28.4 EN-DE BLEU; Big 41.8 EN-FR. Transition: architecture ablations.",
      "citations": [
        {"locator": "Table 2; p. 8", "source": "paper.pdf",
         "quote": "Base 27.3 / Big 28.4 EN-DE BLEU", "verified": true}
      ],
      "table": {"headers": ["Model", "EN-DE BLEU"],
                "rows": [["Base", "27.3"], ["Big", "28.4"]]},
      "figure": {"path": "fig-1.png",
                 "caption": "Figure 1: The Transformer model architecture",
                 "locator": "Fig. 1; p. 3"}
    },
    {
      "role": "conclusion",
      "title": "Limitations and conclusion",
      "bullets": ["Attention alone suffices; future work on other modalities"],
      "duration_sec": 240,
      "notes": "Close with limitations and future work.",
      "citations": [{"locator": "Section 7; p. 9", "source": "paper.pdf", "verified": true}]
    }
  ],
  "edits": []
}
```

`slide_count` (when present) must equal `len(slides)`. `duration_sec` values should
sum to `time_budget_min * 60`; validation checks it. For edit/adapt plans:

```json
{
  "results_slide": 3,
  "table_target_name": "Results",
  "table_reason": "Table 2 reports Base 27.3 / Big 28.4 EN-DE BLEU",
  "table": {"cells": [["Base 27.3", "Big 28.4"], ["Big EN-FR 41.8", "BLEU"]]},
  "edits": [{"slide_index": 2, "find": "24.8", "replace": "28.4",
             "reason": "Table 2 reports 28.4 (requested value edit only)",
             "attribution_note": "Slide keeps its original label; source attributes 28.4 to Big"}],
  "slides": [{"slide_index": 2, "citations": [{"locator": "Table 2; p. 8"}],
              "notes": "Updated BLEU per Table 2."}]
}
```

- `results_slide` is **zero-based**. If omitted, the script auto-detects a table
  named `Results` / `table_target_name`; otherwise it records a skip error that
  validation treats as a blocker instead of silently doing nothing.
- For a results table where every cell must carry a full `label value` string (for
  example the compact 2×2 summary `Base 27.3` / `Big 28.4` / `Big EN-FR 41.8` / `BLEU`
  with the unit in the corner cell), pass a literal cell matrix under `"cells"`:

```json
"table": {"cells": [["Base 27.3", "Big 28.4"], ["Big EN-FR 41.8", "BLEU"]]}
```

`make_deck.py` renders `cells` verbatim (no reshaping). A header+rows table
(`headers` + `rows`) still works for a conventional results table. In `adapt` mode a
new results table clears the results slide's stale body text (unless
`"keep_results_body": true`) so old values cannot contradict the new table; in `edit`
mode body text is preserved verbatim unless a listed edit targets it.

## Limits and known issues

- Requires faithful, first-party content reading by the agent; the scripts carry the
  mechanics, not the scientific judgement.
- `python-pptx` absent → template copied and only textual replacement is applied;
  tables/figures are not added on that fallback path (recorded in `change-log.json`).
- `soffice`/`pdftoppm` absent → PDF/PNG are honestly reported unavailable, never stubbed.
- Scanned/image-only papers need an OCR stage before ledger authoring; numbers are never
  recovered from bitmaps by eye.
- A figure file that cannot be found is recorded as `status: "missing"` in
  `change-log.json` and becomes a validation blocker; it is never counted as embedded.

## Self-check

Run `scripts/validate_delivery.py` and confirm no blockers: real OOXML PPTX (with
editable `<a:tbl>`, embedded `<p:pic>` and note refs), real PDF page objects matching
the slide count, real PNG dimensions matching `slide-1..N`, non-placeholder `case_id`,
all `output_contract` fields echoed in `result.json`, non-null `content_map`,
ledger/change-log present, requested edits applied, task.md constraints satisfied
(mode, exact slide count, time budget, edits, literal table cells), untouched
starting-deck slides byte-identical in edit/adapt, template masters/layouts/theme
inherited, no table/figure covering body text, and comprehensive
`compliance_checks` (pass/fail/unknown with observed evidence).
