---
name: academic-slides-evidence-template
description: Build or edit an evidence-mapped, template-faithful academic presentation from the real case materials (paper, workorder, target-template.pptx, starting-deck.pptx), with deterministic editable-PPTX generation/editing, a per-page claim-source ledger, an editable merged-cell results table, real source-figure insertion, speaker notes, PDF/PNG preview rendering, and a contract-complete result.json. Use for paper-to-presentation, slide generation, template-constrained editing/adaptation, figure/table placement, and auditable delivery.
---

# Academic slides: evidence-mapped, template-faithful

Turn the supplied research materials into a real, editable, template-faithful deck and keep an auditable link from every on-slide claim to its source. The mechanical steps are shipped as executable scripts so the deck is actually produced, exported, rendered and validated — never described and stubbed.

## Invocation

Native-load this Skill on the current case, then follow the runbook. Work under `/app/work` for intermediates and `/app/output` for deliverables. Run every command for real; never write an artifact description where a command should have produced a file.

## Boundaries

Use this Skill to create, adapt or edit academic slides from supplied papers, research material, data, templates and starting decks. Do **not** invent a literature review, derive replacement results, reconstruct numbers from a bitmap by eye, or build presentation software. Never infer content from a filename. A bitmap does not authorize recovering numbers.

## Inputs to read (actual files, never assumed)

- `/input/case.json` — copy its exact `case_id` and its exact `output_contract` root fields.
- `/input/task.md` — mode (`create` / `edit` / `adapt`), audience, time budget, exact slide count, language, source-preservation rules, and template/master/font/colour/footer constraints.
- `/input/material.json` and any workorder under `/input` — the same constraints if `task.md` styles differ.
- The real template PPTX and, for edit/adapt, the real starting PPTX. Locate them from the task/workorder references, **not by guessing names**: the formal cases ship `target-template.pptx` and `starting-deck.pptx`.
- Every supplied paper and research file (PDF, supplements, tables, figures, captions, existing notes).
- `environment/resources.yaml` when present (declared tools/renderers).

If a referenced file is missing, record the exact path and continue with an honest partial result; never substitute invented content or a blank template.

## Outputs (when inputs and tools allow)

- `/app/output/presentation.pptx` — real native editable deck using the template master/layout/theme, speaker notes on content slides.
- `/app/output/presentation.pdf` — real export of the saved deck.
- `/app/output/previews/slide-1.png` … `slide-N.png` — real per-slide renders (1:1 with the saved deck's slides).
- `/app/output/slide-plan.json`, `/app/output/claim-source-ledger.json`, `/app/output/change-log.json`, `/app/output/build-status.json`, `/app/output/validation.json`.
- `/app/output/result.json` — valid UTF-8 JSON carrying **every** original `output_contract` root field plus `case_id`, real absolute/relative artifact paths, and `status` ∈ `complete|partial|failed` matching reality.

## Shipped scripts

| Script | Role |
|---|---|
| `scripts/inspect_inputs.py` | Read-only inventory: walks `/input`, reads `case.json`/`task.md`/material/workorder, parses evidence-backed `requirements` (mode, audience, time budget, exact slide count, language, requested edits, literal table cells, available PPTX files) and opens real PPTX packages reporting slide size, theme fonts/colours, master/layout counts, existing slides. |
| `scripts/init_result.py` | Writes a contract-shaped initial `result.json` (`status:"partial"`, real `case_id`, every `output_contract` field, undelivered artifacts `null`) without overwriting an existing result; keeps early failures/timeouts contract-valid. |
| `scripts/extract_source.py` | Deterministic page-anchored source text + media inventory: extracts real PDFs via `pdftotext -layout` (falls back to `pypdf`/`PyPDF2`/minimal stdlib, recording limits), plus supplied text/JSON and image paths, into `/app/work/source-evidence.md` so quotes and locators come from the actual source, never guessed. |
| `scripts/make_deck.py` | Deterministic editable-deck build/edit. Reuses the real template (create, emitting exactly `len(slides)` pages and removing extra template pages) or starting deck (edit/adapt, touching only requested text / target table). Replaces text across split runs without losing formatting, updates notes paragraph-wise, lays out table+figure side-by-side without covering body text, records missing figures as `status:"missing"`, writes `build-status.json`/`change-log.json`/ledger, and fails honestly (`ok:false`) on missing template or plan-count mismatch. Falls back to a stdlib OOXML text-substitution path only if python-pptx is absent (records degraded template fidelity). |
| `scripts/render_export.py` | Deletes stale `previews/` first, exports the saved deck to PDF (`soffice`/`libreoffice`) and renders per-slide PNGs (`pdftoppm`), cross-checking PDF/PNG counts against the PPTX slide count with real error capture. |
| `scripts/finalize.py` | Assembles `result.json` from the real case contract + observed artifacts + an optional `result-extra.json`. Status is `failed` when `build-status.json` is `ok:false` (old files never masquerade as complete), `partial` when objects are missing or artifacts incomplete; derives a non-null `content_map` from the plan or the real PPTX outline and a comprehensive observed `compliance_checks` (mode, audience, time allocation, exact slide count, source preservation, template/master/layout inheritance, fonts, colours, footers, notes, evidence mapping, editability, export, rendering, validation). |
| `scripts/validate_delivery.py` | Contract + plan + task check: placeholder `case_id`, missing `output_contract` fields, stub PDF/PNG, non-OOXML PPTX, slide-count mismatch, missing planned table/picture, unapplied edits, missing citation maps, missing ledger/change-log, time-budget mismatch, object-over-text overlap, task.md constraints (mode, exact slide count, time budget, requested edits, literal table cells), byte-identical untouched slide XML for edit/adapt, template size/master/layout/theme fidelity. Backfills `result.json["validation"]`, refreshes `compliance_checks`, and downgrades `complete` on blockers. |
| `scripts/run_pipeline.py` | One-command orchestration once the plan is authored: auto-discovers real template/starting deck + mode from `/input`, runs inspect → extract → build → render → finalize → validate, and reports step status/blocks. Fails clearly when the plan or required base deck is missing (never invents content). |

All scripts use only the Python standard library, except `make_deck.py`, which prefers `python-pptx` and degrades gracefully when it is missing.

## Runbook

### 1. Inspect, then save a partial result immediately

```bash
python3 scripts/init_result.py --case /input/case.json --output /app/output
python3 scripts/inspect_inputs.py --input /input --out /app/work/inputs-inspection.json
python3 scripts/extract_source.py --input /input --out /app/work/source-evidence.md \
    --json /app/work/source-evidence.json
```

Read the inspection JSON (`requirements` holds evidence-backed mode, audience, time budget, **exact slide count**, language, requested edits, literal table cells, available PPTX names) and the actual `case.json`/`task.md`/material/workorder. `extract_source.py` writes the real page-anchored source text (and lists supplied media paths) to `/app/work/source-evidence.md`; quote locators and numbers from it, never from memory. Inspect the real template/starting PPTX (slide size, masters, layouts, theme fonts/colours, footers, existing slides/notes). Before authoring, create `/app/output` and write an initial `result.json` with the actual `case_id`, all `output_contract` fields, `status: "partial"`, `null` for undelivered artifacts and known gaps. Update it after each milestone.

### 2. Build the evidence ledger and the plan before authoring

Read the actual paper/material (`source-evidence.md` from `extract_source.py`) far enough to establish research question, context, methods, results, limitations and conclusion. Write `/app/output/claim-source-ledger.json` **before** authoring: one row per atomic claim (one numeric result, comparison, causal statement, limitation, or figure/table reading). Each row carries `claim_id`, `slide_id`, exact claim text, `source` (path/type), `locator` (page plus section/paragraph, table/figure/panel), the exact excerpt where feasible, every number with original precision/sign/unit/denominator, and the visual disposition (original figure, supplied table, permitted transformation, or none). `make_deck.py` will merge any claims/citations you put in the plan so the file is always present, but agent-authored ledger rows with exact quotes remain the primary evidence.

Write `/app/output/slide-plan.json` with **exactly** the requested number of slides. Set `slide_count` equal to `len(slides)` (create mode fails loudly on a mismatch). Per slide state `role` (title/context/methods/results/discussion/limitations/conclusion), one main message, selected claim ids, visual/source ids, `title`, `bullets`, `notes` (takeaway, uncertainty, transition, source locator), `duration_sec` (all slides summing to `time_budget_min * 60`), optional `citations` (strings or `{locator, source, quote, verified}` objects), optional `table` and optional `figure`. Figures resolve under `--media-root` (case `/input`), so use the real case-relative path (e.g. `artifacts/fig-1.png`). Do not round, normalise units, read values off plots, or promote a hypothesis to a finding. Conflicts go to the ledger's uncertainty notes, never silent resolution.

For **edit/adapt** also set the zero-based `results_slide` (and `table_target_name`, default `Results`) whenever you add/replace a results table or figure; if omitted the script auto-detects a table named `Results` and records skip errors that validation blocks on. A text edit is `{slide_index (zero-based), find, replace, reason, attribution_note?}`. Keep `find`/`replace` minimal and value-specific so untouched text on that page stays byte-identical.

### 3. Author or edit the editable deck

```bash
python3 scripts/make_deck.py --plan /app/output/slide-plan.json \
    --template <real-template.pptx> [--starting <real-starting-deck.pptx>] \
    --mode create|edit|adapt --media-root /input --out /app/output/presentation.pptx
```

- **create**: start from the required template; the script reuses its slide size, master, layouts and theme and emits exactly `len(plan["slides"])` slides (extra template slides are removed and residual non-placeholder sample text on reused slides is cleared). Fill titles, bodies, tables, figures and notes per plan.
- **edit/adapt**: start from the real starting deck. **Preserve every untouched page verbatim** — keep each page's original heading/body labels as literal substrings (e.g. keep `Model architecture`, `Training and comparison`, `Limitations and conclusion` on their own pages) and change **only** the explicitly requested value (e.g. `24.8` → `28.4`). Text replacement works across split runs and keeps run formatting; only the named target table is replaced (other tables keep byte-identical XML) and a replacement table keeps the target table's original box so it cannot grow over body text. In `adapt` mode a new results table clears the results slide's stale body text (unless `keep_results_body: true`) so old values cannot contradict the table. Never alter unrelated slides or the master to fix a local layout problem.

Results tables must be real editable `<a:tbl>` (not images, not plain text). Each data cell must carry the full `label value` string in the **same** cell (e.g. `Base 27.3`), never a label column split from a value column; keep exact numbers/units/panel labels read from the paper. When `task.md`/workorder specifies an exact table layout — e.g. a 2×2 summary whose cells are already merged strings like `Base 27.3`, `Big 28.4`, `Big EN-FR 41.8` with the unit `BLEU` in the corner cell — encode it **literally** as `table.cells = [[...], [...]]` (a row×column matrix of the exact cell strings) and let `make_deck.py` render it verbatim; do not re-derive or reshape the layout. A no-figure adapt case still renders a results table this way. Insert original source figures as images with their caption and locator retained; a table and a figure on the same slide are laid out side-by-side without overlapping each other or body text. If a planned figure file is missing, the build records `status:"missing"` in `change-log.json` and finalize reports `partial` (validation blocks) — never pretend it was embedded. Speaker notes explain the claim, evidence, transition and caveats, and end with a `Citation map:` line matching the ledger ids; notes text is updated paragraph-wise so untouched pages keep byte-identical notes XML and untouched paragraphs keep their run formatting. If a requested numeric edit conflicts with the slide's existing attribution (e.g. the slide says `Base` while the source table attributes the number to `Big`), perform only the requested value edit, do **not** silently relabel the slide, put the conflict in `attribution_note` and `result.json["exceptions"]`.

### 4. Export, render and inspect

```bash
python3 scripts/render_export.py --output /app/output
```

This deletes stale `previews/`/`presentation.pdf` from an earlier run, exports the **saved** deck to PDF and renders per-slide PNGs, checking that PDF pages and PNG count equal the saved PPTX slide count. Reopen the PPTX with `inspect_inputs.py`'s PPTX inspection to confirm package integrity, slide count, notes, layout references and editable tables. Inspect every rendered preview for clipping, overflow, overlap, unreadable text, missing/substituted fonts, blank slides, cropped images and footer/page-number consistency; compare page count and key visible numbers against plan and ledger. Fix the editable source, re-export and re-inspect; keep a restorable prior version under `/app/work`.

### 5. Finalise and validate

```bash
python3 scripts/finalize.py --case /input/case.json --output /app/output [--extra /app/output/result-extra.json]
python3 scripts/validate_delivery.py --output /app/output --case /input/case.json \
    --report /app/output/validation.json [--template <real-template.pptx>] [--starting <real-starting-deck.pptx>]
```

`finalize.py` fills the mechanical `result.json` fields (case_id, output_contract, artifact paths, status, non-null `content_map`) and merges any `result-extra.json` you wrote for `sources`, `uncertainties`, `changes` and `compliance_checks`. A `build-status.json` with `ok:false` forces `status:"failed"`; missing planned objects force `partial`. `validate_delivery.py` checks the contract plus plan-level facts (exact slide count, planned table/picture present, requested edits matched, citation maps present, ledger/change-log present, time budget, table/figure-vs-body overlap), **task.md constraints** (mode, exact slide count, time budget, requested edits, literal table cells), byte-identical untouched slide XML for edit/adapt, and template size/master/layout/theme fidelity (auto-detects `target-template.pptx`/`starting-deck.pptx` in the case dir when flags are omitted), backfills `result.json["validation"]`, refreshes `compliance_checks` and downgrades `complete` on blockers. Fix every blocker before finishing. `content_map` covers exactly the delivered slides; `compliance_checks` covers mode, audience, time allocation, exact slide count, source preservation, template/master/layout inheritance, fonts, colours, footers, notes, evidence mapping, editability, export and rendering — each with requirement, observed evidence and pass/fail/unknown. Mark `unknown` rather than `pass` when it could not be tested.

### One-command alternative (after the plan is authored)

Once `/app/output/slide-plan.json` exists you can replace steps 3–5 with:

```bash
python3 scripts/run_pipeline.py --input /input --output /app/output --work /app/work \
    [--plan /app/output/slide-plan.json] [--extra /app/output/result-extra.json]
```

It auto-discovers mode/template/starting deck from `/input` (so the wrong base deck cannot be passed), runs inspect → extract → make_deck → render → finalize → validate, and prints step return codes + blockers. It exits 2 with the parsed `requirements` when the plan is missing, so author the plan with `extract_source.py`/the real paper first. After fixing any blocker, re-run the single step or the whole pipeline.

## Failure handling

- **Missing paper/material/template/starting deck**: record the exact missing path, do not substitute invented content or a blank template, keep partial/failed status. `make_deck.py` writes `build-status.json {"ok": false}` on failure so pre-existing PDF/PNG/PPTX are never reported as this run's `complete` output.
- **Unreadable or image-only source**: try a real parser/OCR, keep page locators, record low-confidence regions; do not guess.
- **Missing figure or bitmap-only data**: use the supplied original visual where permitted; otherwise record the limitation (`status:"missing"` in change-log, `partial` status). Never manufacture data from pixels.
- **Exporter/font unavailable**: keep the real PPTX if one exists, set `export_artifact: null`, record the substitution and affected checks; do not claim export success.
- **Contradictory or infeasible exact count/time**: keep the stricter explicit constraint, document the conflict, never silently add/remove slides.
- **Late failure**: keep the last honest artifacts and a valid `result.json`; report partial status and real exceptions rather than deleting evidence.

## Self-checks before completion

- [ ] Real `/input` inventory done; case, task, material, workorder, paper and actual PPTX files were opened and read.
- [ ] Mode, audience, total time, exact slide count, language, preservation rules, template, fonts, colours and footers are explicitly checked.
- [ ] Ledger and plan preceded authoring; every claim, number, unit, caption and figure/table reference has a precise locator; per-slide `duration_sec` sums to the time budget.
- [ ] The PPTX is a real OOXML package, opens after saving, uses the required master/layouts, retains editable text/tables, carries notes with citations, and matches the exact count (no residual template pages).
- [ ] Edit/adapt kept untouched starting-deck pages/notes/tables verbatim and changed only requested values; `change-log.json` is complete and no edit has `replacements: 0`.
- [ ] Tables and figures exist as real objects, do not cover body text, and images match source aspect ratio; missing figures are recorded honestly.
- [ ] PDF and previews are genuine products of the saved PPTX (or honestly reported unavailable), with no stale preview pages; every available preview was inspected and corrections logged.
- [ ] `validate_delivery.py` reports no blockers.
- [ ] `result.json` is valid UTF-8 JSON with the actual `case_id`, every original contract root field, non-null `content_map`, and honestly reports sources, uncertainties, changes, compliance and exceptions.
- [ ] Nothing (artifact, citation, render, inspection, export) is asserted without observed evidence.