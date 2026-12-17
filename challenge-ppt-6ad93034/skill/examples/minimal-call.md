# Minimal example (illustrative — not an official case)

Given `/input/paper.pdf` (a five-page ML paper), `/input/target-template.pptx`, and a
task requiring a five-slide, eight-minute reviewer talk, ask the agent:

> Native-load `academic-slides-evidence-template` on the current `/input` case and
> deliver an editable, template-faithful five-slide deck under `/app/output`.

The agent follows the `SKILL.md` runbook and ends with:

```bash
python3 scripts/inspect_inputs.py --input /input --out /app/work/inputs-inspection.json
python3 scripts/extract_source.py --input /input --out /app/work/source-evidence.md
# use the real page-anchored evidence + parsed requirements to author the plan
python3 scripts/run_pipeline.py --input /input --output /app/output --work /app/work
# (auto-discovers mode/template/starting deck; or run make_deck/render/finalize/validate)
```

The validator enforces the parsed `task.md` requirements (mode, exact slide count,
time budget, requested edits, literal table cells), preserves untouched slide XML
byte-for-byte in edit/adapt, checks template masters/layouts/theme bytes, and writes
comprehensive `compliance_checks` with observed evidence.

The plan must set `slide_count` equal to `len(slides)` and give each slide a `duration_sec`
so the per-slide durations sum to `time_budget_min * 60`. For edit/adapt also set the
zero-based `results_slide` (and `table_target_name`, default `Results`) when replacing a
results table; edit/adapt commands pass `--starting /input/starting-deck.pptx` and the
matching `--mode edit|adapt`.

Expected illustrative output (labelled as an example, not a formal answer):

```
/app/output/presentation.pptx   # editable OOXML, template master/layout/theme, notes + citations
/app/output/presentation.pdf    # real export
/app/output/previews/slide-*.png# per-slide renders
/app/output/slide-plan.json
/app/output/claim-source-ledger.json
/app/output/change-log.json
/app/output/validation.json
/app/output/result.json         # case_id + all output_contract fields, status matches reality
```