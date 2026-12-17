# Minimal invocation example (illustrative, not an official case)

This example shows the interface only. It is not an organizer case, a hidden test, or a
claimed score. Replace every field with the actual `/input/case.json`, paper, template,
and contract supplied at runtime.

## Illustrative input

```json
{
  "case_id": "example-case-001",
  "task": "Create an 8-slide, 10-minute academic talk from paper.pdf using template.pptx.",
  "output_contract": {
    "required": ["case_id", "status", "artifact_paths", "sources", "uncertainty"]
  }
}
```

## Invocation

The evaluator installs this Skill under `/skills/weekly-skill` and gives the task to an
Agent. A minimal run reads the inputs, builds the evidence ledger, designs a claim-led
page plan, creates an editable deck from the supplied template, writes native speaker
notes, then audits, renders, and validates:

```bash
# from the task working directory after reading /input/task.md and /input/case.json
python3 /skills/weekly-skill/scripts/audit_pptx.py \
  --deck /app/output/presentation.pptx --report /app/output/layout-audit.json
python3 /skills/weekly-skill/scripts/validate_delivery.py \
  --output /app/output --case /input/case.json
```

## Illustrative output

An illustrative result contains `presentation.pptx` (8 editable slides with native
speaker notes and the supplied template's master/layout/footer), `presentation.pdf`,
`previews/1.png` ... `previews/8.png`, `source-ledger.json`, `slide-evidence.json`,
`layout-audit.json`, `render-report.json`, `change-record.json`,
`validation-report.json`, and `result.json` with `case_id` copied from the input.
A real run reports actual tool/font versions and honest `complete`/`partial`/`blocked`
status; missing rendering or unreadable inputs are disclosed, never fabricated.
