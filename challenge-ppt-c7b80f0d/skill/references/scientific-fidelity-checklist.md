# Scientific fidelity checklist before freezing

Use this checklist after `validate_delivery.py` passes and before recording the final
`result.json`. Each row is a real, observed failure mode in paper-to-slide conversion:
the mechanical checker can miss it, so inspect the final PPTX, the exported PDF/PNGs,
and the evidence ledger together.

| # | Failure mode | What to verify on the final deck | Where to record |
|---|---|---|---|
| 1 | Metric–value mismatch | Each number keeps its own metric name and unit; swapped pairs such as time vs. cumulative device-hours are rejected; derived values are labeled as derived | `source-ledger.json` `value`/`unit`/`conditions`; `change-record.json` |
| 2 | Missing table cell shown as zero | Blank or unreported cells read "not reported"/"NR" or are omitted; true zeros stay 0 | ledger `verbatim_quote`; visible slide |
| 3 | Ranking scope overstated | A "best/state-of-the-art" claim covers every compared row in the source table; subset winners are phrased as subset comparisons | ledger `comparison`; slide title/claim |
| 4 | Multi-factor ablation attributed to one factor | Every simultaneously changed variable is named; no single-factor causal claim unless the source isolates it | ledger `conditions`; notes |
| 5 | Comparative direction or bar length reversed | Words match the numbers; bar/axis lengths are proportional to values; axes are labeled | slide visual inspection; notes |
| 6 | Error-bar type mislabeled | SD/SEM/CI matches the figure caption or text; if unstated, write "error type not reported" | ledger `conditions`; slide caption |
| 7 | Cited work presented as the authors' result | Prior work carries its author/attribution cue and stays visually distinct from this paper's results | ledger `attribution`; visible slide |
| 8 | Schematic treated as experimental data | Diagrams, masks, and textbook illustrations are labeled as schematic, not `figure_data` | ledger `evidence_type`; slide caption |
| 9 | Method diagram encodes the wrong mechanism | Check the actual geometry/mask (for example, an autoregressive mask must not expose future tokens) against the paper's description | slide visual inspection; `change-record.json` |
| 10 | Training parameter shown as inference parameter | Each hyperparameter or technique sits with the stage (training/inference) stated by the paper | ledger `conditions`; slide text |
| 11 | Equation exponent/sign/direction reversed | Symbols, signs, exponents, and the direction of change match the paper; when changed, recompute a numeric check | ledger `verbatim_quote`; `change-record.json` |
| 12 | Key value unreadable | Key numbers use readable size and contrast (not dark-on-dark, not tiny); check the rendered PNG, not only the XML | `render-report.json`; preview image |
| 13 | Main slide hidden from slideshow | Main conclusion/result slides have no `show="0"` flag; visible order matches the plan | `layout-audit.json`; `validation-report.json` |
| 14 | PDF or preview out of sync | PDF was re-exported from the final PPTX; every page's key text matches; previews are numbered 1:1 in slide order with no duplicates | `render-report.json`; preview hashes |
| 15 | Template identity lost | Master/theme name, logo, footer, and brand markers recorded before editing still appear in rendered pages | `change-record.json`; rendered PNG |
| 16 | Slide not editable | Titles, claims, and key numbers are native text shapes, not one flattened screenshot with an editable footer | `layout-audit.json`; XML check |
| 17 | Notes on the wrong slide or contradicting values | Each notes block matches its own slide topic and agrees with the paper/ledger values | `slide-evidence.json`; PPTX notes parts |
| 18 | Talk duration ignored | If the task gives a duration, per-slide estimated times fit the limit and backup-only material is marked as backup | page plan; notes |
| 19 | Template placeholder capacity exceeded | Long titles/multi-panel figures/tables fit the supplied layout without clipping or extreme autofit | rendered PNG; `layout-audit.json` |

## Evidence to retain

- `source-ledger.json`: one item per inspected evidence unit with exact quote, locator,
  attribution, type, and conditions.
- `slide-evidence.json`: one record per slide with claim, sources, and notes.
- `change-record.json`: every correction or blocked change, including recorded template
  identity markers and any derived-value calculation.
- `render-report.json`: actual renderer, font/template check, page-by-page findings,
  and unresolved issues.
- `validation-report.json` and `layout-audit.json`: mechanical checks; passing them does
  not replace scientific or visual review.
