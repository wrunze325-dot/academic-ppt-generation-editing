---
name: academic-deck-native-revisions
description: Generate academic presentations using the actual template or perform exact native PPTX edits with evidence, page-level diffs, version preservation and a genuine rendered export.
---

# Academic presentations with auditable native revisions

Use the actual case and workorder to decide what to generate or edit. The
public interface example is not a formal source deck. Keep the original deck
and workstation artifacts unchanged.

1. Read actual `/input/case.json`, `/input/material.json` and
   `/input/artifacts/slide-workorder.json`. Run
   `python /skills/weekly-skill/run.py inspect --input /input`.
   Identify real starting deck, actual target template, allowed slides and
   objects, audience, time, fixed total pages, source materials and output
   contract. If the workorder gives a narrative instruction instead of IDs,
   inspect the actual package to resolve unique shape ID or name. Do not
   guess the locations or substitute generic decks. Preserve literal text
   preconditions and declare the whole intended change list before execution.
2. Design an evidence-linked plan: for generated slides choose a single job
   per slide (question, method, evidence, uncertainty, or conclusion), write
   a short title/bullets and separate speaker notes. Match units, method,
   denominator, figure/table and attribution to real source. For targeted
   edits, use exact slide number, existing shape ID or unique name, expected
   text, replacement and verified references. Preserve all other XML members,
   masters, colors, footers, notes, native charts, images and links. If a
   required cross-master adaptation cannot safely preserve the existing
   structure, report the limitation; do not call a newly generated imitation
   the edited parent. Cite an actual PDF crop when the figure's numeric
   source data are unavailable, not reconstructed curve data.
3. Put the plan in `/app/work/plan.json` (schema in README) and run
   `python /skills/weekly-skill/run.py build --input /input --plan /app/work/plan.json --out /app/output`.
   The engine stages the single revision and verifies it before installing
   the result marker. Retry into a fresh folder, never merge newer slides
   with an earlier PDF or previews. If a real runtime renderer is supplied
   separately, invoke it on the actual deck and validate its page count,
   preview pixels and provenance before finalizing.
4. Open the real `presentation.pptx`, `presentation.pdf` and per-page PNG previews.
   Compare generated template inheritance and editor scope. For edits check
   the changed OOXML members and each unauthorized page's rendered pixel
   comparison in change-record.json. Confirm actual page sequence, editable
   text, font readability, unchanged footers, speaker timing, crop bounds
   and evidence; proof of a matched quote or bounding box does not prove a
   scientific inference. Preserve originals for unambiguous rollback and
   document any missing materials, partial artifacts or renderer failure.
   Run `run.py verify --out /app/output` for actual file hashes.

Always include original case ID and all original output_contract root fields.
Default public-interface fields are case_id, status, editable_source,
export_artifact, content_map, compliance_checks and exceptions. Artifacts are
presentation.pptx and a real PDF, not placeholders. Use result_fields for
additional case bindings and status_values for actual enum values.
