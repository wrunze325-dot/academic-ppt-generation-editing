# Native academic deck revision

This is a source-only Agent Skill for **ppt-6ad93034**, not the formal case
material. It reads actual work orders, makes a native deck or edits exact text
slots, renders real Office previews, and publishes one standalone revision
with the result marker last. Previous output folders are not overwritten.

Runtime: Python 3.10+, python-pptx 1.0.2, lxml, PyMuPDF, Pillow, and jsonschema
for full schema validation. An installed LibreOffice `soffice` (or absolute
`SOFFICE` executable path) is needed for the built-in real PDF/PNG export.
A missing renderer is explicitly not success. No network at runtime.

## Case and plan

`run.py inspect --input INPUT` reads case.json, material.json and
artifacts/slide-workorder.json and lists material paths. Use the actual file
paths specified in those documents. Default names are
`artifacts/target-template.pptx` and `artifacts/starting-deck.pptx`; a
plan can name the actual case-relative files via template and starting_deck
when the workorder does not specify them. Use a fresh valid output directory
outside the original inputs. No default generic template if an actual one
is required.

Every evidence record is `{"id":"r1","file":"paper.pdf","page":4,"quote":"exact source text"}`.
Page is physical one-based, not the printed page label. Optional bbox consists
of four unrotated top-left PDF point coordinates, producing a real source
crop; reference crop IDs in a slide's pictures array. Quotes match real PDF or
UTF-8 files and do not certify inferred causation, attribution, or direction.
Each numeric statement must keep value and unit together in one checked quote.
Split multi-study comparisons into separately sourced statements. Inspect
direction, cohort and statistical assumptions manually.

Generated slide plan entries: title, bullets (strings), notes, evidence
(list of IDs); optional layout, pictures, role, seconds. Use
`mode:"generate"` and the real template. Choose layout by exact name, first
master's zero-based index, or a master/layout selector; see new_deck.py.
Targeted edit uses `mode:"edit"` or `"adapt"` for compatible inherited
masters and exact edits as in example/edit-plan.json. Paragraph breaks in
expected text use newline; existing soft breaks use vertical tab. Ambiguous
targets, mixed-style replacements that cannot preserve formatting, added
paragraphs, live fields, signed packages, macros, and undeclared
cross-master adaptation are rejected, not approximated. A comparison of
rendered pixels against the parent is additional evidence of preservation.

```sh
python run.py build --input /input --plan /app/work/plan.json --out /app/output
python run.py verify --out /app/output
```

Required result fields follow the actual contract. `result_fields` may set
additional fields using `{"$file":"existing-output-name"}` or
`{"$from":"context/path"}`. The editable source and export always point to
actual files. Files include plan, claim-source, time-plan, change-record,
content-map, audit and hash manifest. No old deliverable is consumed by a
new output folder; retain the previous revision to roll back. Inspect the
actual PDF and PNGs for cropping, fonts and content, not solely technical
checks.

The example describes a fictional input and operation, not a formal test or
precomputed answer. It requires you to create an editable synthetic deck
with the indicated text and source yourself; it ships no binary artifact.
