---
name: academic-presentation-template-adaptation
description: Adapt academic presentations and research material into a supplied editable PowerPoint template. Use for moving a starting deck to a different real theme, master or page layout, filling native placeholders, fitting source figures without distortion, and validating page-specific evidence, notes and exports.
---

# Academic PowerPoint Template Adaptation

Read the case brief and its actual editable template before deciding how to restructure the presentation. Keep audience, slide count, speaking duration, required content and original output contract in view. In Harbor read `/input/case.json` and task.md, use `/app/work` for intermediate material, and place the requested editable deck, actual previews, evidence and `result.json` in `/app/output`. Inspect the listed environment resources before selecting a builder or renderer.

## Bind content to the template

1. Inventory the target template and starting PPTX separately using `adapter.py inspect`. Note actual canvas dimensions, layouts, master and theme, editable slot IDs, reused footer/logo positions, title and body capacity. Work on a copy. A similar-looking deck satisfies the template only when the target master and layout relationship is real. Choose each page type from the existing native layouts.
2. Build a per-page mapping. For each page record its claim, audience purpose, layout, evidence IDs, speaking time and actual presenter text. Compare with the starting deck and cover required editable text, figures, labels, notes and any editable tables or charts. Transfer unchanged statements from the starting XML slots when adapting format. Make any intentional change explicit in the plan and change record. Read source files for claim, numerical values, units, comparison group, uncertainty, panel label and citation location. A page-level reference should include the relevant figure, table or passage, and keep a necessary caveat visible.
3. Use [the template workbench](references/template.md) to apply the plan and reopen it for verification. With the helper, shared target master, layout and theme bytes stay intact. Fit a source PNG proportionally inside its assigned box. For native charts, tables, placeholders with complex editable content, or inline styles required by the case, use the available application or PPTX authoring library to preserve that content. Record explicit fallbacks for missing layouts, deleted objects or broken assets. Reflow inside the template, split only when slide count permits, and shorten only where scientific meaning and scope remain intact.

## Render and verify the deliverable

- After the final editable save, run the template workbench verifier on the actual deck. Confirm each planned source picture is attached to its intended page and intersects the slide canvas. Review any partial intersection, image crop, overlapping author-selected objects, or grouped/rotated placement on the real export. Verify that retained axes, marks, labels, and other essential features remain visible.
- Verify the actual emitted slide count, layout connections, master registration, theme, presenter notes, editable slots and evidence links. Compare the same input source version and checked contents with the starting deck. Track real changes, unresolved ambiguities and the actual outputs. A correct package check is one part of delivery.
- Export the final file through an available office renderer. Rasterize all PDF pages at the review size and inspect them. Check typeface substitutions and clipped text, figures and axes, footers, figure references, page order and slide-level claims against the editable deck. Compare PDF page count and canvas proportion to the actual saved PPTX. Preserve the export command, version, output hashes and any fault. Use native workbook or slide charts only where the required editability can be confirmed.
- Populate `result.json` from the case's original `case_id` and `output_contract`, preserving keys and types. Reference existing editable files, the actual exports, source locators and known limits. If a renderer or font is unavailable, retain usable output and report what the missing dependency prevented. Save a valid partial promptly when source, template or evaluation constraints prevent a complete delivery.

When adapting an uncropped PNG already embedded in the starting slide, use `from_picture_id` with its numeric object ID from `adapter.py inspect` in the figure entry instead of `source`, and keep `from_slide` on that page. Supply the target `box_in`, alt text and evidence. The adapter transfers the original embedded bytes and records their location and digest. If the original is cropped, verify and supply the visible panel asset. Inspect each actual output page for unintended occlusion.

## Render and finish

For a deck at `/app/output/presentation.pptx`, run the bundled renderer:

```bash
python scripts/delivery.py render /app/output/presentation.pptx /app/output
```

The command uses LibreOffice, pypdf and pdftoppm. Pass `--count` for the exact requested count. If a version of the deck has been exported by the provided native renderer, pass that same version's PDF via `--native-pdf` and its actual version via `--renderer-version`. The export record identifies supplied versus regenerated files. An optional `--witnesses` JSON such as `{"2":["2.10 mV"]}` verifies exact critical visible text on those PDF pages. Inspect every real preview for figure legibility, logical reading order, clipping and alignment.

Write the original root fields and types from the actual case into `result.json`. Check field presence and deliverable files with `python scripts/delivery.py check-result /input/case.json /app/output/result.json --artifact presentation.pptx --artifact presentation.pdf`. Add the requested artifact paths as needed. When a required export cannot be completed, keep the editable draft and record the actual partial status and reason.
