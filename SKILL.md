---
name: idea2ppt
description: Use idea2ppt to create template-faithful, editable PowerPoint decks from papers, reports, projects and a user-supplied PPTX template. Use whenever the user asks to read a final paper and template, plan a talk with a user-specified duration and slide budget, generate per-slide preview images before making the deck, apply a template one-to-one, rebuild a PPT with native editable text, shapes and tables, or turn approved slide previews into a final PPTX. Also trigger for Chinese requests such as 套用模板、结题汇报、答辩PPT、组会汇报、生成每页参考预览图、一比一实现可编辑PPT、根据论文和模板做汇报. Do not use for a text-only outline when template fidelity and an editable PPTX are not requested.
---

# idea2ppt

Build a paper-to-presentation pipeline that preserves a supplied PPT template and produces a final editable PowerPoint. The workflow has two deliberate checkpoints:

1. Plan the narrative and render every slide as a visual reference before creating a PPTX.
2. After the user approves or edits the previews, rebuild those pages with native PowerPoint objects and calibrate them using real PowerPoint renders.

Keep the checkpoints separate unless the user explicitly authorizes both stages in one request. Preview approval protects time: changing HTML is cheap, while moving native shapes across a deck is expensive.

## Core principle

Inherit the user's template, rebuild authored content as native objects, and use actual PowerPoint rendering as the feedback signal.

- Start from the supplied PPTX template, preserve its theme, masters and slide size, remove sample slides only in memory, and add fresh slides.
- Convert design coordinates from the preview canvas to the template's real EMU and point dimensions. Read the dimensions from the file instead of assuming a standard 13.333-inch slide.
- Keep titles, body copy, labels, cards, circles, arrows, gradients and data tables editable. Embed paper figures and photographs as images when their internal content is inherently visual.
- Render with the same presentation engine the user will use. PowerPoint desktop is authoritative on Windows. LibreOffice can be a fallback for inspection, with a note that fonts and gradients may differ.
- Treat numerical claims as data. Cross-check them against the final paper's tables and figures before writing them into a slide.

## Choose the stage

| User intent | Action |
|---|---|
| “根据论文和模板规划，每页生成预览，不制作 PPT” | Run Stage A only |
| “参考预览图一比一实现最终可编辑 PPT” | Run Stage B using approved previews |
| “先规划并预览，等我确认后再制作” | Run Stage A, stop at the approval checkpoint |
| “直接生成可编辑 PPT” with no previews yet | Build a small internal visual plan first, then proceed if scope is clear |
| Only asks for prose, a title, or a text outline | Do not invoke this workflow |

## Stage A: plan and render reference pages

### 1. Inspect the inputs

Locate the final paper, report or project material and the PPT template in the workspace root or paths supplied by the user.

- Read the final version first. When bilingual final files exist, use both for cross-checking, and use the user's requested presentation language for slide copy.
- Inspect the template's slide count, dimensions, layouts, recurring logos, colors, typography and visual rhythm. Use `scripts/inspect_template.py`.
- Render all template slides to images. Use `scripts/render_pptx.ps1` on Windows. Study which template pages fit cover, overview, process, result, table and conclusion content.
- Read paper sections that state the problem, contributions, method, evaluation protocol, main numbers, ablations, limitations and future work. Inspect the actual tables and figure captions rather than relying on the abstract alone.

Read `references/workflow.md` for the complete Stage A method and `references/template_measurement.md` when you need to measure the template.

### 2. Design the narrative before the visuals

Honor the user's total duration, slide count or range, audience, language, and desired depth. Duration is a task parameter, never a fixed skill constant. If the user specifies 3, 8, 12, or 20 minutes, allocate pages and speaking seconds to that budget. If duration or page count is missing, ask when it materially changes the design, or state a reasonable assumption based on the context and make it easy for the user to revise.

As one reference point only, a 5-minute research talk often works with 8-9 content-bearing pages and a speaking budget near 4:50. Treat that as an example, not a default that overrides the user. When only the duration is given, choose a page count that fits the content density and can be delivered comfortably within the time.

A strong default sequence for a research talk is:

1. Paper title and central question.
2. Original method and what was reproduced.
3. Diagnosis of the limitation.
4. Innovation one.
5. Innovation two.
6. Innovation three.
7. Protocol and quantitative main results.
8. Qualitative comparison.
9. Ablations, cost, limitations and conclusion.

Adapt this sequence to the paper. Do not force three innovations when the work has a different structure. Group components into the same directions the final paper uses.

Write a `plan.md` containing:

- a time table with start and end times that totals the user-specified duration,
- each slide's purpose and main takeaway,
- the original template page and layout pattern to inherit,
- source section, figure or table for each factual claim,
- a speaker script calibrated to the user-specified time budget,
- definitions, denominators, comparison baselines and caveats.

### 3. Build a fixed-canvas HTML preview for each slide

Use one fixed-size HTML canvas per slide. A 1280×720 CSS canvas is convenient for 16:9. Copy `assets/preview_starter.html` as a starting point.

Use real paper figures when they carry the argument. Extract images with `scripts/extract_pdf_assets.py`. Preserve aspect ratios. Keep charts readable at projection size.

Design rules that consistently match institutional and academic templates:

- Reuse the template's logo and dominant colors. Avoid inventing a new visual identity.
- Keep one clear takeaway per slide. Prefer a claim-style title over a generic label when evidence supports it.
- Use the template's recurring header, chapter badge and footer, but skip table-of-contents and section-divider pages when the time budget is tight.
- Keep the main result slide sparse. Put the full matrix in a compact table and emphasize only the peaks or decisive comparisons.
- Put definitions and scope near the chart they qualify. For example, state the diagnostic dataset and noise level above a diagnostic figure.
- Avoid unexplained acronyms on first use. Use consistent symbols and units.
- Keep text large enough for projection. On a 1280×720 canvas, body text is commonly 20-24 px, labels 22-26 px and slide titles 32-36 px, adjusted to the template.

### 4. Render and inspect every page

Render each HTML page with `scripts/render_html_previews.py` into a separate preview folder. Export 1920×1080 or higher when possible.

Inspect every slide image, not only the HTML source. Check:

- text wrapping and orphan characters,
- overlap with logos, badges, borders and the footer,
- clipped images or distorted aspect ratios,
- consistent typography and spacing across pages,
- numerical consistency across title, table, chart and narration.

Fix issues in the preview before presenting them. Create an `overview.png` contact sheet when it helps the user compare pages.

### 5. Stop at the approval checkpoint

Deliver the preview folder, `plan.md`, and a short `TODO.md` if the task requires tracked progress. Do not create a PPTX in a preview-only request.

Ask the user to review the pages. Interpret “可以直接用” or equivalent approval as permission to enter Stage B.

## Stage B: build the editable PPTX

### 1. Protect existing work

Check the workspace and Git status first. Preserve user edits, open drafts and original templates. Write to a new final filename unless the user explicitly names an existing target. If a file was renamed or resaved by the user, treat the actual current file as the source of truth and do not restore a tracked path with destructive Git commands.

### 2. Decide whether to edit or rebuild

- For small copy, number, position or style changes, edit a copy of the current PPTX and keep existing native objects.
- For a complete preview-to-deck conversion, rebuild from the original template as described below.

The bundled `scripts/deck_lib.py` provides tested native-object primitives. Import it or adapt its patterns to another library such as PptxGenJS.

### 3. Convert the design system from the actual template

Read the slide width and height in EMU from the template. For a preview canvas of the same aspect ratio:

```text
emu_per_x_px = slide_width_emu / canvas_width_px
emu_per_y_px = slide_height_emu / canvas_height_px
points_per_x_px = (slide_width_emu / 12700) / canvas_width_px
```

Use these factors for positions, font sizes, line spacing, border widths and corner radii. A 1280×720 canvas mapped to a 1600×900-point template uses 15875 EMU and 1.25 points per pixel. Mapping the same canvas to a 13.333-inch slide uses 0.75 points per pixel. Hard-coding either value for another template causes systematic scaling errors.

Read `references/template_measurement.md` before rebuilding a new template.

### 4. Use native objects for authored content

Use `scripts/deck_lib.py` for:

- text boxes with explicit fonts, East Asian typefaces and fixed line spacing,
- rectangles, rounded rectangles, ovals, chevrons, connectors and dashed borders,
- solid fills and multi-stop native gradients,
- native tables with explicit cell fills, fonts and borders,
- proportional image placement,
- hidden speaker notes.

Use images for the logo, paper architecture diagrams, original plots, equations embedded in figures, and qualitative image grids. Tell the user which elements remain image content.

Read `references/native_objects.md` for implementation patterns and common rendering traps.

### 5. Build in reviewable batches

When the task is large, build a coherent subset such as slides 1-3, render and inspect it, update the TODO, and commit only the files produced by that task. Continue with the next batch. Do not stage unrelated user changes.

For each batch:

1. Generate the PPTX.
2. Render all included slides through PowerPoint.
3. Compare them with the approved references and inspect them visually.
4. Fix layout or data issues at the generator source.
5. Update progress documentation.
6. Commit the logical feature when Git is available and the user asked for commits.

### 6. Add speaker notes when available

Put the approved narration into each slide's hidden notes when the plan contains a script. Confirm that adding notes leaves the slide render unchanged. Notes are useful during rehearsal and do not clutter projection.

### 7. Run final QA

Use `scripts/audit_pptx.py` with a task-specific JSON config. Run real PowerPoint rendering with `scripts/render_pptx.ps1`. When reference PNGs exist, compare with `scripts/compare_images.py`.

Minimum checks:

- PPTX opens cleanly and the ZIP package is intact.
- Slide count and dimensions match the agreed output.
- Authored copy and tables are native and editable.
- All non-empty text uses the intended font and has a real size.
- No template placeholders, unresolved markup or placeholder strings remain.
- Shapes stay within slide bounds.
- Notes exist when promised.
- Rendered pages have no clipping, overlap, missing glyphs or blank panels.
- Final file hash is recorded only for that saved version. Resaving in PowerPoint may change file size and hash without changing content.

Read `references/rendering_qa.md` for the full acceptance method and failure handling.

## Bundled tool routing

| Need | Tool |
|---|---|
| Inspect slide size, layouts, media, fonts and colors | `scripts/inspect_template.py` |
| List embedded PDF images or render a clipped page region | `scripts/extract_pdf_assets.py` |
| Render fixed-canvas HTML previews | `scripts/render_html_previews.py` |
| Build native PPTX objects | `scripts/deck_lib.py` |
| Render PPTX with real PowerPoint | `scripts/render_pptx.ps1` |
| Audit structure, editability, notes and bounds | `scripts/audit_pptx.py` |
| Compare rendered slides with references | `scripts/compare_images.py` |
| Verify installation and bundled primitives | `scripts/smoke_test.py` |

Scripts are dependency-light and operate on files in the workspace. Run `python scripts/<name>.py --help` for arguments. The PowerShell renderer needs Windows with Microsoft PowerPoint. HTML preview rendering uses Playwright when installed and can fall back to a local Chrome or Edge executable.

## Reference routing

- `references/workflow.md`: full two-stage workflow, narrative design, time budgeting and checkpoints.
- `references/template_measurement.md`: template inspection, coordinate mapping and style extraction.
- `references/native_objects.md`: native object patterns, fonts, gradients, tables and notes.
- `references/rendering_qa.md`: real rendering loop, comparisons and final acceptance.
- `references/case_study.md`: worked example from a nine-slide paper defense.
- `README.md`: installation, dependencies and quick start for another agent.

The `presentations`, `pdf` and `ppt-template-replica` skills may be available as complementary references. This skill packages the essential workflow and reusable tools so a fresh agent can operate without those skills, while those skills can still improve PDF handling or artifact-specific authoring.

## Completion standard

Finish only when the requested stage is complete. For a preview task, deliver inspected per-slide PNGs and the plan. For a final PPT task, deliver the PPTX, actual PowerPoint renders checked against the approved references, a QA report, the final path and any remaining visual limitations.
