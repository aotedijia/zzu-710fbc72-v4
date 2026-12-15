---
name: academic-ppt-template-adapter
description: Adapt existing academic PowerPoint decks (.pptx) or scientific manuscripts into target institutional/conference PPTX templates with 100% Slide Master, Slide Layout, theme color (a:clrScheme), theme font (a:fontScheme + CJK fallback), and footer/slide-number inheritance. Handles 4:3 <-> 16:9 aspect-ratio reflow, lossless image/table/notes migration, targeted in-place editing, LibreOffice PDF/PNG preview rendering, and 14-point automated template-compliance and WCAG contrast auditing.
---

# Academic Presentation Template & Layout Adapter

Use this skill whenever an academic presentation task requires adapting an existing `.pptx` deck to a new institutional/conference `.pptx` template, building a new academic deck natively onto a supplied `.pptx` template, refactoring aspect ratios (`4:3 <-> 16:9`), unifying typography/color/layout consistency across every slide, or performing targeted in-place revisions while preserving Slide Masters, Layouts, and provenance.

## Quick Mode Decision Table

Inspect `case.json` and the input files first, then choose the exact mode:

| Case Input | Mode | Primary Script Chain |
|---|---|---|
| Existing starting `.pptx` deck + target `.pptx` template (re-skin, `4:3 <-> 16:9` migration, master/layout adoption) | **Mode A — Deck → Template Migration** | `env_and_input_probe.py` → `inspect_pptx_template.py` (source + target) → `migrate_deck_to_template.py` → (optional `edit_pptx.py` polish) → `render_and_audit_pptx.py --template` → `build_result_json.py --migration-report-json` |
| Source manuscript/notes/PDF + target `.pptx` template (or clean 16:9 fallback) | **Mode B — Manuscript + Template → New Deck** | `env_and_input_probe.py` → `inspect_pptx_template.py` → `extract_paper_assets.py` → author `deck_spec.json` → `validate_deck_spec.py` → `build_deck.py --template` → `render_and_audit_pptx.py --template` → `build_result_json.py` |
| Existing `.pptx` deck + targeted revision instructions (keep current master, fix specific slides/figures/notes/text) | **Mode C — In-Place Targeted Revision** | `env_and_input_probe.py` → `inspect_pptx_template.py` → author `edit_ops.json` → `edit_pptx.py` → `render_and_audit_pptx.py` → `build_result_json.py --changelog-json` |

---

## Step-by-Step Execution Workflow

All commands run relative to the skill directory (`<SKILL_DIR>`, e.g. `/skills/weekly-skill` in Harbor).
- **Harbor Runtime Paths**: Read original inputs from `/input/case.json` and `/input/task.md` (plus actual `.pptx`/`.pdf` files under `/input`); keep scratch artifacts in `/app/work`; write final deliverables (`.pptx`, `.pdf`, `slides_png/`, `slide_evidence_map.json`, `migration_deviation_report.json` or `change_log.json`, `pptx_audit.json`, and `result.json`) under `/app/output`. Never write outputs inside `<SKILL_DIR>`.
- **Budget Discipline**: Complete Steps 1–5 once cleanly to produce valid deliverables under `/app/output` early, then spend remaining turns only fixing concrete `FAIL` or high-severity visual audit items.

### Step 1 — Probe Runtime Environment & Input Files
Verify `python-pptx`, `pymupdf`, `Pillow`, `soffice`/`libreoffice`, installed fonts, and every input file:

```bash
python <SKILL_DIR>/scripts/env_and_input_probe.py \
  --input-dir <INPUT_DIR> \
  --work-dir <WORK_DIR> \
  --output-dir <OUTPUT_DIR> \
  --out <WORK_DIR>/env_probe.json
```

### Step 2 — Inspect Target Template (and Starting Deck if Present)
Extract exact canvas dimensions, Slide Masters, Slide Layouts, placeholder coordinates, `a:clrScheme` (12 theme colors), `a:fontScheme` (major/minor Latin & EA fonts), and `footer_top_in` safe-band:

```bash
python <SKILL_DIR>/scripts/inspect_pptx_template.py \
  --pptx <TARGET_TEMPLATE_PPTX> \
  --out <WORK_DIR>/target_template_profile.json
```

If adapting an existing deck (Mode A or Mode C), also inspect the starting deck:

```bash
python <SKILL_DIR>/scripts/inspect_pptx_template.py \
  --pptx <SOURCE_DECK_PPTX> \
  --out <WORK_DIR>/source_deck_profile.json
```

### Step 3A — Mode A: Lossless Deck-to-Template Migration (`4:3 <-> 16:9`, 100% Slide & Chart Preservation)
Migrate **every** slide from `<SOURCE_DECK_PPTX>` onto `<TARGET_TEMPLATE_PPTX>` natively: inherits Slide Master, Layouts (`Title Slide`, `Section Header`, `Two Content`, `Title Only`, `Title and Content`), `a:clrScheme`, `a:fontScheme` + strict OOXML `<a:ea>` CJK binding, and background-aware WCAG contrast; strips old source footers; preserves all embedded pictures (`PICTURE` and `PicturePlaceholder`) with exact aspect ratio, reconstructs native PPTX charts at 240 DPI in the target template's theme palette, preserves native editable tables and speaker notes without double-bullets:

```bash
python <SKILL_DIR>/scripts/migrate_deck_to_template.py \
  --source-pptx <SOURCE_DECK_PPTX> \
  --template <TARGET_TEMPLATE_PPTX> \
  --out-pptx <WORK_DIR>/adapted_deck.pptx \
  --out-report <WORK_DIR>/migration_deviation_report.json \
  --out-evidence <WORK_DIR>/slide_evidence_map.json \
  --asset-dir <WORK_DIR>/migrated_assets
```

Optional: pass `--font-name "Noto Sans CJK SC"` (or another installed font) if an institutional style guide requires a specific override. If post-migration text condensation or slide polish is also requested, follow immediately with Step 3C (`edit_pptx.py`) on `<WORK_DIR>/adapted_deck.pptx`.

### Step 3B — Mode B: Build a New Adapted Deck from Manuscript + Template
1. Extract text, headings, captions, native tables (`find_tables`), embedded images, and (if needed) cropped figure panels (`--crop-box "page:x0,y0,x1,y1:filename.png"` at ≥200 DPI):

```bash
python <SKILL_DIR>/scripts/extract_paper_assets.py \
  --file <SOURCE_PAPER_PDF_OR_MD> \
  --render-pages-dir <WORK_DIR>/paper_pages \
  --extract-images-dir <WORK_DIR>/paper_images \
  --out <WORK_DIR>/paper_extracted.json
```

2. Author `<WORK_DIR>/deck_spec.json` following [references/deck_spec_template.json](references/deck_spec_template.json) and [references/template_adaptation_rules.md](references/template_adaptation_rules.md). Map each slide's `layout_index` or `layout_type` (`title`, `content`, `two_column`, `figure_focus`, `table_slide`, `comparison`, `summary_limitations`) to the target template's real layouts.
3. Validate `<WORK_DIR>/deck_spec.json` (exits `0` on warnings, `1` only on fatal schema/missing-asset errors):

```bash
python <SKILL_DIR>/scripts/validate_deck_spec.py \
  --spec <WORK_DIR>/deck_spec.json \
  --paper-extracted <WORK_DIR>/paper_extracted.json \
  --template-profile <WORK_DIR>/target_template_profile.json \
  --out <WORK_DIR>/spec_validation.json
```

4. Build the editable PPTX directly on top of `<TARGET_TEMPLATE_PPTX>` (reusing native template `Title`, `BODY`, and `Two Content` placeholders with width+height-aware bullet fitting, metric-compatible Linux font mapping, and up to 10-row highlight-preserving native tables):

```bash
python <SKILL_DIR>/scripts/build_deck.py \
  --spec <WORK_DIR>/deck_spec.json \
  --template <TARGET_TEMPLATE_PPTX> \
  --out-pptx <WORK_DIR>/adapted_deck.pptx \
  --out-evidence <WORK_DIR>/slide_evidence_map.json
```

### Step 3C — Mode C: Targeted In-Place Revision (Optional Post-Migration Polish or Standalone Edit)
Author `<WORK_DIR>/edit_ops.json` using supported actions (`update_title`, `update_bullets`, `replace_text`, `update_notes`, `replace_image`, `add_image`, `update_table_cell`, `add_citation_strip`, `insert_slide`, `delete_slide`, `reorder_slides`) and apply with full SHA256 changelog provenance:

```bash
python <SKILL_DIR>/scripts/edit_pptx.py \
  --input-pptx <IN_PPTX> \
  --ops <WORK_DIR>/edit_ops.json \
  --out-pptx <WORK_DIR>/adapted_deck.pptx \
  --out-changelog <WORK_DIR>/change_log.json
```

### Step 4 — Render PDF/PNG Previews & Run 14-Point Template Audit
Always pass `--template <TARGET_TEMPLATE_PPTX>` whenever a target template was specified so `template_master_inheritance`, `batch_consistency_check`, and `wcag_color_contrast` are verified programmatically alongside LibreOffice PDF & per-slide PNG visual sanity checks:

```bash
python <SKILL_DIR>/scripts/render_and_audit_pptx.py \
  --pptx <WORK_DIR>/adapted_deck.pptx \
  --template <TARGET_TEMPLATE_PPTX> \
  --out-pdf <WORK_DIR>/adapted_deck.pdf \
  --out-png-dir <WORK_DIR>/slides_png \
  --evidence-map <WORK_DIR>/slide_evidence_map.json \
  --out-audit <WORK_DIR>/pptx_audit.json
```

Inspect `<WORK_DIR>/pptx_audit.json` (and review rendered per-slide PNGs under `<WORK_DIR>/slides_png/` when LibreOffice and vision are available) for crowding, clipping, contrast, or figure legibility. Fix any `FAIL` (`shape_bounds_overflow`, `image_aspect_ratio_check`, `template_master_inheritance`, `wcag_color_contrast`) or concrete defect via `deck_spec.json` or `edit_pptx.py`, then re-run Step 4 before packaging.

### Step 5 — Assemble Contract-Safe `result.json`
Verify every declared editable `.pptx` and export artifact on disk (byte size + SHA256) and write `result.json` compliant with [references/output_contract_guide.md](references/output_contract_guide.md):

```bash
python <SKILL_DIR>/scripts/build_result_json.py \
  --case-json <CASE_JSON> \
  --status completed \
  --summary "<Concise truthful summary of template adaptation, slides preserved, and audit results>" \
  --editable-source <WORK_DIR>/adapted_deck.pptx \
  --export-file <WORK_DIR>/adapted_deck.pdf \
  --evidence-map-json <WORK_DIR>/slide_evidence_map.json \
  --migration-report-json <WORK_DIR>/migration_deviation_report.json \
  --audit-json <WORK_DIR>/pptx_audit.json \
  --out <WORK_DIR>/result.json
```
*(Omit `--export-file <pdf>` if LibreOffice is absent on the host, or pass `--changelog-json` when `edit_pptx.py` was run; never list a non-existent file.)*

---

## Non-Negotiable Quality Gates

1. **True Master & Theme Inheritance**: Never recreate a blank presentation and "eyeball" a template's appearance. Always open `<TARGET_TEMPLATE_PPTX>` as the base `Presentation`, preserve its Slide Masters, Slide Layouts, `a:clrScheme`, `a:fontScheme`, and footer/slide-number placeholders, and clear only sample starter slides.
2. **100% Slide & Content Preservation**: In Mode A migration, adapt **every single slide** (never stop after slides 1–3). Preserve every figure (aspect ratio error ≤ 8%), native editable table, and speaker note, logging any font substitution or reflow note honestly in `migration_deviation_report.json`.
3. **Typography, Footer Safety & WCAG Contrast**: Keep body text ≥ 13 pt (captions/citations ≥ 9.5 pt), keep every shape inside canvas bounds and strictly above template `FOOTER`/`SLIDE_NUMBER` placeholders, and ensure WCAG contrast (≥ 4.5:1 body, ≥ 3.0:1 large/bold headers) on all solid-filled headers, banners, and table cells.
4. **Honest Provenance & Zero Fabricated Evidence**: Every scientific claim, number, figure, and table must trace back to the supplied source files; never invent results, citations, or unseen visual checks. If LibreOffice is unavailable, report `pdf_export_sanity`/`png_visual_sanity` as `SKIPPED` rather than claiming visual inspection succeeded.

## Reference Guides
- [references/template_adaptation_rules.md](references/template_adaptation_rules.md) — 4:3 ↔ 16:9 reflow geometry, master/layout mapping, font fallback, and contrast hierarchy.
- [references/adaptation_presets.json](references/adaptation_presets.json) — Machine-readable typography ladders, contrast thresholds, and batch-consistency tolerances.
- [references/deck_spec_template.json](references/deck_spec_template.json) — Canonical schema for Mode B `deck_spec.json`.
- [references/output_contract_guide.md](references/output_contract_guide.md) — Artifact provenance and `result.json` contract checklist.
- [references/troubleshooting.md](references/troubleshooting.md) — Fast fixes for CJK fonts, LibreOffice timeouts, placeholder ghost text, and aspect-ratio distortion.
