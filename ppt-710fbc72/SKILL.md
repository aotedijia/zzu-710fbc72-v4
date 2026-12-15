---
name: academic-ppt-template-adapter
description: Adapt existing academic PowerPoint decks (.pptx) or scientific manuscripts into target institutional/conference PPTX templates with 100% Slide Master, Slide Layout, theme color (a:clrScheme), theme font (a:fontScheme + CJK fallback), and footer/slide-number inheritance. Handles 4:3 <-> 16:9 aspect-ratio reflow, lossless image/table/notes migration, targeted in-place editing, LibreOffice PDF/PNG preview rendering, and 14-point automated template-compliance and WCAG contrast auditing.
---

# Academic Presentation Template & Layout Adapter (`academic-ppt-template-adapter`)

Adapt existing academic `.pptx` decks into target institutional/conference `.pptx` templates (`4:3 <-> 16:9` aspect reflow), build new decks natively onto supplied `.pptx` templates, unify cross-slide typography/color/layout consistency, or apply targeted in-place revisions while preserving Slide Masters, Layouts, and provenance.

## Core Scientific & Template Integrity Rules (Mandatory)

1. **Read actual input files first — never fabricate evidence or eyeball a template.** Inspect `/input/case.json`, `/input/task.md`, target `.pptx` template, and source `.pptx`/`.pdf` before planning. Always open `/input/<target_template.pptx>` as the base `Presentation`, preserving Slide Masters, Layouts, `a:clrScheme`, `a:fontScheme` (+ CJK `<a:ea>`), and footer/slide-number placeholders.
2. **100% slide & content preservation in Mode A migration.** Adapt **every single slide** (never stop after slides 1-3). Preserve all embedded figures (aspect-ratio error `<= 8%`), native editable tables (with WCAG-contrasting header text), bullets, and speaker notes, logging any reflow/font substitution honestly in `migration_deviation_report.json`.
3. **Typography, footer safety & WCAG contrast.** Keep body text `>= 13 pt` (captions/citations `>= 9.5 pt`), keep every shape inside canvas bounds and above template `FOOTER`/`SLIDE_NUMBER` placeholders, and ensure WCAG contrast (`>= 4.5:1` body, `>= 3.0:1` large/bold headers; light ink on dark-background templates).
4. **Honest provenance & rendering reporting.** Every claim, number, figure, and table must trace to source files; if LibreOffice is absent, report `pdf_export_sanity`/`png_visual_sanity` as `SKIPPED` rather than claiming visual inspection succeeded.
5. **Build early, then visually refine (64 requests / 900s).** Persist complete deliverables under `/app/output` early (`.pptx`, `.pdf`, `slides_png/`, `slide_evidence_map.json`, `migration_deviation_report.json` or `change_log.json`, `pptx_audit.json`, `result.json`), inspect `pptx_audit.json` **and** rendered `slides_png/*.png`, then resolve any `FAIL` or visual defect before finalizing. Never write inside `$SKILL_DIR`.

## Quick Mode Decision Table

| Case Requirement | Primary Pipeline | Key Deliverables |
|---|---|---|
| **A. Deck -> Template Migration** (existing `.pptx` + target `.pptx`, `4:3 <-> 16:9`) | `inspect_pptx_template.py` (source + target) -> `migrate_deck_to_template.py` -> (optional `edit_pptx.py`) -> `render_and_audit_pptx.py --template` | `adapted_deck.pptx`, `adapted_deck.pdf`, `slides_png/*.png`, `migration_deviation_report.json`, `slide_evidence_map.json`, `pptx_audit.json` |
| **B. Manuscript + Template -> New Deck** (PDF/MD + target `.pptx`) | `inspect_pptx_template.py` + `extract_paper_assets.py` -> `validate_deck_spec.py` -> `build_deck.py --template` -> `render_and_audit_pptx.py --template` | `adapted_deck.pptx`, `adapted_deck.pdf`, `slides_png/*.png`, `slide_evidence_map.json`, `pptx_audit.json` |
| **C. Targeted In-Place Revision** (keep current master, fix specific slides) | `inspect_pptx_template.py` -> `edit_pptx.py` -> `render_and_audit_pptx.py` | `adapted_deck.pptx`, `adapted_deck.pdf`, `change_log.json`, `pptx_audit.json` |

## Skill Paths

```bash
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
```

Workspace: `/app/work`. Final deliverables: `/app/output`.

---

## Step-by-Step Execution Playbook

### Step 0: Probe Environment, Input Contract, Fonts & LibreOffice

```bash
python3 "$SKILL_DIR"/scripts/env_and_input_probe.py \
  --input-dir /input \
  --work-dir /app/work \
  --output-dir /app/output \
  --out /app/work/env_probe.json
```

Read `case_id`, `output_contract`, required output filenames, input `.pptx`/`.pdf` files, installed fonts, and LibreOffice availability.

### Step 1: Inspect Target Template (and Source Deck if Adapting)

```bash
python3 "$SKILL_DIR"/scripts/inspect_pptx_template.py \
  --pptx /input/<target_template.pptx> \
  --out /app/work/target_template_profile.json

# In Mode A or Mode C, also inspect the starting deck:
python3 "$SKILL_DIR"/scripts/inspect_pptx_template.py \
  --pptx /input/<source_deck.pptx> \
  --out /app/work/source_deck_profile.json
```

### Step 2: Execute Required Adaptation Mode

#### Mode A: Lossless Deck-to-Template Migration (`4:3 <-> 16:9`, 100% Slide Preservation)

```bash
python3 "$SKILL_DIR"/scripts/migrate_deck_to_template.py \
  --source-pptx /input/<source_deck.pptx> \
  --template /input/<target_template.pptx> \
  --out-pptx /app/output/adapted_deck.pptx \
  --out-report /app/output/migration_deviation_report.json \
  --out-evidence /app/output/slide_evidence_map.json \
  --asset-dir /app/work/migrated_assets
```
*(Optional: add `--font-name "Noto Sans CJK SC"` if a specific installed font is mandated. If post-migration slide polish is also needed, run Mode C on `/app/output/adapted_deck.pptx`.)*

#### Mode B: Build New Adapted Deck from Manuscript + Target Template

1. **Extract paper text, headings, captions, tables & cropped figures** (add `--crop-box "page:x0,y0,x1,y1:fig.png"` when cropping vector panels at >= 200 DPI):

```bash
python3 "$SKILL_DIR"/scripts/extract_paper_assets.py \
  --file /input/<source_paper.pdf> \
  --render-pages-dir /app/work/paper_pages \
  --extract-images-dir /app/work/paper_images \
  --out /app/work/paper_extracted.json
```

2. **Author `/app/work/deck_spec.json`** per [references/deck_spec_template.json](references/deck_spec_template.json) and [references/template_adaptation_rules.md](references/template_adaptation_rules.md):
   - Per slide: `section`, `layout_type` (`title`, `content`, `two_column`, `figure_focus`, `table_slide`, `comparison`, `summary_limitations`), optional `layout_index`, `title`, `claim`, `<= 5` `bullets` (or `left_bullets`/`right_bullets`), optional `figure`/`figures[]`, optional `table` (`headers`, `rows`, `highlight_row`), non-duplicative `speaker_notes`, and `source_refs[]`.

3. **Validate spec & build directly onto the target template**:

```bash
python3 "$SKILL_DIR"/scripts/validate_deck_spec.py \
  --spec /app/work/deck_spec.json \
  --paper-extracted /app/work/paper_extracted.json \
  --template-profile /app/work/target_template_profile.json \
  --out /app/work/spec_validation.json

python3 "$SKILL_DIR"/scripts/build_deck.py \
  --spec /app/work/deck_spec.json \
  --template /input/<target_template.pptx> \
  --out-pptx /app/output/adapted_deck.pptx \
  --out-evidence /app/output/slide_evidence_map.json
```

#### Mode C: Targeted In-Place Revision (Standalone or Post-Migration Polish)

Author `/app/work/edit_ops.json` (`update_title`, `update_bullets`, `replace_text`, `update_notes`, `replace_image`, `update_table_cell`, `add_citation_strip`, `delete_slide`, `reorder_slides`) and apply with SHA256 changelog:

```bash
python3 "$SKILL_DIR"/scripts/edit_pptx.py \
  --input-pptx /input/<starting_deck.pptx> \
  --ops /app/work/edit_ops.json \
  --out-pptx /app/output/adapted_deck.pptx \
  --out-changelog /app/output/change_log.json
```

### Step 3: Render PDF/PNG Previews & Run 14-Point Template Audit

```bash
python3 "$SKILL_DIR"/scripts/render_and_audit_pptx.py \
  --pptx /app/output/adapted_deck.pptx \
  --template /input/<target_template.pptx> \
  --out-pdf /app/output/adapted_deck.pdf \
  --out-png-dir /app/output/slides_png \
  --evidence-map /app/output/slide_evidence_map.json \
  --out-audit /app/output/pptx_audit.json
```

Inspect `/app/output/pptx_audit.json` **and** rendered `/app/output/slides_png/*.png`. Fix any `FAIL` (`shape_bounds_overflow`, `image_aspect_ratio_check`, `template_master_inheritance`, `wcag_color_contrast`) or visual overlap and re-run Step 3 before Step 4.

### Step 4: Assemble Contract-Safe `/app/output/result.json`

```bash
python3 "$SKILL_DIR"/scripts/build_result_json.py \
  --case-json /input/case.json \
  --status completed \
  --summary "<Concise truthful summary of template adaptation, slides preserved, and audit results>" \
  --editable-source /app/output/adapted_deck.pptx \
  --export-file /app/output/adapted_deck.pdf \
  --evidence-map-json /app/output/slide_evidence_map.json \
  --migration-report-json /app/output/migration_deviation_report.json \
  --audit-json /app/output/pptx_audit.json \
  --out /app/output/result.json
```
*(Omit `--export-file` if LibreOffice is absent, or pass `--changelog-json` when `edit_pptx.py` was run; match exact filenames requested by `/input/case.json` and never list a non-existent file.)*

## References
- [references/template_adaptation_rules.md](references/template_adaptation_rules.md) — 4:3 <-> 16:9 reflow geometry, master/layout mapping, font fallback, and contrast hierarchy.
- [references/adaptation_presets.json](references/adaptation_presets.json) — Machine-readable typography ladders, contrast thresholds, and batch-consistency tolerances.
- [references/deck_spec_template.json](references/deck_spec_template.json) — Canonical schema for Mode B `deck_spec.json`.
- [references/output_contract_guide.md](references/output_contract_guide.md) — Artifact provenance and `result.json` contract checklist.
- [references/troubleshooting.md](references/troubleshooting.md) — Fast fixes for CJK fonts, LibreOffice timeouts, placeholder ghost text, and aspect-ratio distortion.
