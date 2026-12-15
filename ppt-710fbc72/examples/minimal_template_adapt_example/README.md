# Minimal Synthetic Template Adaptation Example

This directory contains **pure UTF-8 text synthetic files** (zero binaries) demonstrating inputs, CLI invocation, and **explicitly labeled illustrative example outputs** for the `academic-ppt-template-adapter` skill. All metrics, titles, and paths are synthetic and do **not** represent formal evaluation results.

## Files in This Example
- **Inputs (Synthetic)**:
  - `sample_paper.md` — Synthetic 4-section demonstration manuscript.
  - `sample_deck_spec.json` — Valid Mode B deck specification mapped to `sample_paper.md`.
  - `sample_edit_ops.json` — Valid Mode C targeted revision operations (`update_title`, `update_table_cell`, `update_notes`).
- **Illustrative Outputs (Labeled Synthetic Schema Examples)**:
  - `sample_output_result_example.json` — Example `result.json` output structure (`_example_notice` stamped).
  - `sample_migration_report_example.json` — Example per-slide `migration_deviation_report.json` emitted by Mode A (`_example_notice` stamped).

## Minimal Invocation Walkthrough (Mode B + Mode C)

```bash
# 1. Extract text, headings, and captions from the synthetic manuscript
python ../../scripts/extract_paper_assets.py \
  --file sample_paper.md \
  --out /tmp/demo_work/paper_extracted.json

# 2. Validate deck specification (exits 0 on warnings, 1 only on fatal errors)
python ../../scripts/validate_deck_spec.py \
  --spec sample_deck_spec.json \
  --paper-extracted /tmp/demo_work/paper_extracted.json \
  --out /tmp/demo_work/spec_validation.json

# 3. Build editable PPTX (pass --template <target.pptx> when an institutional template is supplied)
python ../../scripts/build_deck.py \
  --spec sample_deck_spec.json \
  --out-pptx /tmp/demo_work/demo_deck.pptx \
  --out-evidence /tmp/demo_work/slide_evidence_map.json

# 4. Apply targeted in-place revision (Mode C)
python ../../scripts/edit_pptx.py \
  --input-pptx /tmp/demo_work/demo_deck.pptx \
  --ops sample_edit_ops.json \
  --out-pptx /tmp/demo_work/demo_deck_v2.pptx \
  --out-changelog /tmp/demo_work/change_log.json

# 5. Render PDF/PNG (if LibreOffice is available) and run 14-point audit
python ../../scripts/render_and_audit_pptx.py \
  --pptx /tmp/demo_work/demo_deck_v2.pptx \
  --evidence-map /tmp/demo_work/slide_evidence_map.json \
  --out-audit /tmp/demo_work/pptx_audit.json
```

To run the full automated verification suite that dynamically synthesizes a real 4:3 starting `.pptx` deck, a 16:9 custom institutional `.pptx` template, and sample PNG plots inside a temporary directory, execute:

```bash
python ../../tests/run_self_test.py
```
