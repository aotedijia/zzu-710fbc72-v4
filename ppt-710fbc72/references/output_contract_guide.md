# Output Contract & Harbor Verification Guide (Template Adaptation)

## Runtime Paths
- Skill installation: `/skills/weekly-skill` (`$SKILL_DIR`)
- Inputs: `/input/case.json`, `/input/task.md`, actual `.pptx` template, optional starting `.pptx` deck, and primary paper PDF/data files.
- Workspace: `/app/work`
- Final deliverables: `/app/output`

## Mandatory Deliverables
1. **Adapted Editable `.pptx`**: `/app/output/<adapted_deck>.pptx` built natively on the target template's Slide Master & Layouts, editable slide-by-slide, preserving all figures, tables, citations, and speaker notes.
2. **Real Rendered Previews**: Exported `.pdf` + per-slide `.png` previews (`/app/output/<adapted_deck>.pdf`, `/app/output/slides_png/slide_01.png`, ...) via `render_and_audit_pptx.py` + `pptx_audit.json`.
3. **Traceability & Adaptation Records**:
   - `migration_deviation_report.json` (when migrating an existing starting deck to a new template)
   - `slide_evidence_map.json` (per-slide source citations, layout mapping & inherited theme record)
   - `change_log.json` (when applying in-place edits)
4. **Structured `/app/output/result.json`**: Built via `build_result_json.py`, with exact `case_id`, all `output_contract` keys, verified SHA256 hashes, honest `status`, `sources`, `uncertainties`, and `audit_summary`.
