# Academic Presentation Template & Layout Adapter (`ppt-710fbc72`)

A self-contained, zero-binary, Harbor-compatible Agent Skill for adapting existing academic PowerPoint decks (`.pptx`) or scientific manuscripts into target institutional/conference `.pptx` templates with full Slide Master, Slide Layout, theme color (`a:clrScheme`), theme font (`a:fontScheme` + CJK fallback), and footer/slide-number inheritance.

## Key Capabilities & Guard Matrix

| Capability | Implementation | Automated Gate |
|---|---|---|
| **Lossless Deck → Template Migration (`4:3 <-> 16:9`)** | `scripts/migrate_deck_to_template.py` instantiates every source slide onto the target template's real Slide Master & Layouts, extracting raw images, preserving native editable tables and speaker notes, and logging per-slide `migration_deviation_report.json`. | 100% slide, image, table & notes count parity; `template_master_inheritance` PASS |
| **Native Theme Color & Font Inheritance** | `scripts/inspect_pptx_template.py`, `scripts/migrate_deck_to_template.py`, and `scripts/build_deck.py` parse XML `a:clrScheme` (12 colors) and `a:fontScheme` (major/minor Latin & EA) directly from `slide_masters[0]`. | Theme `dk1/lt1/dk2/lt2/accent1/accent2` verified against target template |
| **WCAG Automatic Contrast Guard** | Header bars and native table headers dynamically pick `#FFFFFF` or `#0F172A` via WCAG 2.1 relative luminance so light/pastel or dark institutional templates always remain legible. | `wcag_color_contrast` audit (≥ 4.5:1 body, ≥ 3.0:1 large/bold) |
| **Footer & Slide-Number Avoidance** | Automatically measures `FOOTER`, `SLIDE_NUMBER`, and `DATE` placeholder `top_in` coordinates and constrains body boxes and bottom citation strips strictly above the footer band. | `shape_bounds_overflow` + `shape_overlap_check` |
| **Batch Visual Consistency** | Uniform title positioning, body font family ceiling (≤ 2 families), and removal of unused empty body placeholders (zero `"Click to add text"` ghost boxes). | `batch_consistency_check` + `editable_text_present` |
| **Manuscript + Template Build & In-Place Edit** | `scripts/extract_paper_assets.py` (PyMuPDF text/captions/`find_tables`/200 DPI `--crop-box`), `scripts/validate_deck_spec.py`, `scripts/build_deck.py --template`, and `scripts/edit_pptx.py`. | Non-blocking spec validator + SHA256 `change_log.json` |
| **LibreOffice Rendering + 14-Point Audit** | `scripts/render_and_audit_pptx.py` exports PDF (`soffice --headless`) and per-slide PNG previews (`pymupdf`/`pdftoppm`), gracefully marking render checks `SKIPPED` when LibreOffice is absent while still completing all structural audits. | 14-check `pptx_audit.json` + SHA256-verified `result.json` |

---

## Script & Resource Inventory

| Path | Role | External Dependencies | When Used |
|---|---|---|---|
| `SKILL.md` | Agent entrypoint, Mode A/B/C decision table, exact CLI playbook | None | Always loaded first |
| `SUBMISSION.md` | Competition submission overview (好任务 / 好作品 / 好效果) | None | Evaluation metadata |
| `scripts/env_and_input_probe.py` | Runtime dependency, LibreOffice, font & input inventory probe | Stdlib (`python-pptx`/`fitz`/`PIL` probed dynamically) | Step 1 (all modes) |
| `scripts/inspect_pptx_template.py` | Extracts Slide Master, Layouts, placeholders, `a:clrScheme`, `a:fontScheme`, `footer_top_in` | `python-pptx >= 0.6.23` | Step 2 (all modes) |
| `scripts/migrate_deck_to_template.py` | Lossless Mode A Deck → Template migrator (`4:3 <-> 16:9`, images, tables, notes, report) | `python-pptx`, `Pillow` | Step 3A (Mode A) |
| `scripts/extract_paper_assets.py` | Extracts PDF/MD/TXT/CSV/JSON text, headings, captions, native tables, images & cropped panels | `PyMuPDF` (`pymupdf`/`fitz`) for PDF | Step 3B (Mode B) |
| `scripts/validate_deck_spec.py` | Schema, density, figure-path, EN/ZH caption-ID, numeric fidelity, overclaim & notes-duplication validator | Stdlib only | Step 3B (Mode B) |
| `scripts/build_deck.py` | Builds editable `.pptx` natively onto `--template` (reusing native placeholders, metric-compatible font mapping, 10-row highlight-preserving tables) + `slide_evidence_map.json` | `python-pptx`, `Pillow` | Step 3B (Mode B) |
| `scripts/edit_pptx.py` | Targeted in-place `.pptx` editor (`update_title`, `update_bullets`, `replace_text`, `update_notes`, `replace_image`, `add_image`, `update_table_cell`, `add_citation_strip`, `insert_slide`, `delete_slide`, `reorder_slides`) | `python-pptx`, `Pillow` | Step 3C (Mode C / polish) |
| `scripts/render_and_audit_pptx.py` | LibreOffice PDF + per-slide PNG renderer + 14-point template/layout/WCAG/consistency auditor | `python-pptx`, `Pillow`, `numpy`; optional `soffice`, `PyMuPDF`/`pdftoppm` | Step 4 (all modes) |
| `scripts/build_result_json.py` | Disk SHA256 artifact verifier & contract-safe `result.json` builder | Stdlib only | Step 5 (all modes) |
| `references/adaptation_presets.json` | Typography ladders (`16:9` & `4:3`), font pairings, WCAG & consistency thresholds | JSON | Referenced by scripts & agent |
| `references/template_adaptation_rules.md` | Layout mapping, `4:3 <-> 16:9` reflow rules, font fallback & contrast specification | Markdown | Referenced during planning |
| `references/deck_spec_template.json` | Canonical JSON template for Mode B `deck_spec.json` | JSON | Referenced during Mode B |
| `references/output_contract_guide.md` | Contract fields, provenance rules & partial-status handling | Markdown | Referenced during Step 5 |
| `references/troubleshooting.md` | Rapid remediation playbook for fonts, LibreOffice, bounds & contrast issues | Markdown | Referenced on audit warnings |
| `examples/minimal_template_adapt_example/` | Synthetic UTF-8-only example inputs (`sample_paper.md`, `sample_deck_spec.json`, `sample_edit_ops.json`) | None (zero binaries) | Reference & smoke testing |
| `tests/run_self_test.py` | End-to-end automated test suite synthesizing real `.pptx`/`.png` in a temp dir | `python-pptx`, `Pillow`, `numpy` | Local & CI verification |

---

## Installation & Quick Verification

Required Python packages (Python 3.9+):

```bash
pip install python-pptx Pillow numpy pymupdf
```

*(Optional for PDF/PNG rendering: install LibreOffice so `soffice` is on `PATH`; `render_and_audit_pptx.py` automatically degrades cleanly to structural auditing if `soffice` is not installed.)*

Run the full self-test suite (dynamically synthesizes a 4:3 starting deck + 16:9 custom institutional template inside a temporary directory and tests Mode A, Mode B, Mode C, 14-point audit, `result.json`, and Harbor zero-binary package rules):

```bash
python tests/run_self_test.py
```

## Scope & Limitations
- **Charts & SmartArt**: Native PowerPoint charts and SmartArt XML groups inside a source deck are reported in `migration_deviation_report.json`; complex vector SmartArt diagrams should be exported or rebuilt as structured tables/high-DPI figures when migrating across mismatched master themes.
- **Font Rendering Fidelity**: Exact visual metrics depend on whether the template's `a:fontScheme` typeface is installed on the LibreOffice rendering host; when absent, the skill logs any deterministic fallback substitution explicitly in `migration_deviation_report.json` and `result.json`.
