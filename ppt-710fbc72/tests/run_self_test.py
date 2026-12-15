#!/usr/bin/env python3
"""Comprehensive end-to-end self-test suite for academic-ppt-template-adapter (ppt-710fbc72).

Dynamically synthesizes all binary test fixtures (.pptx templates, 4:3 source decks, PNG plots)
inside tempfile.TemporaryDirectory() so the skill package remains 100% UTF-8 text / zero-binary.
"""

from __future__ import annotations

import json
import re
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import List


SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
EXAMPLES_DIR = SKILL_ROOT / "examples" / "minimal_template_adapt_example"


def run_cmd(args: List[str], expect_ok: bool = True) -> subprocess.CompletedProcess:
    proc = subprocess.run(args, capture_output=True, text=True, check=False)
    if expect_ok and proc.returncode != 0:
        raise AssertionError(
            f"Command failed (rc={proc.returncode}): {' '.join(args)}\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )
    return proc


def test_package_integrity() -> None:
    required = [
        SKILL_ROOT / "SKILL.md",
        SKILL_ROOT / "SUBMISSION.md",
        SKILL_ROOT / "README.md",
        SKILL_ROOT / "GITHUB_URL.txt",
        SKILL_ROOT / "references" / "adaptation_presets.json",
        SKILL_ROOT / "references" / "template_adaptation_rules.md",
        SKILL_ROOT / "references" / "deck_spec_template.json",
        SKILL_ROOT / "references" / "output_contract_guide.md",
        SKILL_ROOT / "references" / "troubleshooting.md",
        EXAMPLES_DIR / "sample_output_result_example.json",
        EXAMPLES_DIR / "sample_migration_report_example.json",
    ]
    for p in required:
        assert p.exists(), f"Missing required package file: {p}"

    for ex_out in (EXAMPLES_DIR / "sample_output_result_example.json", EXAMPLES_DIR / "sample_migration_report_example.json"):
        ex_doc = json.loads(ex_out.read_text(encoding="utf-8"))
        assert "ILLUSTRATIVE SYNTHETIC EXAMPLE" in str(ex_doc.get("_example_notice", "")), f"Missing synthetic notice in {ex_out}"

    sub_txt = (SKILL_ROOT / "SUBMISSION.md").read_text(encoding="utf-8")
    for heading in ("好任务", "好作品", "好效果"):
        assert heading in sub_txt, f"SUBMISSION.md missing required section: {heading}"

    binary_exts = {".pptx", ".pdf", ".png", ".jpg", ".jpeg", ".gif", ".docx", ".xlsx", ".zip", ".pyc", ".whl"}
    files = [p for p in SKILL_ROOT.rglob("*") if p.is_file() and "__pycache__" not in p.parts]
    assert len(files) <= 50, f"Too many files in skill package: {len(files)} > 50"
    total_bytes = 0
    for f in files:
        assert not f.is_symlink(), f"Symlink disallowed: {f}"
        assert f.suffix.lower() not in binary_exts, f"Binary file disallowed in skill package: {f}"
        sz = f.stat().st_size
        assert sz <= 500 * 1024, f"File exceeds 500 KB: {f} ({sz} bytes)"
        total_bytes += sz
        text = f.read_text(encoding="utf-8")
        assert not re.search(r"ghp_[A-Za-z0-9_]{10,}", text), f"Potential token leak detected in {f}"
    assert total_bytes <= 2 * 1024 * 1024, f"Total package size exceeds 2 MB: {total_bytes}"
    print(f"[PASS] Package integrity: {len(files)} UTF-8 text files, {total_bytes / 1024:.1f} KB total, zero binaries.")


def test_cli_flag_parity() -> None:
    skill_md = (SKILL_ROOT / "SKILL.md").read_text(encoding="utf-8")
    blocks = re.findall(r"```bash\s*(.*?)```", skill_md, flags=re.S)
    checked = 0
    for blk in blocks:
        joined = re.sub(r"\\\s*\n", " ", blk)
        for line in joined.splitlines():
            m = re.search(r"scripts/([a-zA-Z0-9_]+\.py)\b(.*)", line)
            if not m:
                continue
            script_name, rest = m.group(1), m.group(2)
            flags = re.findall(r"(--[a-z0-9][a-z0-9-]*)", rest)
            help_out = run_cmd([sys.executable, str(SCRIPTS_DIR / script_name), "--help"]).stdout
            for fl in flags:
                assert fl in help_out, f"SKILL.md references unknown flag {fl} for {script_name}"
            checked += 1
    assert checked >= 7, f"Expected >=7 CLI commands checked in SKILL.md, got {checked}"
    print(f"[PASS] CLI flag parity: verified {checked} command invocations in SKILL.md against --help.")


def make_synthetic_png(path: Path, width: int, height: int, rgb: tuple) -> None:
    from PIL import Image, ImageDraw  # type: ignore

    im = Image.new("RGB", (width, height), color=(248, 250, 252))
    draw = ImageDraw.Draw(im)
    draw.rectangle([20, 20, width - 20, height - 20], outline=rgb, width=6)
    draw.line([40, height - 50, width - 40, 60], fill=rgb, width=5)
    im.save(str(path))


def make_custom_institutional_template(path: Path) -> None:
    """Create a 16:9 institutional template with custom green/gold a:clrScheme XML and 1 sample slide."""
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches  # type: ignore

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Customize a:clrScheme & a:fontScheme directly in the primary Slide Master's theme XML
    master = prs.slide_masters[0]
    ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ET.register_namespace("a", ns)
    for rel in master.part.rels.values():
        if "theme" in rel.reltype:
            root = ET.fromstring(rel.target_part.blob)
            clr = root.find(f".//{{{ns}}}clrScheme")
            custom_map = {
                "dk2": "1B4332",
                "accent1": "2D6A4F",
                "accent2": "D4A373",
                "accent3": "40916C",
            }
            if clr is not None:
                for tag, hexv in custom_map.items():
                    node = clr.find(f"{{{ns}}}{tag}")
                    if node is not None:
                        srgb = node.find(f"{{{ns}}}srgbClr")
                        if srgb is not None:
                            srgb.attrib["val"] = hexv
            fscheme = root.find(f".//{{{ns}}}fontScheme")
            if fscheme is not None:
                for blk_name in ("majorFont", "minorFont"):
                    blk = fscheme.find(f"{{{ns}}}{blk_name}")
                    if blk is not None:
                        lat = blk.find(f"{{{ns}}}latin")
                        if lat is not None:
                            lat.attrib["typeface"] = "Arial"
            rel.target_part._blob = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            break

    # Add 1 starter sample slide that build_deck / migrate_deck_to_template must cleanly clear
    sample = prs.slides.add_slide(prs.slide_layouts[0])
    if sample.shapes.title:
        sample.shapes.title.text = "SAMPLE TEMPLATE TITLE — REMOVE ME"
    prs.save(str(path))


def make_legacy_4x3_source_deck(path: Path, fig_png: Path) -> None:
    """Create a 5-slide 4:3 legacy starting deck containing bullets, image, native table & speaker notes."""
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore

    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(7.5)

    # Slide 1: Title
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "Thermal-Aware Scheduling for Portable Raman Nodes"
    s1.placeholders[1].text = "Legacy 4:3 Group Meeting Deck | Department of Instrumentation"
    s1.notes_slide.notes_text_frame.text = "[Transition] Welcome to our quarterly hardware review. [Oral Emphasis] Focus on passive thermal envelope."

    # Slide 2: Bullets with scientific ratios/dates + long title + Source citation (regression test!)
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Field Deployment Challenges Under Passive Cooling Across Multi-Hour Raman Trials"
    tf2 = s2.placeholders[1].text_frame
    tf2.text = "S/N ratio improved by 5.3 dB under adaptive windowing"
    for b in ("3/4 of field cohorts exceeded 70 C under fixed duty", "2025/04 chamber trial confirmed linear drift baseline"):
        tf2.add_paragraph().text = b
    tb_cit2 = s2.shapes.add_textbox(Inches(0.5), Inches(6.9), Inches(8.5), Inches(0.35))
    tb_cit2.text_frame.text = "Source: sample_paper.md Section 1 p.2 [experiment]"
    s2.notes_slide.notes_text_frame.text = "[Transition] Next, consider why conventional throttling fails outdoors. [Q&A Evidence] Measured in lab chamber test #4."

    # Slide 3: Image + Bullets
    s3 = prs.slides.add_slide(prs.slide_layouts[5])
    s3.shapes.title.text = "Continuous Thermal Trajectory Over 60 Minutes"
    tb3 = s3.shapes.add_textbox(Inches(0.5), Inches(1.4), Inches(4.0), Inches(4.5))
    tb3.text_frame.text = "Observer predicts temperature 12 s ahead\nDuty cycle adapts smoothly near 62 C"
    s3.shapes.add_picture(str(fig_png), Inches(4.8), Inches(1.8), width=Inches(4.6), height=Inches(2.3))
    s3.notes_slide.notes_text_frame.text = "[Transition] This plot illustrates the 60-minute thermal trajectory. [Oral Emphasis] Notice the absence of oscillatory cutoff spikes."

    # Slide 4: Native Table
    s4 = prs.slides.add_slide(prs.slide_layouts[5])
    s4.shapes.title.text = "Quantitative Comparison Across Control Policies"
    tbl = s4.shapes.add_table(4, 4, Inches(0.6), Inches(1.7), Inches(8.8), Inches(2.4)).table
    rows_data = [
        ["Policy", "Peak Temp (C)", "Throughput (%)", "SNR (dB)"],
        ["Fixed Duty", "74.2", "84.1", "26.4"],
        ["Reactive", "66.8", "91.2", "28.9"],
        ["ATAS", "62.8", "98.6", "31.7"],
    ]
    for ri, rvals in enumerate(rows_data):
        for ci, val in enumerate(rvals):
            cell = tbl.cell(ri, ci)
            cell.text = val
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(12)
    s4.notes_slide.notes_text_frame.text = "[Transition] Turning to summary numbers across thirty emulation runs. [Q&A Evidence] All runs used identical ambient 25 C baseline."

    # Slide 5: Combined Native Table + Embedded Figure on SAME slide (regression test!)
    s5 = prs.slides.add_slide(prs.slide_layouts[5])
    s5.shapes.title.text = "Combined Thermal Table and Trajectory Evidence"
    tbl5 = s5.shapes.add_table(3, 3, Inches(0.4), Inches(1.6), Inches(4.5), Inches(2.0)).table
    for ri, rvals in enumerate([["Metric", "Baseline", "ATAS"], ["Peak C", "74.2", "62.8"], ["SNR dB", "26.4", "31.7"]]):
        for ci, val in enumerate(rvals):
            tbl5.cell(ri, ci).text = val
    s5.shapes.add_picture(str(fig_png), Inches(5.2), Inches(1.8), width=Inches(4.2), height=Inches(2.1))
    s5.notes_slide.notes_text_frame.text = "[Transition] Finally, view quantitative table and curve together. [Oral Emphasis] Both figure and native table survive migration."

    prs.save(str(path))


def main() -> int:
    test_package_integrity()
    test_cli_flag_parity()

    with tempfile.TemporaryDirectory(prefix="ppt710_selftest_") as td:
        tmp = Path(td)
        fig1 = tmp / "fig_thermal.png"
        fig2 = tmp / "fig_snr.png"
        make_synthetic_png(fig1, 800, 400, (27, 67, 50))
        make_synthetic_png(fig2, 600, 450, (212, 163, 115))

        tmpl_pptx = tmp / "institutional_16x9_template.pptx"
        src_pptx = tmp / "legacy_4x3_deck.pptx"
        make_custom_institutional_template(tmpl_pptx)
        make_legacy_4x3_source_deck(src_pptx, fig1)

        case_json = tmp / "case.json"
        case_json.write_text(
            json.dumps({
                "case_id": "SELFTEST_PPT_710FBC72",
                "output_contract": {"required_fields": ["case_id", "status", "summary", "editable_source", "exports", "provenance_and_changes", "audit_summary"]},
            }),
            encoding="utf-8",
        )

        # Step 1: Probe
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "env_and_input_probe.py"),
            "--input-dir",
            str(tmp),
            "--work-dir",
            str(tmp / "work"),
            "--output-dir",
            str(tmp / "output"),
            "--out",
            str(tmp / "env_probe.json"),
        ])

        # Step 2: Inspect template + source deck
        run_cmd([sys.executable, str(SCRIPTS_DIR / "inspect_pptx_template.py"), "--pptx", str(tmpl_pptx), "--out", str(tmp / "tmpl_profile.json")])
        tmpl_prof = json.loads((tmp / "tmpl_profile.json").read_text(encoding="utf-8"))
        assert tmpl_prof["theme_colors"].get("dk2") == "#1B4332", f"Failed to read custom dk2 color: {tmpl_prof['theme_colors']}"
        assert tmpl_prof["theme_colors"].get("accent1") == "#2D6A4F"
        assert tmpl_prof["theme_fonts"].get("minor_latin") == "Arial"
        assert abs(tmpl_prof["slide_width_in"] - 13.333) < 0.05

        run_cmd([sys.executable, str(SCRIPTS_DIR / "inspect_pptx_template.py"), "--pptx", str(src_pptx), "--out", str(tmp / "src_profile.json")])
        src_prof = json.loads((tmp / "src_profile.json").read_text(encoding="utf-8"))
        assert src_prof["existing_slide_count"] == 5
        assert abs(src_prof["slide_width_in"] - 10.0) < 0.05

        # Negative test: auditing unadapted 4:3 source deck against 16:9 template MUST FAIL template_master_inheritance
        neg_proc = run_cmd(
            [
                sys.executable,
                str(SCRIPTS_DIR / "render_and_audit_pptx.py"),
                "--pptx",
                str(src_pptx),
                "--template",
                str(tmpl_pptx),
                "--out-audit",
                str(tmp / "neg_audit.json"),
            ],
            expect_ok=False,
        )
        assert neg_proc.returncode == 1, "Unadapted 4:3 deck against 16:9 template should fail audit"
        neg_audit = json.loads((tmp / "neg_audit.json").read_text(encoding="utf-8"))
        assert neg_audit["checks"]["template_master_inheritance"]["status"] == "FAIL"
        print("[PASS] Negative guard: unadapted 4:3 deck correctly failed template_master_inheritance.")

        # Mode A: Migrate 4:3 -> 16:9 Institutional Template
        out_mig_pptx = tmp / "mode_a_adapted.pptx"
        out_mig_rep = tmp / "migration_deviation_report.json"
        out_mig_ev = tmp / "mode_a_evidence_map.json"
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "migrate_deck_to_template.py"),
            "--source-pptx",
            str(src_pptx),
            "--template",
            str(tmpl_pptx),
            "--out-pptx",
            str(out_mig_pptx),
            "--out-report",
            str(out_mig_rep),
            "--out-evidence",
            str(out_mig_ev),
            "--asset-dir",
            str(tmp / "mig_assets"),
        ])
        mig_rep = json.loads(out_mig_rep.read_text(encoding="utf-8"))
        assert mig_rep["slides_total"] == 5, f"Expected 5 migrated slides, got {mig_rep['slides_total']}"
        assert mig_rep["images_preserved_total"] == 2, f"Expected 2 images preserved (incl. combined slide), got {mig_rep['images_preserved_total']}"
        assert mig_rep["tables_preserved_total"] == 2, f"Expected 2 tables preserved (incl. combined slide), got {mig_rep['tables_preserved_total']}"
        assert mig_rep["notes_preserved_total"] == 5
        assert mig_rep["aspect_ratio_changed"] is True

        # Regression check: verify scientific ratio/date bullets ("S/N ratio...", "3/4 of...", "2025/04...") survived intact!
        from pptx import Presentation as _Prs  # type: ignore

        mig_prs = _Prs(str(out_mig_pptx))
        s2_blob = "\n".join(sh.text_frame.text for sh in mig_prs.slides[1].shapes if sh.has_text_frame)
        for must_keep in ("S/N ratio improved", "3/4 of field cohorts", "2025/04 chamber trial"):
            assert must_keep in s2_blob, f"Scientific bullet unexpectedly dropped during migration: {must_keep!r}"
        s5_pics = sum(1 for sh in mig_prs.slides[4].shapes if sh.shape_type == 13)
        s5_tbls = sum(1 for sh in mig_prs.slides[4].shapes if sh.has_table)
        assert s5_pics == 1 and s5_tbls == 1, f"Combined slide lost media: pics={s5_pics}, tables={s5_tbls}"

        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "render_and_audit_pptx.py"),
            "--pptx",
            str(out_mig_pptx),
            "--template",
            str(tmpl_pptx),
            "--evidence-map",
            str(out_mig_ev),
            "--min-slides",
            "5",
            "--max-slides",
            "5",
            "--out-audit",
            str(tmp / "mode_a_audit.json"),
        ])
        audit_a = json.loads((tmp / "mode_a_audit.json").read_text(encoding="utf-8"))
        assert audit_a["overall_status"] == "PASS", f"Mode A audit did not PASS: {json.dumps(audit_a['checks'], indent=2)}"
        for ck in ("template_master_inheritance", "batch_consistency_check", "wcag_color_contrast", "image_aspect_ratio_check", "shape_bounds_overflow", "evidence_map_coverage"):
            assert audit_a["checks"][ck]["status"] == "PASS", f"Mode A check {ck} != PASS: {audit_a['checks'][ck]}"

        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "build_result_json.py"),
            "--case-json",
            str(case_json),
            "--status",
            "completed",
            "--summary",
            "Migrated 5-slide 4:3 legacy deck onto 16:9 institutional template with 100% content preservation.",
            "--editable-source",
            str(out_mig_pptx),
            "--evidence-map-json",
            str(out_mig_ev),
            "--migration-report-json",
            str(out_mig_rep),
            "--audit-json",
            str(tmp / "mode_a_audit.json"),
            "--out",
            str(tmp / "mode_a_result.json"),
        ])
        res_a = json.loads((tmp / "mode_a_result.json").read_text(encoding="utf-8"))
        assert res_a["status"] == "completed"
        assert res_a["provenance_and_changes"]["migration_summary"]["slides_total"] == 5
        assert res_a["output_contract_check"]["missing_keys"] == []
        print("[PASS] Mode A (4:3 -> 16:9 Deck-to-Template Migration + 14-point audit + result.json).")

        # Mode B: Manuscript + Template + Multi-Figure Layout -> New Deck
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "extract_paper_assets.py"),
            "--file",
            str(EXAMPLES_DIR / "sample_paper.md"),
            "--out",
            str(tmp / "paper_extracted.json"),
        ])
        spec_b = json.loads((EXAMPLES_DIR / "sample_deck_spec.json").read_text(encoding="utf-8"))
        spec_b["slides"].insert(
            2,
            {
                "section": "figures",
                "layout_type": "figure_focus",
                "title": "Dual-Panel Thermal and SNR Trajectories",
                "claim": "Predictive windowing flattens temperature peaks without sacrificing SNR",
                "figures": [
                    {"image_path": str(fig1), "caption": "Figure 1A: Thermal trajectory", "evidence_type": "synthetic_demo"},
                    {"image_path": str(fig2), "caption": "Figure 1B: SNR stability", "evidence_type": "synthetic_demo"},
                ],
                "bullets": ["Side-by-side panels preserve exact native aspect ratios"],
                "speaker_notes": {
                    "transition": "Before reviewing the summary table, inspect the continuous time-series traces.",
                    "emphasis": "Compare the smooth thermal plateau on the left against steady SNR on the right.",
                    "qa_backup": "Synthetic plots generated dynamically for verification.",
                },
                "source_refs": [{"file": "sample_paper.md", "section": "3. Experimental Results", "figure_or_table": "Figure 1", "evidence_type": "synthetic_demo"}],
            },
        )
        spec_b_path = tmp / "spec_b.json"
        spec_b_path.write_text(json.dumps(spec_b, ensure_ascii=False, indent=2), encoding="utf-8")

        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "validate_deck_spec.py"),
            "--spec",
            str(spec_b_path),
            "--paper-extracted",
            str(tmp / "paper_extracted.json"),
            "--template-profile",
            str(tmp / "tmpl_profile.json"),
            "--out",
            str(tmp / "spec_b_val.json"),
        ])
        out_b_pptx = tmp / "mode_b_deck.pptx"
        out_b_ev = tmp / "mode_b_evidence.json"
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "build_deck.py"),
            "--spec",
            str(spec_b_path),
            "--template",
            str(tmpl_pptx),
            "--out-pptx",
            str(out_b_pptx),
            "--out-evidence",
            str(out_b_ev),
        ])
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "render_and_audit_pptx.py"),
            "--pptx",
            str(out_b_pptx),
            "--template",
            str(tmpl_pptx),
            "--evidence-map",
            str(out_b_ev),
            "--out-audit",
            str(tmp / "mode_b_audit.json"),
        ])
        audit_b = json.loads((tmp / "mode_b_audit.json").read_text(encoding="utf-8"))
        assert audit_b["overall_status"] == "PASS", f"Mode B audit did not PASS: {json.dumps(audit_b['checks'], indent=2)}"
        ev_b = json.loads(out_b_ev.read_text(encoding="utf-8"))
        reused_slides = [s["slide_number"] for s in ev_b["slides"] if s.get("template_placeholder_reused")]
        assert len(reused_slides) >= 3, f"Expected native template placeholder reuse on Mode B title + two-column + summary slides, got: {reused_slides}"
        print(f"[PASS] Mode B (Manuscript + Institutional Template + Multi-Figure Build + native placeholder reuse on slides {reused_slides} + 14-point audit).")

        # Mode B Edge Tests: 11-row table highlight_row preservation + EN/ZH fidelity validator guards
        spec_edge = json.loads((EXAMPLES_DIR / "sample_deck_spec.json").read_text(encoding="utf-8"))
        spec_edge["slides"][2]["table"]["rows"] = [[f"Method-{i}", f"{60 + i}.0", f"{85 + i}.0", f"{25 + i}.0"] for i in range(11)]
        spec_edge["slides"][2]["table"]["highlight_row"] = 10  # Last row must survive condensation!
        spec_edge_p = tmp / "spec_edge.json"
        spec_edge_p.write_text(json.dumps(spec_edge, ensure_ascii=False, indent=2), encoding="utf-8")
        edge_pptx = tmp / "edge_table.pptx"
        edge_ev = tmp / "edge_table_ev.json"
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "build_deck.py"),
            "--spec",
            str(spec_edge_p),
            "--template",
            str(tmpl_pptx),
            "--out-pptx",
            str(edge_pptx),
            "--out-evidence",
            str(edge_ev),
        ])
        edge_prs = _Prs(str(edge_pptx))
        tbl_shapes = [sh for sh in edge_prs.slides[2].shapes if sh.has_table]
        assert tbl_shapes, "Expected native table on edge slide 3"
        tbl_cells = [tbl_shapes[0].table.cell(r, 0).text for r in range(len(tbl_shapes[0].table.rows))]
        assert "Method-10" in tbl_cells, f"highlight_row=10 ('Method-10') was dropped during table condensation: {tbl_cells}"
        assert len(tbl_shapes[0].table.rows) <= 11, f"Table exceeded 10 data rows + header: {len(tbl_shapes[0].table.rows)}"
        edge_ev_doc = json.loads(edge_ev.read_text(encoding="utf-8"))
        assert any("condensed" in str(u).lower() for u in edge_ev_doc.get("uncertainties", [])), f"Expected honest table condensation uncertainty note, got: {edge_ev_doc.get('uncertainties')}"

        # Validator guard checks (EN+ZH caption mismatch, overclaim, schematic-only results)
        spec_warn = json.loads((EXAMPLES_DIR / "sample_deck_spec.json").read_text(encoding="utf-8"))
        spec_warn["slides"][1]["left_bullets"].append("图9 proves conclusively that 99.9% accuracy is achieved")
        spec_warn["slides"][2]["table"] = None
        spec_warn["slides"][2]["source_refs"] = [{"file": "sample_paper.md", "section": "3. Results", "evidence_type": "schematic"}]
        spec_warn_p = tmp / "spec_warn.json"
        spec_warn_p.write_text(json.dumps(spec_warn, ensure_ascii=False, indent=2), encoding="utf-8")
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "validate_deck_spec.py"),
            "--spec",
            str(spec_warn_p),
            "--paper-extracted",
            str(tmp / "paper_extracted.json"),
            "--template-profile",
            str(tmp / "tmpl_profile.json"),
            "--out",
            str(tmp / "spec_warn_val.json"),
        ])
        warn_rep = json.loads((tmp / "spec_warn_val.json").read_text(encoding="utf-8"))
        assert warn_rep["metrics"]["unverified_fig_refs"], "Expected ZH caption mismatch warning for 图9"
        assert warn_rep["metrics"]["overclaim_hits"], "Expected overclaim warning"
        assert warn_rep["metrics"]["unverified_nums"], "Expected unverified numeric warning for 99.9%"
        assert warn_rep["metrics"]["schematic_only_results"], "Expected schematic-only results warning"
        print("[PASS] Edge Guards (11-row highlight_row preservation + EN/ZH caption/numeric/overclaim/schematic validator checks).")

        # Mode C: In-Place Targeted Revision on Mode B Deck
        # Adjust ops_json slide indices because we inserted slide 3 (so table is slide 4, limitations is slide 5)
        ops_c = json.loads((EXAMPLES_DIR / "sample_edit_ops.json").read_text(encoding="utf-8"))
        ops_c["operations"][1]["slide_number"] = 4
        ops_c["operations"][2]["slide_number"] = 5
        ops_c_path = tmp / "ops_c.json"
        ops_c_path.write_text(json.dumps(ops_c, ensure_ascii=False, indent=2), encoding="utf-8")
        out_c_pptx = tmp / "mode_c_edited.pptx"
        out_c_log = tmp / "mode_c_changelog.json"
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "edit_pptx.py"),
            "--input-pptx",
            str(out_b_pptx),
            "--ops",
            str(ops_c_path),
            "--out-pptx",
            str(out_c_pptx),
            "--out-changelog",
            str(out_c_log),
        ])
        clog = json.loads(out_c_log.read_text(encoding="utf-8"))
        assert clog["summary"]["applied"] == 3 and clog["summary"]["failed"] == 0
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "render_and_audit_pptx.py"),
            "--pptx",
            str(out_c_pptx),
            "--template",
            str(tmpl_pptx),
            "--evidence-map",
            str(out_b_ev),
            "--out-audit",
            str(tmp / "mode_c_audit.json"),
        ])
        audit_c = json.loads((tmp / "mode_c_audit.json").read_text(encoding="utf-8"))
        assert audit_c["overall_status"] == "PASS", f"Mode C audit did not PASS: {json.dumps(audit_c['checks'], indent=2)}"

        # Mode C 4:3 Guard: insert_slide + add_image with oversized coordinates on 4:3 deck must clamp inside canvas (0 OOB, 0 ghost)
        ops_43 = {
            "operations": [
                {
                    "op": "insert_slide",
                    "position": 2,
                    "title": "插入的中文总结页 (4:3 Clamp Test)",
                    "bullets": ["自适应排版确保 4:3 画布不越界", "清除未用占位符避免幽灵文本框"],
                    "speaker_notes": "[Transition] Briefly summarize the inserted slide before continuing.",
                },
                {
                    "op": "add_image",
                    "slide_number": 2,
                    "image_path": str(fig2),
                    "left_in": 9.0,
                    "top_in": 5.5,
                    "max_width_in": 6.0,
                    "max_height_in": 4.0,
                },
            ]
        }
        ops_43_p = tmp / "ops_43.json"
        ops_43_p.write_text(json.dumps(ops_43, ensure_ascii=False, indent=2), encoding="utf-8")
        out_43_pptx = tmp / "mode_c_43.pptx"
        out_43_log = tmp / "mode_c_43_log.json"
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "edit_pptx.py"),
            "--input-pptx",
            str(src_pptx),
            "--ops",
            str(ops_43_p),
            "--out-pptx",
            str(out_43_pptx),
            "--out-changelog",
            str(out_43_log),
        ])
        clog_43 = json.loads(out_43_log.read_text(encoding="utf-8"))
        assert clog_43["summary"]["applied"] == 2 and clog_43["summary"]["failed"] == 0
        run_cmd([
            sys.executable,
            str(SCRIPTS_DIR / "render_and_audit_pptx.py"),
            "--pptx",
            str(out_43_pptx),
            "--out-audit",
            str(tmp / "mode_c_43_audit.json"),
        ])
        audit_43 = json.loads((tmp / "mode_c_43_audit.json").read_text(encoding="utf-8"))
        assert audit_43["checks"]["shape_bounds_overflow"]["status"] == "PASS", f"4:3 clamp OOB: {audit_43['checks']['shape_bounds_overflow']}"
        assert audit_43["checks"]["editable_text_present"]["ghost_placeholders"] == [], "Ghost placeholder left by insert_slide"
        assert audit_43["checks"]["image_aspect_ratio_check"]["status"] == "PASS"
        print("[PASS] Mode C (In-Place Targeted Revision + 4:3 insert_slide/add_image clamp + SHA256 change_log + 14-point audit).")

    print("\nALL SELF-TESTS PASSED SUCCESSFULLY!")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
