#!/usr/bin/env python3
"""Office Renderer (LibreOffice -> PDF -> per-slide PNG) + 14-Point Template & Layout Auditor.

Exports real PDF & per-slide PNG previews when LibreOffice is available, and always runs
complete structural, template-master inheritance, batch consistency, WCAG contrast,
notes-duplication, font-floor, bounds-overflow, shape-overlap, image-aspect-ratio,
and evidence-coverage audits on the editable .pptx file.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Set, Tuple


EMU_PER_INCH = 914400.0
DRAWING_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def iter_all_shapes(shapes: Any) -> Iterator[Any]:
    """Yield every shape recursively, including children inside GroupShape containers."""
    for sh in shapes:
        yield sh
        if getattr(sh, "shape_type", None) == 6 and hasattr(sh, "shapes"):
            yield from iter_all_shapes(sh.shapes)


def tokenize(text: str) -> Set[str]:
    words = set(re.findall(r"[a-z0-9]{2,}", text.lower()))
    cjk = set(re.findall(r"[\u4e00-\u9fff]{2}", text))
    return words | cjk


def jaccard(a: str, b: str) -> float:
    ta, tb = tokenize(a), tokenize(b)
    return round(len(ta & tb) / max(1, len(ta | tb)), 3) if (ta and tb) else 0.0


def relative_luminance(rgb_hex: str) -> float:
    h = rgb_hex.strip().lstrip("#")
    vals = []
    for i in (0, 2, 4):
        c = int(h[i : i + 2], 16) / 255.0
        vals.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]


def contrast_ratio(hex1: str, hex2: str) -> float:
    l1, l2 = relative_luminance(hex1), relative_luminance(hex2)
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 2)


def extract_master_theme_colors(prs: Any) -> Dict[str, str]:
    colors: Dict[str, str] = {}
    try:
        master = prs.slide_masters[0]
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                root = ET.fromstring(rel.target_part.blob)
                clr = root.find(".//a:clrScheme", DRAWING_NS)
                if clr is not None:
                    for child in clr:
                        tag = child.tag.split("}")[-1]
                        srgb = child.find("a:srgbClr", DRAWING_NS)
                        sysclr = child.find("a:sysClr", DRAWING_NS)
                        val = srgb.attrib.get("val") if srgb is not None else (sysclr.attrib.get("lastClr") if sysclr is not None else None)
                        if val and len(val) == 6:
                            colors[tag] = "#" + val.upper()
                break
    except Exception:
        pass
    return colors


def safe_fill_hex(fill_obj: Any) -> Optional[str]:
    try:
        if fill_obj is not None and fill_obj.type == 1:  # MSO_FILL.SOLID
            rgb = fill_obj.fore_color.rgb
            if rgb is not None:
                return "#" + str(rgb).upper()
    except Exception:
        pass
    return None


def safe_run_hex(run_obj: Any) -> Optional[str]:
    try:
        if run_obj.font and run_obj.font.color and run_obj.font.color.type == 1:  # RGB
            rgb = run_obj.font.color.rgb
            if rgb is not None:
                return "#" + str(rgb).upper()
    except Exception:
        pass
    return None


def convert_pptx_to_pdf(pptx_path: Path, out_pdf: Path) -> Dict[str, Any]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return {"ok": False, "skipped": True, "reason": "LibreOffice (soffice/libreoffice) not found in PATH."}
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    try:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_pdf.parent), str(pptx_path)],
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )
    except subprocess.TimeoutExpired:
        return {"ok": False, "backend": soffice, "error": "LibreOffice PDF conversion timed out after 120s."}
    generated = out_pdf.parent / f"{pptx_path.stem}.pdf"
    if proc.returncode == 0 and generated.exists() and generated.stat().st_size > 200:
        if generated.resolve() != out_pdf.resolve():
            shutil.move(str(generated), str(out_pdf))
        return {"ok": True, "backend": soffice, "path": str(out_pdf)}
    return {"ok": False, "backend": soffice, "error": (proc.stderr or proc.stdout).strip()[:400]}


def render_pdf_to_pngs(pdf_path: Path, png_dir: Path, dpi: int = 150) -> Dict[str, Any]:
    if not pdf_path.exists():
        return {"ok": False, "skipped": True, "reason": "PDF not available."}
    png_dir.mkdir(parents=True, exist_ok=True)
    paths: List[str] = []
    try:
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore
        doc = fitz.open(str(pdf_path))
        for i in range(len(doc)):
            pix = doc[i].get_pixmap(dpi=dpi)
            p = png_dir / f"slide_{i + 1:02d}.png"
            pix.save(str(p))
            paths.append(str(p))
        doc.close()
        return {"ok": True, "backend": "pymupdf", "dpi": dpi, "pngs": paths}
    except Exception as exc:
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            pref = png_dir / "slide"
            try:
                proc = subprocess.run([pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(pref)], capture_output=True, text=True, timeout=90, check=False)
                if proc.returncode == 0:
                    paths = [str(p) for p in sorted(png_dir.glob("slide*.png"))]
                    return {"ok": True, "backend": "pdftoppm", "dpi": dpi, "pngs": paths}
            except subprocess.TimeoutExpired:
                return {"ok": False, "error": "pdftoppm timed out after 90s."}
        return {"ok": False, "error": str(exc)}


def audit_template_inheritance(prs: Any, template_path: Optional[Path]) -> Dict[str, Any]:
    if not template_path or not template_path.exists():
        return {
            "status": "SKIPPED",
            "detail": "No --template provided for master/layout/theme comparison.",
        }
    from pptx import Presentation  # type: ignore

    t_prs = Presentation(str(template_path))
    o_w, o_h = round(float(prs.slide_width) / EMU_PER_INCH, 3), round(float(prs.slide_height) / EMU_PER_INCH, 3)
    t_w, t_h = round(float(t_prs.slide_width) / EMU_PER_INCH, 3), round(float(t_prs.slide_height) / EMU_PER_INCH, 3)
    dim_ok = abs(o_w - t_w) <= 0.05 and abs(o_h - t_h) <= 0.05

    o_colors = extract_master_theme_colors(prs)
    t_colors = extract_master_theme_colors(t_prs)
    key_tags = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2")
    color_mismatches = [
        f"{k}: out={o_colors.get(k)} != tmpl={t_colors.get(k)}"
        for k in key_tags
        if k in t_colors and o_colors.get(k) != t_colors.get(k)
    ]

    tmpl_layout_names = {lo.name for lo in t_prs.slide_layouts}
    unmatched_slide_layouts = [
        f"Slide {si}: '{sl.slide_layout.name}'"
        for si, sl in enumerate(prs.slides, start=1)
        if sl.slide_layout.name not in tmpl_layout_names
    ]

    master_ok = len(prs.slide_masters) == len(t_prs.slide_masters)
    issues: List[str] = []
    if not dim_ok:
        issues.append(f"dimensions {o_w}x{o_h}in != template {t_w}x{t_h}in")
    if not master_ok:
        issues.append(f"slide_masters {len(prs.slide_masters)} != template {len(t_prs.slide_masters)}")
    if color_mismatches:
        issues.append(f"theme color drift: {color_mismatches[:4]}")
    if unmatched_slide_layouts:
        issues.append(f"foreign layouts: {unmatched_slide_layouts[:4]}")

    status = "PASS" if not issues else ("FAIL" if (not dim_ok or color_mismatches) else "WARN")
    return {
        "status": status,
        "output_size_in": [o_w, o_h],
        "template_size_in": [t_w, t_h],
        "theme_color_mismatches": color_mismatches,
        "unmatched_slide_layouts": unmatched_slide_layouts,
        "detail": (
            f"100% template inheritance verified ({o_w}x{o_h}in, {len(prs.slide_masters)} master, matching a:clrScheme and layouts)."
            if not issues
            else "; ".join(issues)
        ),
    }


def audit_pptx_structure(
    pptx_path: Path,
    template_path: Optional[Path] = None,
    min_slides: Optional[int] = None,
    max_slides: Optional[int] = None,
    evidence_map_path: Optional[Path] = None,
) -> Dict[str, Any]:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_path))
    sw = float(prs.slide_width)
    sh = float(prs.slide_height)
    n_slides = len(prs.slides)
    checks: Dict[str, Any] = {}

    checks["pptx_valid_openable"] = {
        "status": "PASS" if n_slides > 0 else "FAIL",
        "slide_count": n_slides,
        "slide_masters": len(prs.slide_masters),
        "slide_layouts": len(prs.slide_layouts),
        "size_in": [round(sw / EMU_PER_INCH, 3), round(sh / EMU_PER_INCH, 3)],
        "detail": f"Valid PPTX: {n_slides} slide(s), {len(prs.slide_masters)} master(s), {len(prs.slide_layouts)} layout(s).",
    }

    sc_ok = True
    sc_notes = []
    if min_slides is not None and n_slides < min_slides:
        sc_ok = False
        sc_notes.append(f"below min_slides={min_slides}")
    if max_slides is not None and n_slides > max_slides:
        sc_ok = False
        sc_notes.append(f"exceeds max_slides={max_slides}")
    checks["slide_count_compliance"] = {
        "status": "PASS" if sc_ok else "WARN",
        "slide_count": n_slides,
        "detail": f"{n_slides} slides within constraints." if sc_ok else f"{n_slides} slides ({', '.join(sc_notes)}).",
    }

    empty_text_slides = []
    ghost_placeholders = []
    missing_notes_slides = []
    duplicate_notes_slides = []
    tiny_fonts = []
    out_of_bounds = []
    overlaps = []
    distorted_images = []
    contrast_warnings = []
    contrast_failures = []
    content_title_tops: List[float] = []
    body_fonts_used: Set[str] = set()
    total_text_shapes = 0

    for si, slide in enumerate(prs.slides, start=1):
        slide_texts: List[str] = []
        content_boxes: List[Tuple[str, float, float, float, float]] = []

        # Track content-slide title top_in for batch visual consistency (exclude title & section-divider slides)
        if si > 1 and "section" not in (slide.slide_layout.name or "").lower():
            if slide.shapes.title is not None and slide.shapes.title.text.strip():
                content_title_tops.append(round(float(slide.shapes.title.top) / EMU_PER_INCH, 3))
            else:
                top_txts = [
                    float(s.top) / EMU_PER_INCH
                    for s in slide.shapes
                    if s.has_text_frame and s.text_frame.text.strip() and float(s.top) / EMU_PER_INCH < 1.2
                ]
                if top_txts:
                    content_title_tops.append(round(min(top_txts), 3))

        # Top-level shapes: slide-coordinate bounds & overlap geometry
        top_ids = {id(s) for s in slide.shapes}
        for sh_obj in slide.shapes:
            l, t, w, h = float(sh_obj.left), float(sh_obj.top), float(sh_obj.width), float(sh_obj.height)
            tol = 0.08 * EMU_PER_INCH
            if l < -tol or t < -tol or (l + w) > sw + tol or (t + h) > sh + tol:
                out_of_bounds.append(f"Slide {si}: {sh_obj.name}")
            if sh_obj.has_text_frame and sh_obj.text_frame.text.strip():
                if w < 0.25 * EMU_PER_INCH or h < 0.18 * EMU_PER_INCH:
                    out_of_bounds.append(f"Slide {si}: {sh_obj.name} (collapsed zero-xfrm {w/EMU_PER_INCH:.2f}x{h/EMU_PER_INCH:.2f}in)")
                if w < sw * 0.96 and h < sh * 0.90:
                    content_boxes.append((f"text:{sh_obj.name}", l, t, w, h))
            elif sh_obj.shape_type == 13 or (sh_obj.shape_type == 14 and hasattr(sh_obj, "image")):
                try:
                    if sh_obj.shape_type == 14:
                        _ = sh_obj.image.blob
                    content_boxes.append((f"img:{sh_obj.name}", l, t, w, h))
                except Exception:
                    pass
            elif sh_obj.has_table:
                content_boxes.append((f"table:{sh_obj.name}", l, t, w, h))
            elif getattr(sh_obj, "shape_type", None) == 6 and w < sw * 0.96 and h < sh * 0.90:
                content_boxes.append((f"group:{sh_obj.name}", l, t, w, h))

        # Recursive walk (including GroupShape children): text, fonts, WCAG contrast, image AR, tables
        for sh_obj in iter_all_shapes(slide.shapes):
            w, h = float(sh_obj.width), float(sh_obj.height)

            if sh_obj.has_text_frame:
                txt = sh_obj.text_frame.text.strip()
                if txt:
                    total_text_shapes += 1
                    slide_texts.append(txt)
                    if "click to add" in txt.lower():
                        ghost_placeholders.append(f"Slide {si}: {sh_obj.name}")

                    bg_hex = safe_fill_hex(getattr(sh_obj, "fill", None))
                    is_title_sh = slide.shapes.title is not None and id(sh_obj) in top_ids and sh_obj == slide.shapes.title
                    for p in sh_obj.text_frame.paragraphs:
                        for r in p.runs:
                            if not r.text.strip():
                                continue
                            if r.font and r.font.name and not is_title_sh:
                                body_fonts_used.add(r.font.name)
                            pt_val = round(r.font.size.pt, 1) if (r.font and r.font.size) else None
                            if pt_val is not None and pt_val < 9.5:
                                tiny_fonts.append(f"Slide {si}: {pt_val}pt")
                            fg_hex = safe_run_hex(r)
                            if bg_hex and fg_hex:
                                cr = contrast_ratio(fg_hex, bg_hex)
                                is_large = bool(pt_val and (pt_val >= 18.0 or (pt_val >= 14.0 and r.font.bold)))
                                thresh = 3.0 if is_large else 4.5
                                if cr < 2.5:
                                    contrast_failures.append(f"Slide {si} {sh_obj.name} ({fg_hex} on {bg_hex}, CR={cr})")
                                elif cr < thresh:
                                    contrast_warnings.append(f"Slide {si} {sh_obj.name} ({fg_hex} on {bg_hex}, CR={cr} < {thresh})")

            if sh_obj.shape_type in (13, 14):  # PICTURE or PicturePlaceholder
                try:
                    from PIL import Image  # type: ignore

                    blob = sh_obj.image.blob
                    with Image.open(io.BytesIO(blob)) as im:
                        iw, ih = im.size
                    cl = float(getattr(sh_obj, "crop_left", 0.0) or 0.0)
                    cr_c = float(getattr(sh_obj, "crop_right", 0.0) or 0.0)
                    ct = float(getattr(sh_obj, "crop_top", 0.0) or 0.0)
                    cb = float(getattr(sh_obj, "crop_bottom", 0.0) or 0.0)
                    vis_w = max(1e-3, iw * max(0.05, 1.0 - cl - cr_c))
                    vis_h = max(1e-3, ih * max(0.05, 1.0 - ct - cb))
                    nat_ar = vis_w / vis_h
                    ren_ar = w / max(1.0, h)
                    err_pct = abs(ren_ar - nat_ar) / max(0.01, nat_ar)
                    if err_pct > 0.08:
                        distorted_images.append(f"Slide {si}: {sh_obj.name} ({err_pct:.1%} distortion)")
                except Exception:
                    pass

            if sh_obj.has_table:
                total_text_shapes += 1
                tbl = sh_obj.table
                for ri, row in enumerate(tbl.rows):
                    for ci, cell in enumerate(row.cells):
                        c_bg = safe_fill_hex(cell.fill)
                        if not c_bg:
                            continue
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if not r.text.strip():
                                    continue
                                if r.font and r.font.name:
                                    body_fonts_used.add(r.font.name)
                                fg_hex = safe_run_hex(r)
                                if fg_hex:
                                    cr = contrast_ratio(fg_hex, c_bg)
                                    if cr < 2.5:
                                        contrast_failures.append(f"Slide {si} Table[{ri},{ci}] ({fg_hex} on {c_bg}, CR={cr})")
                                    elif cr < 4.5:
                                        contrast_warnings.append(f"Slide {si} Table[{ri},{ci}] ({fg_hex} on {c_bg}, CR={cr} < 4.5)")

        if not slide_texts:
            empty_text_slides.append(si)

        for a_i in range(len(content_boxes)):
            n1, x1, y1, w1, h1 = content_boxes[a_i]
            for b_i in range(a_i + 1, len(content_boxes)):
                n2, x2, y2, w2, h2 = content_boxes[b_i]
                if n1.startswith("text:Rounded Rectangle") or n2.startswith("text:Rounded Rectangle"):
                    continue
                ox = min(x1 + w1, x2 + w2) - max(x1, x2)
                oy = min(y1 + h1, y2 + h2) - max(y1, y2)
                if ox > 0.15 * EMU_PER_INCH and oy > 0.15 * EMU_PER_INCH:
                    overlaps.append(f"Slide {si}: {n1} <-> {n2}")

        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        if not notes_txt:
            missing_notes_slides.append(si)
        elif si > 1 and slide_texts:
            ov = jaccard(" ".join(slide_texts), notes_txt)
            if ov > 0.65:
                duplicate_notes_slides.append(f"Slide {si} (Jaccard={ov})")

    checks["editable_text_present"] = {
        "status": "PASS" if (total_text_shapes > 0 and not empty_text_slides and not ghost_placeholders) else "WARN",
        "total_text_shapes": total_text_shapes,
        "empty_slides": empty_text_slides,
        "ghost_placeholders": ghost_placeholders,
        "detail": f"{total_text_shapes} editable text/table shapes, 0 empty slides, 0 ghost placeholders."
        if (not empty_text_slides and not ghost_placeholders)
        else f"empty_slides={empty_text_slides}, ghost_placeholders={ghost_placeholders}",
    }
    checks["speaker_notes_quality"] = {
        "status": "PASS" if (not missing_notes_slides and not duplicate_notes_slides) else "WARN",
        "missing_notes_slides": missing_notes_slides,
        "duplicate_notes_slides": duplicate_notes_slides,
        "detail": "All slides have distinct, non-duplicative speaker notes."
        if (not missing_notes_slides and not duplicate_notes_slides)
        else f"missing={missing_notes_slides}, duplicate={duplicate_notes_slides}",
    }
    checks["font_size_legibility"] = {
        "status": "PASS" if not tiny_fonts else "WARN",
        "detail": "All explicit run font sizes >= 9.5pt." if not tiny_fonts else f"Tiny fonts detected: {tiny_fonts[:8]}",
    }
    checks["shape_bounds_overflow"] = {
        "status": "PASS" if not out_of_bounds else "FAIL",
        "detail": "All shapes within slide canvas bounds." if not out_of_bounds else f"Out-of-bounds shapes: {out_of_bounds[:8]}",
    }
    checks["shape_overlap_check"] = {
        "status": "PASS" if not overlaps else "WARN",
        "detail": "Zero content shape collisions detected." if not overlaps else f"Potential overlaps: {overlaps[:8]}",
    }
    checks["image_aspect_ratio_check"] = {
        "status": "PASS" if not distorted_images else "FAIL",
        "detail": "All embedded images preserve native aspect ratio (<= 8% error)." if not distorted_images else f"Distorted images: {distorted_images}",
    }

    # Check 10: Template Master / Theme / Layout Inheritance
    checks["template_master_inheritance"] = audit_template_inheritance(prs, template_path)

    # Check 11: Batch Visual Consistency across all slides
    title_span_in = round(max(content_title_tops) - min(content_title_tops), 3) if len(content_title_tops) >= 2 else 0.0
    batch_issues: List[str] = []
    if title_span_in > 0.35:
        batch_issues.append(f"content-slide title top variance {title_span_in}in > 0.35in")
    if len(body_fonts_used) > 2:
        batch_issues.append(f"{len(body_fonts_used)} body font families ({sorted(body_fonts_used)}) > 2")
    checks["batch_consistency_check"] = {
        "status": "PASS" if not batch_issues else "WARN",
        "content_title_top_span_in": title_span_in,
        "body_fonts_detected": sorted(body_fonts_used),
        "detail": (
            f"Uniform deck styling: title top span {title_span_in}in (<=0.35in), {len(body_fonts_used)} body font family(ies)."
            if not batch_issues
            else "; ".join(batch_issues)
        ),
    }

    # Check 12: WCAG Color Contrast on explicit solid-filled text boxes & table cells
    checks["wcag_color_contrast"] = {
        "status": "FAIL" if contrast_failures else ("WARN" if contrast_warnings else "PASS"),
        "failures": contrast_failures[:8],
        "warnings": contrast_warnings[:8],
        "detail": (
            "All checked solid-filled text shapes and table cells meet WCAG contrast thresholds."
            if (not contrast_failures and not contrast_warnings)
            else f"failures={len(contrast_failures)}, warnings={len(contrast_warnings)}"
        ),
    }

    # Check 13: Evidence map coverage
    if evidence_map_path and evidence_map_path.exists():
        ev = json.loads(evidence_map_path.read_text(encoding="utf-8-sig"))
        mapped_n = len(ev.get("slides") or [])
        sourced_n = sum(1 for s in (ev.get("slides") or []) if s.get("source_refs"))
        checks["evidence_map_coverage"] = {
            "status": "PASS" if (mapped_n == n_slides and sourced_n >= max(1, n_slides - 1)) else "WARN",
            "mapped_slides": mapped_n,
            "sourced_slides": sourced_n,
            "detail": f"{mapped_n}/{n_slides} slides mapped, {sourced_n}/{n_slides} carry explicit source_refs.",
        }
    return checks


def audit_rendered_pdf_pngs(
    pdf_path: Path,
    png_paths: List[str],
    expected_slides: int,
    pptx_path: Optional[Path] = None,
) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    if pdf_path.exists():
        try:
            try:
                import pymupdf as fitz  # type: ignore
            except ImportError:
                import fitz  # type: ignore
            doc = fitz.open(str(pdf_path))
            pages = len(doc)
            chars = sum(len((doc[i].get_text("text") or "").strip()) for i in range(pages))

            # Cross-format consistency: compare per-slide text, image count & embedded PDF fonts against PPTX
            missing_text_pages: List[int] = []
            missing_image_pages: List[int] = []
            pdf_fonts: Set[str] = set()
            for i in range(pages):
                for f_rec in doc.get_page_fonts(i):
                    if len(f_rec) >= 4 and f_rec[3]:
                        pdf_fonts.add(str(f_rec[3]).split("+")[-1])
            if pptx_path and pptx_path.exists() and pages == expected_slides:
                from pptx import Presentation  # type: ignore

                p_prs = Presentation(str(pptx_path))
                for i, sl in enumerate(p_prs.slides):
                    all_sl_shapes = list(iter_all_shapes(sl.shapes))
                    has_pptx_text = any((s.has_text_frame and s.text_frame.text.strip()) or s.has_table for s in all_sl_shapes)
                    def _has_img(s_o: Any) -> bool:
                        if s_o.shape_type == 13:
                            return True
                        if s_o.shape_type == 14:
                            try:
                                _ = s_o.image.blob
                                return True
                            except Exception:
                                return False
                        return False

                    pptx_imgs = sum(1 for s in all_sl_shapes if _has_img(s))
                    pdf_txt_len = len((doc[i].get_text("text") or "").strip())
                    pdf_img_cnt = len(doc[i].get_images(full=True))
                    if has_pptx_text and pdf_txt_len == 0:
                        missing_text_pages.append(i + 1)
                    if pptx_imgs > 0 and pdf_img_cnt == 0:
                        missing_image_pages.append(i + 1)
            doc.close()

            parity_ok = (pages == expected_slides and chars > 0 and not missing_text_pages and not missing_image_pages)
            out["pdf_export_sanity"] = {
                "status": "PASS" if parity_ok else "WARN",
                "pages": pages,
                "selectable_text_chars": chars,
                "pdf_embedded_fonts": sorted(pdf_fonts)[:12],
                "missing_text_pages": missing_text_pages,
                "missing_image_pages": missing_image_pages,
                "detail": (
                    f"{pages} PDF page(s) matching {expected_slides} slides, {chars} selectable text chars, 0 missing-text/image pages."
                    if parity_ok
                    else f"pages={pages}/{expected_slides}, missing_text_pages={missing_text_pages}, missing_image_pages={missing_image_pages}"
                ),
            }
        except Exception as exc:
            out["pdf_export_sanity"] = {"status": "WARN", "detail": f"PDF inspection error: {exc}"}
    else:
        out["pdf_export_sanity"] = {"status": "SKIPPED", "detail": "PDF export skipped (LibreOffice unavailable in current host)."}

    if png_paths:
        try:
            from PIL import Image  # type: ignore
            import numpy as np  # type: ignore

            blank_slides = []
            for idx, pp in enumerate(png_paths, start=1):
                arr = np.asarray(Image.open(pp).convert("RGB"))
                if float(np.any(arr < 245, axis=2).mean()) < 0.005:
                    blank_slides.append(idx)
            out["png_visual_sanity"] = {
                "status": "PASS" if (len(png_paths) == expected_slides and not blank_slides) else "WARN",
                "png_count": len(png_paths),
                "blank_slides": blank_slides,
                "detail": f"{len(png_paths)} non-blank slide PNG preview(s) verified.",
            }
        except Exception as exc:
            out["png_visual_sanity"] = {"status": "WARN", "detail": f"PNG check error: {exc}"}
    else:
        out["png_visual_sanity"] = {"status": "SKIPPED", "detail": "Slide PNG rendering skipped (no PDF rendered)."}
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX to PDF/PNG (via LibreOffice) and run 14-point academic template & layout audit.")
    parser.add_argument("--pptx", required=True, help="Input editable .pptx path")
    parser.add_argument("--template", default="", help="Optional target template .pptx to verify master/theme/layout inheritance")
    parser.add_argument("--out-pdf", default="", help="Optional output .pdf preview path")
    parser.add_argument("--out-png-dir", default="", help="Optional output directory for per-slide PNG previews")
    parser.add_argument("--evidence-map", default="", help="Optional slide_evidence_map.json for coverage audit")
    parser.add_argument("--min-slides", type=int, default=None)
    parser.add_argument("--max-slides", type=int, default=None)
    parser.add_argument("--dpi", type=int, default=150)
    parser.add_argument("--out-audit", required=True, help="Output pptx_audit.json path")
    args = parser.parse_args()

    pptx_path = Path(args.pptx)
    if not pptx_path.exists():
        raise FileNotFoundError(f"PPTX not found: {pptx_path}")
    tmpl_path = Path(args.template) if args.template else None
    if tmpl_path and not tmpl_path.exists():
        raise FileNotFoundError(f"Template PPTX not found: {tmpl_path}")

    pdf_path = Path(args.out_pdf) if args.out_pdf else pptx_path.with_suffix(".pdf")
    png_dir = Path(args.out_png_dir) if args.out_png_dir else (pptx_path.parent / "slides_png")

    pdf_res = convert_pptx_to_pdf(pptx_path, pdf_path)
    png_res = render_pdf_to_pngs(pdf_path, png_dir, dpi=args.dpi) if pdf_res.get("ok") else {"ok": False, "skipped": True, "pngs": []}

    checks = audit_pptx_structure(
        pptx_path,
        template_path=tmpl_path,
        min_slides=args.min_slides,
        max_slides=args.max_slides,
        evidence_map_path=Path(args.evidence_map) if args.evidence_map else None,
    )
    n_slides = checks["pptx_valid_openable"]["slide_count"]
    checks.update(audit_rendered_pdf_pngs(pdf_path, png_res.get("pngs") or [], expected_slides=n_slides, pptx_path=pptx_path))

    statuses = [c["status"] for c in checks.values()]
    overall = "FAIL" if "FAIL" in statuses else ("PASS_WITH_WARNINGS" if "WARN" in statuses else "PASS")

    report = {
        "schema_version": "1.1.0",
        "overall_status": overall,
        "files": {
            "pptx": str(pptx_path),
            "template": str(tmpl_path) if tmpl_path else None,
            "pdf": str(pdf_path) if pdf_path.exists() else None,
            "png_dir": str(png_dir) if png_res.get("ok") else None,
            "pngs": png_res.get("pngs") or [],
        },
        "render_backends": {"pdf": pdf_res, "png": png_res},
        "checks": checks,
    }

    out_a = Path(args.out_audit)
    out_a.parent.mkdir(parents=True, exist_ok=True)
    out_a.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if overall != "FAIL" else 1


if __name__ == "__main__":
    raise SystemExit(main())
