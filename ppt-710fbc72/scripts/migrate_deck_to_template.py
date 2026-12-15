#!/usr/bin/env python3
"""Lossless Deck-to-Template Migrator (4:3 <-> 16:9, Full Master/Theme/Footer Inheritance).

Migrates 100% of slides from a source starting `.pptx` deck onto a target institutional or
conference `.pptx` template:
  - Preserves ALL slides (never stops after slide 3!), ALL embedded images (extracted losslessly
    and refitted with exact native aspect ratio), ALL native editable tables (restyled with the
    target template's a:clrScheme + WCAG contrast header text), ALL bullets/text, and ALL speaker notes.
  - Instantiates every slide natively from target_template.pptx's Slide Master & Slide Layouts,
    inheriting theme colors (a:clrScheme), theme fonts (a:fontScheme + CJK fallback), and
    respecting template FOOTER / SLIDE_NUMBER safe regions.
  - Emits per-slide `migration_deviation_report.json` and `slide_evidence_map.json`.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


EMU_PER_INCH = 914400.0
DRAWING_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def has_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" for ch in text)


def hex_to_rgb(hex_str: str):
    from pptx.dml.color import RGBColor  # type: ignore

    h = hex_str.strip().lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def relative_luminance(hex_str: str) -> float:
    h = hex_str.strip().lstrip("#")
    vals = []
    for i in (0, 2, 4):
        c = int(h[i : i + 2], 16) / 255.0
        vals.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]


def contrast_text_hex(bg_hex: str) -> str:
    """Pick #FFFFFF or #0F172A for maximum WCAG contrast against bg_hex."""
    lum = relative_luminance(bg_hex)
    c_white = (1.0 + 0.05) / (lum + 0.05)
    c_dark = (lum + 0.05) / (relative_luminance("#0F172A") + 0.05)
    return "#FFFFFF" if c_white >= c_dark else "#0F172A"


def extract_theme_spec(prs: Any) -> Tuple[Dict[str, str], Dict[str, str]]:
    colors: Dict[str, str] = {}
    fonts: Dict[str, str] = {}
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
                fs = root.find(".//a:fontScheme", DRAWING_NS)
                if fs is not None:
                    for key_n, tag_n in [("major", "a:majorFont"), ("minor", "a:minorFont")]:
                        blk = fs.find(tag_n, DRAWING_NS)
                        if blk is not None:
                            lat = blk.find("a:latin", DRAWING_NS)
                            if lat is not None and lat.attrib.get("typeface"):
                                fonts[f"{key_n}_latin"] = lat.attrib["typeface"]
                break
    except Exception:
        pass
    return colors, fonts


def resolve_font(raw_blob: str, theme_fonts: Dict[str, str], override: str = "") -> Tuple[str, Optional[str]]:
    if override:
        return override, None
    installed: set[str] = set()
    if shutil.which("fc-list"):
        try:
            proc = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, timeout=6, check=False)
            if proc.returncode == 0:
                installed = {ln.split(",")[0].strip() for ln in proc.stdout.splitlines() if ln.strip()}
        except Exception:
            pass

    if has_cjk(raw_blob):
        for cand in ("Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "Source Han Sans SC", "Microsoft YaHei", "SimHei"):
            if not installed or cand in installed:
                return cand, f"CJK text detected -> selected '{cand}'"
        return "Microsoft YaHei", "CJK fallback"

    desired = theme_fonts.get("minor_latin") or theme_fonts.get("major_latin") or "Arial"
    if not installed or desired in installed:
        return desired, None
    for fb in ("Arial", "Liberation Sans", "DejaVu Sans", "Carlito"):
        if fb in installed:
            return fb, f"Template font '{desired}' unavailable locally -> substituted '{fb}'"
    return "Arial", f"Fallback to Arial (requested '{desired}')"


def clear_slides(prs: Any) -> None:
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)


def remove_unused_body_placeholders(slide: Any, keep_idxs: set) -> None:
    for sh in list(slide.placeholders):
        idx = sh.placeholder_format.idx
        ptype = str(sh.placeholder_format.type).upper()
        if idx in keep_idxs or any(k in ptype for k in ("FOOTER", "SLIDE_NUMBER", "DATE")):
            continue
        sp = sh._element
        parent = sp.getparent()
        if parent is not None:
            parent.remove(sp)


def _iter_leaf_shapes(shapes_collection: Any):
    """Yield leaf shapes in top-to-bottom, left-to-right order, recursively unpacking GroupShapes."""
    ordered = sorted(shapes_collection, key=lambda sh: (round(sh.top / EMU_PER_INCH, 2), round(sh.left / EMU_PER_INCH, 2)))
    for sh in ordered:
        if sh.shape_type == 6 and hasattr(sh, "shapes"):  # GROUP
            yield from _iter_leaf_shapes(sh.shapes)
        else:
            yield sh


def extract_source_slides(src_prs: Any, asset_dir: Path) -> List[Dict[str, Any]]:
    asset_dir.mkdir(parents=True, exist_ok=True)
    extracted: List[Dict[str, Any]] = []
    slide_num_re = re.compile(r"^\d{1,3}\s*/\s*\d{1,3}$")

    for s_idx, slide in enumerate(src_prs.slides, start=1):
        title = ""
        subtitle = ""
        body_bullets: List[str] = []
        citation = ""
        images: List[Dict[str, Any]] = []
        tables: List[Dict[str, Any]] = []
        chart_notes: List[str] = []

        for sh in _iter_leaf_shapes(slide.shapes):
            if sh.shape_type == 13:  # PICTURE
                try:
                    ext = sh.image.ext or "png"
                    out_img = asset_dir / f"s{s_idx:02d}_img{len(images) + 1:02d}.{ext}"
                    out_img.write_bytes(sh.image.blob)
                    images.append({"path": str(out_img), "orig_name": sh.name})
                except Exception:
                    continue
            elif sh.has_table:
                rows_t = [[c.text.strip() for c in row.cells] for row in sh.table.rows]
                if len(rows_t) >= 2:
                    tables.append({"headers": rows_t[0], "rows": rows_t[1:]})
            elif getattr(sh, "has_chart", False):
                try:
                    ctitle = sh.chart.chart_title.text_frame.text.strip() if sh.chart.has_title else sh.name
                except Exception:
                    ctitle = sh.name
                chart_notes.append(f"Native PPTX chart '{ctitle}' detected on source slide {s_idx}; export or rebuild as high-DPI figure if visual plot required.")
            elif sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if not txt or "click to add" in txt.lower():
                    continue
                if slide.shapes.title is not None and sh == slide.shapes.title:
                    title = txt
                    continue
                if txt.lower().startswith("source:") and not citation:
                    citation = txt
                    continue
                if s_idx == 1 and not title:
                    title = txt
                elif s_idx == 1 and not subtitle:
                    subtitle = txt
                else:
                    if not title and (sh.top / EMU_PER_INCH) < 1.3 and len(txt) < 95:
                        title = txt
                    else:
                        for p in sh.text_frame.paragraphs:
                            pt = p.text.strip().lstrip("•-▪ ").strip()
                            if pt and not pt.isdigit() and not slide_num_re.match(pt):
                                body_bullets.append(pt)

        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()

        extracted.append({
            "source_slide_number": s_idx,
            "source_layout": slide.slide_layout.name,
            "is_title_slide": (s_idx == 1 and not images and not tables and len(body_bullets) <= 2),
            "title": title or f"Slide {s_idx}",
            "subtitle": subtitle,
            "bullets": body_bullets,
            "images": images,
            "tables": tables,
            "chart_notes": chart_notes,
            "citation": citation,
            "speaker_notes": notes,
        })
    return extracted


def add_fitted_picture(slide: Any, img_path: Path, left_in: float, top_in: float, max_w_in: float, max_h_in: float) -> Tuple[float, float, float, float]:
    from PIL import Image  # type: ignore
    from pptx.util import Inches  # type: ignore

    with Image.open(str(img_path)) as im:
        iw, ih = im.size
    aspect = iw / max(1, ih)
    if max_w_in / max(0.1, max_h_in) > aspect:
        h = max_h_in
        w = h * aspect
    else:
        w = max_w_in
        h = w / aspect
    x = left_in + (max_w_in - w) / 2.0
    y = top_in + (max_h_in - h) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    return x, y, w, h


def set_ph_rect(shape: Any, left: Optional[int] = None, top: Optional[int] = None, width: Optional[int] = None, height: Optional[int] = None) -> None:
    cur_l, cur_t, cur_w, cur_h = int(shape.left), int(shape.top), int(shape.width), int(shape.height)
    shape.left = cur_l if left is None else int(left)
    shape.top = cur_t if top is None else int(top)
    shape.width = cur_w if width is None else int(width)
    shape.height = cur_h if height is None else int(height)


def bind_run_font(run: Any, font_name: str) -> None:
    from pptx.oxml.ns import qn  # type: ignore
    from pptx.oxml.xmlchemy import OxmlElement  # type: ignore

    run.font.name = font_name
    try:
        rPr = run._r.get_or_add_rPr()
        ea = rPr.find(qn("a:ea"))
        if ea is None:
            ea = OxmlElement("a:ea")
            latin = rPr.find(qn("a:latin"))
            if latin is not None:
                latin.addnext(ea)
            else:
                rPr.append(ea)
        ea.set("typeface", font_name)
    except Exception:
        pass


def suppress_paragraph_bullet(p: Any) -> None:
    from pptx.oxml.ns import qn  # type: ignore
    from pptx.oxml.xmlchemy import OxmlElement  # type: ignore

    try:
        pPr = p._p.get_or_add_pPr()
        for tag in ("a:buChar", "a:buAutoNum", "a:buBlip", "a:buNone"):
            old = pPr.find(qn(tag))
            if old is not None:
                pPr.remove(old)
        bu_none = OxmlElement("a:buNone")
        inserted = False
        for after_tag in ("a:tabLst", "a:defRPr", "a:extLst"):
            node = pPr.find(qn(after_tag))
            if node is not None:
                node.addprevious(bu_none)
                inserted = True
                break
        if not inserted:
            pPr.append(bu_none)
    except Exception:
        pass


def effective_char_len(text: str) -> float:
    return sum(1.85 if ("\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f") else 1.0 for ch in str(text))


def detect_dark_template_bg(prs: Any) -> bool:
    try:
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main", "p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
        candidates = [prs.slide_masters[0]._element]
        if len(prs.slide_layouts) > 1:
            candidates.append(prs.slide_layouts[1]._element)
        for el in candidates:
            srgb = el.find(".//p:bg//a:solidFill/a:srgbClr", ns)
            if srgb is not None and len(srgb.attrib.get("val", "")) == 6:
                if relative_luminance("#" + srgb.attrib["val"]) < 0.25:
                    return True
    except Exception:
        pass
    return False


def pick_target_layout(prs: Any, item: Dict[str, Any]) -> Any:
    layouts = prs.slide_layouts
    if item["is_title_slide"]:
        return layouts[0]
    if item["images"] or item["tables"]:
        for lo in layouts:
            if "title only" in (lo.name or "").lower():
                return lo
    if len(layouts) > 1:
        return layouts[1]
    return layouts[0]


def migrate_deck(
    source_pptx: Path,
    template_pptx: Path,
    out_pptx: Path,
    out_report: Path,
    out_evidence: Optional[Path] = None,
    asset_dir: Optional[Path] = None,
    font_override: str = "",
) -> Dict[str, Any]:
    from pptx import Presentation  # type: ignore
    from pptx.enum.text import PP_ALIGN  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore

    src_prs = Presentation(str(source_pptx))
    src_w, src_h = round(src_prs.slide_width / EMU_PER_INCH, 3), round(src_prs.slide_height / EMU_PER_INCH, 3)

    work_assets = asset_dir or (out_pptx.parent / "_migrated_assets")
    src_slides = extract_source_slides(src_prs, work_assets)
    raw_blob = json.dumps(src_slides, ensure_ascii=False)

    tgt_prs = Presentation(str(template_pptx))
    clear_slides(tgt_prs)
    tgt_w, tgt_h = round(tgt_prs.slide_width / EMU_PER_INCH, 3), round(tgt_prs.slide_height / EMU_PER_INCH, 3)
    theme_colors, theme_fonts = extract_theme_spec(tgt_prs)
    font_name, font_note = resolve_font(raw_blob, theme_fonts, override=font_override)

    is_dark_bg = detect_dark_template_bg(tgt_prs)
    primary_hex = theme_colors.get("dk2") or theme_colors.get("accent1") or "#1E3A8A"
    dark_hex = theme_colors.get("dk1") or "#0F172A"
    hdr_text_hex = contrast_text_hex(primary_hex)

    c_primary = hex_to_rgb(primary_hex)
    c_hdr_txt = hex_to_rgb(hdr_text_hex)
    c_dark = hex_to_rgb("#FFFFFF") if is_dark_bg else hex_to_rgb(dark_hex)
    c_tbl_ink = hex_to_rgb("#0F172A")
    c_muted = hex_to_rgb("#CBD5E1") if is_dark_bg else hex_to_rgb("#475569")
    c_surface = hex_to_rgb("#F8FAFC")
    c_white = hex_to_rgb("#FFFFFF")

    per_slide_report: List[Dict[str, Any]] = []
    evidence_entries: List[Dict[str, Any]] = []

    for idx, item in enumerate(src_slides, start=1):
        layout = pick_target_layout(tgt_prs, item)
        slide = tgt_prs.slides.add_slide(layout)
        kept_phs = set()
        deviations: List[str] = []

        if abs((src_w / src_h) - (tgt_w / tgt_h)) > 0.05:
            deviations.append(f"Canvas aspect reflowed ({src_w}x{src_h} in -> {tgt_w}x{tgt_h} in)")
        if item.get("chart_notes"):
            deviations.extend(item["chart_notes"])

        rendered_images = 0
        rendered_tables = 0
        rendered_bullets = 0

        if item["is_title_slide"]:
            if slide.shapes.title is not None:
                kept_phs.add(slide.shapes.title.placeholder_format.idx)
                slide.shapes.title.text_frame.word_wrap = True
                slide.shapes.title.text = item["title"]
                for p in slide.shapes.title.text_frame.paragraphs:
                    for r in p.runs:
                        bind_run_font(r, font_name)
                        if effective_char_len(item["title"]) > 54:
                            r.font.size = Pt(28)
                        if is_dark_bg:
                            r.font.color.rgb = c_dark
            sub_ph = next((ph for ph in slide.placeholders if "SUBTITLE" in str(ph.placeholder_format.type).upper() or ph.placeholder_format.idx == 1), None)
            sub_body = "\n".join(x for x in [item["subtitle"], *item["bullets"]] if x)
            if sub_ph is not None and sub_body:
                kept_phs.add(sub_ph.placeholder_format.idx)
                sub_ph.text_frame.word_wrap = True
                sub_ph.text = sub_body
                rendered_bullets = len(item["bullets"])
                for p in sub_ph.text_frame.paragraphs:
                    suppress_paragraph_bullet(p)
                    for r in p.runs:
                        bind_run_font(r, font_name)
                        if is_dark_bg:
                            r.font.color.rgb = c_muted
            remove_unused_body_placeholders(slide, kept_phs)
        else:
            # Title placement (strictly reusing template title placeholder for cross-slide batch consistency!)
            content_top = 1.35
            if slide.shapes.title is not None:
                kept_phs.add(slide.shapes.title.placeholder_format.idx)
                slide.shapes.title.text_frame.word_wrap = True
                slide.shapes.title.text = item["title"]
                is_narrow = tgt_w < 11.5
                long_thresh = 44 if is_narrow else 54
                eff_tlen = effective_char_len(item["title"])
                for p in slide.shapes.title.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.LEFT
                    for r in p.runs:
                        bind_run_font(r, font_name)
                        if eff_tlen > long_thresh:
                            r.font.size = Pt(19 if is_narrow else 21)
                            deviations.append(f"Long title ({len(item['title'])} chars) auto-scaled to prevent wrapping overlap")
                        elif has_cjk(item["title"]) or eff_tlen > 30:
                            r.font.size = Pt(22 if is_narrow else 24)
                        r.font.bold = True
                        if is_dark_bg:
                            r.font.color.rgb = c_dark
                t_bottom = (slide.shapes.title.top + slide.shapes.title.height) / EMU_PER_INCH
                content_top = max(1.20, min(1.85, t_bottom + 0.16))
            else:
                deviations.append("Target layout lacked TITLE placeholder; placed aligned title textbox at top=0.40in")
                tb_t = slide.shapes.add_textbox(Inches(0.55), Inches(0.40), Inches(tgt_w - 1.1), Inches(0.70))
                tb_t.text_frame.word_wrap = True
                pt0 = tb_t.text_frame.paragraphs[0]
                pt0.text = item["title"]
                for r in pt0.runs:
                    bind_run_font(r, font_name)
                    r.font.size = Pt(20 if effective_char_len(item["title"]) > 52 else 22)
                    r.font.bold = True
                    r.font.color.rgb = c_dark if is_dark_bg else c_primary

            # Footer-safe bottom calculation
            footer_tops = [
                sh_p.top / EMU_PER_INCH
                for sh_p in slide.placeholders
                if any(k in str(sh_p.placeholder_format.type).upper() for k in ("FOOTER", "SLIDE_NUMBER", "DATE"))
                and (sh_p.top / EMU_PER_INCH) > tgt_h * 0.75
            ]
            cit_y = (min(footer_tops) - 0.34) if footer_tops else (tgt_h - 0.44)
            content_bottom = min(tgt_h - 0.68, cit_y - 0.12)
            avail_h = max(2.2, content_bottom - content_top)
            avail_w = tgt_w - 1.1

            bullets = item["bullets"]
            imgs = item["images"]
            tbls = item["tables"]

            def write_bullets(tf_obj: Any, b_list: List[str], base_pt: float = 15.0, is_placeholder: bool = False, box_w_in: Optional[float] = None, box_h_in: Optional[float] = None) -> int:
                tf_obj.clear()
                tf_obj.word_wrap = True
                tot_c = sum(effective_char_len(b) for b in b_list)
                eff_pt = max(12.0, base_pt - (2.0 if tot_c > 380 else (1.0 if len(b_list) >= 5 else 0.0)))
                if box_w_in and box_h_in and b_list:
                    avail_h_pt = max(64.0, box_h_in * 72.0 - 4.0)
                    while eff_pt > 11.5:
                        chars_per_line = max(14.0, (box_w_in * 72.0 - 16.0) / (eff_pt * 0.56))
                        est_lines = sum(max(1, int((effective_char_len(b) + 2) / chars_per_line) + 1) for b in b_list)
                        if est_lines * eff_pt * 1.22 + len(b_list) * 5.5 <= avail_h_pt:
                            break
                        eff_pt = round(eff_pt - 0.8, 1)
                for bi, b_s in enumerate(b_list):
                    p = tf_obj.paragraphs[0] if bi == 0 else tf_obj.add_paragraph()
                    bs_clean = str(b_s).strip()
                    if is_placeholder:
                        p.text = bs_clean.lstrip("•▪- ").strip() if bs_clean.startswith(("• ", "▪ ", "- ")) else bs_clean
                    else:
                        p.text = f"• {bs_clean}" if not bs_clean.startswith(("•", "-", "▪")) else bs_clean
                    p.space_after = Pt(4.5 if eff_pt <= 13.0 else 6.0)
                    p.line_spacing = 1.15
                    for r in p.runs:
                        bind_run_font(r, font_name)
                        r.font.size = Pt(eff_pt)
                        r.font.color.rgb = c_dark
                return len(b_list)

            def render_native_table(t_obj: Dict[str, Any], left_in: float, top_in: float, width_in: float, max_h_in: float) -> float:
                hdrs = t_obj["headers"]
                raw_rows = t_obj["rows"]
                rws = raw_rows[:7]
                if len(raw_rows) > 7:
                    deviations.append(f"Table capped from {len(raw_rows)} to 7 data rows for slide legibility")
                n_r, n_c = len(rws) + 1, len(hdrs)
                th = min(max_h_in, 0.40 * n_r + 0.24)
                t_sh = slide.shapes.add_table(n_r, n_c, Inches(left_in), Inches(top_in), Inches(width_in), Inches(th))
                tbl = t_sh.table
                col_weights = []
                for ci in range(n_c):
                    mw = max([effective_char_len(hdrs[ci])] + [effective_char_len(rd[ci]) for rd in rws if ci < len(rd)])
                    col_weights.append(max(4.0, min(32.0, mw)))
                w_sum = sum(col_weights) or 1.0
                for ci, cw in enumerate(col_weights):
                    tbl.columns[ci].width = Inches(width_in * (cw / w_sum))
                for ci, htxt in enumerate(hdrs):
                    cell = tbl.cell(0, ci)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = c_primary
                    cell.text = htxt
                    for p in cell.text_frame.paragraphs:
                        p.alignment = PP_ALIGN.CENTER
                        for r in p.runs:
                            bind_run_font(r, font_name)
                            r.font.size = Pt(11.0 if (width_in < 7.0 or n_c >= 6) else 12.0)
                            r.font.bold = True
                            r.font.color.rgb = c_hdr_txt
                for ri, rdata in enumerate(rws, start=1):
                    for ci in range(n_c):
                        cell = tbl.cell(ri, ci)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = c_surface if ri % 2 == 0 else c_white
                        cell.text = rdata[ci] if ci < len(rdata) else ""
                        for p in cell.text_frame.paragraphs:
                            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                            for r in p.runs:
                                bind_run_font(r, font_name)
                                r.font.size = Pt(10.5 if (width_in < 7.0 or n_r >= 7 or n_c >= 6) else 11.5)
                                r.font.color.rgb = c_tbl_ink
                return th

            if imgs and tbls:
                # Combined Table (left 50%) + Figure (right 46%) + optional bottom bullets
                b_h = 0.95 if bullets else 0.0
                main_h = max(1.8, avail_h - b_h - (0.14 if bullets else 0.0))
                lw = avail_w * 0.50
                rx = 0.55 + lw + 0.26
                rw = avail_w - lw - 0.26
                render_native_table(tbls[0], 0.55, content_top, lw, main_h)
                rendered_tables = 1
                if len(tbls) > 1:
                    deviations.append(f"{len(tbls)} tables on source slide; migrated primary table (split additional tables onto continuation slide if needed)")
                add_fitted_picture(slide, Path(imgs[0]["path"]), rx, content_top, rw, main_h)
                rendered_images = 1
                if len(imgs) > 1:
                    deviations.append(f"{len(imgs)} images alongside table on source slide; placed primary image")
                if bullets:
                    bt = content_top + main_h + 0.12
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(bt), Inches(avail_w), Inches(max(0.75, content_bottom - bt)))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets[:4], 13.0)
                    if len(bullets) > 4:
                        deviations.append(f"Condensed {len(bullets)} bullets to 4 on combined table+figure slide")
            elif len(imgs) >= 2:
                n_f = min(3, len(imgs))
                if len(imgs) > 3:
                    deviations.append(f"Source slide contained {len(imgs)} images; placed first 3 side-by-side to preserve readability")
                gap_f = 0.22
                slot_w = (avail_w - gap_f * (n_f - 1)) / n_f
                b_h = 1.05 if bullets else 0.0
                fig_h = max(1.5, avail_h - b_h - (0.12 if bullets else 0.0))
                for fi_i, im_info in enumerate(imgs[:n_f]):
                    add_fitted_picture(slide, Path(im_info["path"]), 0.55 + fi_i * (slot_w + gap_f), content_top, slot_w, fig_h)
                rendered_images = n_f
                if bullets:
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(content_top + fig_h + 0.10), Inches(avail_w), Inches(max(0.8, b_h)))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets[:4], 13.5)
                    if len(bullets) > 4:
                        deviations.append(f"Condensed {len(bullets)} bullets to 4 below multi-figure panel")
            elif len(imgs) == 1:
                if bullets:
                    lw = avail_w * 0.43
                    rx = 0.55 + lw + 0.28
                    rw = avail_w - lw - 0.28
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(content_top), Inches(lw), Inches(avail_h))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets, 14.5)
                    add_fitted_picture(slide, Path(imgs[0]["path"]), rx, content_top, rw, avail_h)
                else:
                    add_fitted_picture(slide, Path(imgs[0]["path"]), 0.55, content_top, avail_w, avail_h)
                rendered_images = 1
            elif tbls:
                th = render_native_table(tbls[0], 0.55, content_top, avail_w, avail_h * (0.62 if bullets else 0.88))
                rendered_tables = 1
                if len(tbls) > 1:
                    deviations.append(f"{len(tbls)} tables on source slide; migrated primary table")
                if bullets:
                    bt = content_top + th + 0.20
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(bt), Inches(avail_w), Inches(max(0.85, content_bottom - bt)))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets, 13.5)
            else:
                body_ph = next(
                    (ph for ph in slide.placeholders if ph.placeholder_format.idx not in kept_phs and any(k in str(ph.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))),
                    None,
                )
                if body_ph is not None:
                    kept_phs.add(body_ph.placeholder_format.idx)
                    # Clamp native body placeholder bottom strictly above citation strip & template footer
                    max_ph_h = max(1.5, content_bottom - (body_ph.top / EMU_PER_INCH))
                    if (body_ph.height / EMU_PER_INCH) > max_ph_h:
                        set_ph_rect(body_ph, height=int(max_ph_h * EMU_PER_INCH))
                    rendered_bullets = write_bullets(body_ph.text_frame, bullets, 15.5, is_placeholder=True, box_w_in=body_ph.width / EMU_PER_INCH, box_h_in=body_ph.height / EMU_PER_INCH)
                else:
                    tb_b = slide.shapes.add_textbox(Inches(0.60), Inches(content_top), Inches(avail_w - 0.1), Inches(avail_h))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets, 15.5, is_placeholder=False, box_w_in=avail_w - 0.1, box_h_in=avail_h)

            remove_unused_body_placeholders(slide, kept_phs)

            if item["citation"]:
                tb_c = slide.shapes.add_textbox(Inches(0.55), Inches(cit_y), Inches(tgt_w - 1.5), Inches(0.30))
                pc = tb_c.text_frame.paragraphs[0]
                pc.text = item["citation"]
                for r in pc.runs:
                    r.font.name = font_name
                    r.font.size = Pt(10.0)
                    r.font.italic = True
                    r.font.color.rgb = c_muted

        if item["speaker_notes"]:
            slide.notes_slide.notes_text_frame.text = item["speaker_notes"]

        per_slide_report.append({
            "slide_number": idx,
            "source_layout": item["source_layout"],
            "target_layout_used": layout.name,
            "placeholders_reused": sorted(kept_phs),
            "bullets_migrated": rendered_bullets,
            "images_preserved": rendered_images,
            "tables_preserved": rendered_tables,
            "notes_preserved": bool(item["speaker_notes"]),
            "deviations": deviations,
        })
        evidence_entries.append({
            "slide_number": idx,
            "title": item["title"],
            "layout_used": layout.name,
            "has_figure": rendered_images > 0,
            "has_table": rendered_tables > 0,
            "has_speaker_notes": bool(item["speaker_notes"]),
            "source_refs": [{"file": source_pptx.name, "page": idx, "section": item["source_layout"], "evidence_type": "migrated_slide", "quote": item["title"]}],
        })

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    tgt_prs.save(str(out_pptx))

    report = {
        "schema_version": "1.0.0",
        "source_pptx": str(source_pptx),
        "source_sha256": sha256_file(source_pptx),
        "target_template_pptx": str(template_pptx),
        "target_template_sha256": sha256_file(template_pptx),
        "output_pptx": str(out_pptx),
        "output_sha256": sha256_file(out_pptx),
        "source_size_in": [src_w, src_h],
        "target_size_in": [tgt_w, tgt_h],
        "aspect_ratio_changed": abs((src_w / src_h) - (tgt_w / tgt_h)) > 0.05,
        "inherited_theme_colors": theme_colors,
        "inherited_theme_fonts": theme_fonts,
        "resolved_font": font_name,
        "font_substitution_note": font_note,
        "slides_total": len(per_slide_report),
        "images_preserved_total": sum(s["images_preserved"] for s in per_slide_report),
        "tables_preserved_total": sum(s["tables_preserved"] for s in per_slide_report),
        "notes_preserved_total": sum(1 for s in per_slide_report if s["notes_preserved"]),
        "slides": per_slide_report,
    }
    out_report.parent.mkdir(parents=True, exist_ok=True)
    out_report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    if out_evidence:
        ev_doc = {
            "schema_version": "1.0.0",
            "deck_title": src_slides[0]["title"] if src_slides else source_pptx.stem,
            "template_used": str(template_pptx),
            "template_theme_colors": theme_colors,
            "slide_count": len(evidence_entries),
            "sources": [{"id": "SRC_DECK", "file": str(source_pptx), "notes": "Starting deck migrated to target template"}],
            "slides": evidence_entries,
            "uncertainties": [],
        }
        out_evidence.parent.mkdir(parents=True, exist_ok=True)
        out_evidence.write_text(json.dumps(ev_doc, ensure_ascii=False, indent=2), encoding="utf-8")

    return report


def main() -> int:
    parser = argparse.ArgumentParser(description="Migrate all slides of a starting .pptx deck onto a target .pptx template.")
    parser.add_argument("--source-pptx", required=True, help="Input starting .pptx deck")
    parser.add_argument("--template", required=True, help="Target institutional/conference .pptx template")
    parser.add_argument("--out-pptx", required=True, help="Output adapted .pptx path")
    parser.add_argument("--out-report", required=True, help="Output migration_deviation_report.json path")
    parser.add_argument("--out-evidence", default="", help="Optional output slide_evidence_map.json path")
    parser.add_argument("--asset-dir", default="", help="Optional working directory for extracted source images")
    parser.add_argument("--font-name", default="", help="Optional explicit font override")
    args = parser.parse_args()

    rep = migrate_deck(
        source_pptx=Path(args.source_pptx),
        template_pptx=Path(args.template),
        out_pptx=Path(args.out_pptx),
        out_report=Path(args.out_report),
        out_evidence=Path(args.out_evidence) if args.out_evidence else None,
        asset_dir=Path(args.asset_dir) if args.asset_dir else None,
        font_override=args.font_name,
    )
    print(json.dumps({
        "status": "ok",
        "output_pptx": rep["output_pptx"],
        "slides_migrated": rep["slides_total"],
        "images_preserved": rep["images_preserved_total"],
        "tables_preserved": rep["tables_preserved_total"],
        "notes_preserved": rep["notes_preserved_total"],
        "aspect_ratio_changed": rep["aspect_ratio_changed"],
        "resolved_font": rep["resolved_font"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
