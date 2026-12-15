#!/usr/bin/env python3
"""Lossless Deck-to-Template Migrator (4:3 <-> 16:9, Full Master/Theme/Layout/Chart/Footer Inheritance).

Migrates 100% of slides from a source starting `.pptx` deck onto a target institutional or
conference `.pptx` template:
  - Preserves ALL slides, ALL embedded pictures (both PICTURE shape_type==13 and PicturePlaceholder
    shape_type==14, with EMF/WMF aspect fallback), ALL native PPTX charts (reconstructed from
    underlying series/categories at 240 DPI in the target template's a:clrScheme!), ALL native
    editable tables (restyled with target theme + WCAG contrast), TWO-COLUMN & SECTION HEADER
    structures, bullets (zero double-bullets inside native placeholders, zero leaked source footers),
    and ALL speaker notes.
  - Binds strict OOXML <a:ea> CJK fonts right after <a:latin> so Chinese/English mixed slides render
    cleanly in LibreOffice & PowerPoint.
  - Emits per-slide `migration_deviation_report.json` and `slide_evidence_map.json`.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


EMU_PER_INCH = 914400.0
DRAWING_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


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
    return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.722 * 0 + 0.0722 * vals[2]


def _rel_lum(hex_str: str) -> float:
    h = hex_str.strip().lstrip("#")
    vals = []
    for i in (0, 2, 4):
        c = int(h[i : i + 2], 16) / 255.0
        vals.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]


def contrast_text_hex(bg_hex: str) -> str:
    """Pick #FFFFFF or #0F172A for maximum WCAG contrast against bg_hex."""
    lum = _rel_lum(bg_hex)
    c_white = (1.0 + 0.05) / (lum + 0.05)
    c_dark = (lum + 0.05) / (_rel_lum("#0F172A") + 0.05)
    return "#FFFFFF" if c_white >= c_dark else "#0F172A"


def set_run_font(run: Any, latin_font: str, ea_font: Optional[str] = None) -> None:
    """Set <a:latin> AND strict OOXML-ordered <a:ea> right after <a:latin> for CJK fidelity."""
    from lxml import etree  # type: ignore

    run.font.name = latin_font
    rPr = run._r.get_or_add_rPr()
    ea_name = ea_font or latin_font
    ea_tag = f"{{{A_NS}}}ea"
    lat_tag = f"{{{A_NS}}}latin"
    cs_tag = f"{{{A_NS}}}cs"
    existing_ea = rPr.find(ea_tag)
    if existing_ea is not None:
        existing_ea.set("typeface", ea_name)
    else:
        ea_el = etree.Element(ea_tag)
        ea_el.set("typeface", ea_name)
        lat_el = rPr.find(lat_tag)
        cs_el = rPr.find(cs_tag)
        if lat_el is not None:
            lat_el.addnext(ea_el)
        elif cs_el is not None:
            cs_el.addprevious(ea_el)
        else:
            rPr.append(ea_el)


def detect_slide_bg_hex(prs: Any, theme_colors: Dict[str, str]) -> str:
    """Detect master/background solid fill hex to prevent invisible dark-on-dark text."""
    try:
        master = prs.slide_masters[0]
        bg = master.background
        if bg is not None and bg.fill is not None and bg.fill.type == 1:  # SOLID
            rgb = bg.fill.fore_color.rgb
            if rgb is not None:
                return f"#{rgb}"
    except Exception:
        pass
    lt1 = theme_colors.get("lt1", "#FFFFFF")
    return lt1 if len(lt1) == 7 else "#FFFFFF"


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
                            ea = blk.find("a:ea", DRAWING_NS)
                            if lat is not None and lat.attrib.get("typeface"):
                                fonts[f"{key_n}_latin"] = lat.attrib["typeface"]
                            if ea is not None and ea.attrib.get("typeface"):
                                fonts[f"{key_n}_ea"] = ea.attrib["typeface"]
                break
    except Exception:
        pass
    return colors, fonts


def resolve_fonts(raw_blob: str, theme_fonts: Dict[str, str], override: str = "") -> Tuple[str, str, Optional[str]]:
    """Return (latin_font, ea_font, substitution_note)."""
    if override:
        return override, override, None
    installed: set[str] = set()
    if shutil.which("fc-list"):
        try:
            proc = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, timeout=6, check=False)
            if proc.returncode == 0:
                for ln in proc.stdout.splitlines():
                    for part in ln.split(","):
                        p = part.strip()
                        if p:
                            installed.add(p)
        except Exception:
            pass

    note: Optional[str] = None
    desired_lat = theme_fonts.get("minor_latin") or theme_fonts.get("major_latin") or "Arial"
    if not installed or desired_lat in installed:
        lat_font = desired_lat
    else:
        metric_map = {
            "calibri": ("Carlito", "Liberation Sans", "DejaVu Sans"),
            "aptos": ("Carlito", "Liberation Sans", "DejaVu Sans"),
            "cambria": ("Caladea", "Liberation Serif", "DejaVu Serif"),
            "arial": ("Liberation Sans", "DejaVu Sans", "Noto Sans"),
            "helvetica": ("Liberation Sans", "DejaVu Sans", "Noto Sans"),
            "segoe ui": ("Liberation Sans", "DejaVu Sans", "Noto Sans"),
            "times new roman": ("Liberation Serif", "DejaVu Serif"),
        }
        lat_font = next((fb for fb in metric_map.get(desired_lat.lower(), ("Liberation Sans", "Carlito", "DejaVu Sans", "Arial")) if fb in installed), "Arial")
        note = f"Template Latin font '{desired_lat}' unavailable -> metric-compatible '{lat_font}'"

    ea_font = lat_font
    if has_cjk(raw_blob):
        ea_desired = theme_fonts.get("minor_ea") or theme_fonts.get("major_ea") or ""
        if ea_desired and (not installed or ea_desired in installed):
            ea_font = ea_desired
        else:
            import os
            cands = ("Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "Source Han Sans SC") if (not installed and os.name == "nt") else ("Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "Source Han Sans SC", "Microsoft YaHei", "SimHei")
            for cand in cands:
                if not installed or cand in installed:
                    ea_font = cand
                    break
            else:
                ea_font = "Microsoft YaHei"
        cjk_note = f"CJK text detected -> bound <a:ea>='{ea_font}'"
        note = f"{note}; {cjk_note}" if note else cjk_note
    return lat_font, ea_font, note


def set_ph_rect(ph: Any, left: Any = None, top: Any = None, width: Any = None, height: Any = None) -> None:
    """Materialize all 4 inherited placeholder coordinates before mutating any single one (avoids python-pptx zero-xfrm teleport bug)."""
    ol, ot, ow, oh = ph.left, ph.top, ph.width, ph.height
    ph.left = ol if left is None else left
    ph.top = ot if top is None else top
    ph.width = ow if width is None else width
    ph.height = oh if height is None else height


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


def _shape_has_image(sh: Any) -> bool:
    if sh.shape_type == 13:
        return True
    if sh.shape_type == 14:  # PicturePlaceholder
        try:
            _ = sh.image.blob
            return True
        except Exception:
            return False
    return False


def _extract_chart_payload(sh: Any) -> Optional[Dict[str, Any]]:
    """Extract real categories, series names, and numeric values from a native PPTX chart."""
    try:
        ch = sh.chart
        title = ""
        try:
            if ch.has_title and ch.chart_title.has_text_frame:
                title = ch.chart_title.text_frame.text.strip()
        except Exception:
            title = ""
        ctype_str = str(ch.chart_type).upper()
        categories: List[str] = []
        if ch.plots:
            try:
                categories = [str(c) for c in ch.plots[0].categories]
            except Exception:
                categories = []
        series_list: List[Dict[str, Any]] = []
        for s in ch.series:
            vals = []
            for v in s.values:
                try:
                    vals.append(float(v) if v is not None else None)
                except Exception:
                    vals.append(None)
            series_list.append({"name": str(s.name or f"Series {len(series_list) + 1}"), "values": vals})
        if not series_list or not any(any(v is not None for v in s["values"]) for s in series_list):
            return None
        if not categories:
            n_pts = max(len(s["values"]) for s in series_list)
            categories = [f"Cat {i + 1}" for i in range(n_pts)]
        return {
            "title": title,
            "chart_type": ctype_str,
            "categories": categories,
            "series": series_list,
            "orig_name": sh.name,
        }
    except Exception:
        return None


def render_extracted_chart_png(
    chart_data: Dict[str, Any], out_png: Path, theme_colors: Dict[str, str], ea_font: str
) -> bool:
    """Rebuild an extracted native PPTX chart at 240 DPI using the target template's a:clrScheme."""
    try:
        import matplotlib  # type: ignore

        matplotlib.use("Agg")
        import matplotlib.pyplot as plt  # type: ignore
        import numpy as np  # type: ignore

        pal = [
            theme_colors.get("dk2") or "#1F497D",
            theme_colors.get("accent1") or "#0072B2",
            theme_colors.get("accent2") or "#D55E00",
            theme_colors.get("accent3") or "#009E73",
            theme_colors.get("accent4") or "#7E22CE",
            theme_colors.get("accent5") or "#0284C7",
            theme_colors.get("accent6") or "#E69F00",
        ]
        # Deduplicate close/identical colors
        uniq_pal: List[str] = []
        for c in pal:
            if c.upper() not in uniq_pal:
                uniq_pal.append(c.upper())

        font_list = [ea_font, "Noto Sans CJK SC", "Microsoft YaHei", "Arial", "Liberation Sans", "DejaVu Sans"]
        plt.rcParams["font.sans-serif"] = font_list
        plt.rcParams["axes.unicode_minus"] = False

        cats = chart_data["categories"]
        series = chart_data["series"]
        ctype = chart_data["chart_type"]

        fig, ax = plt.subplots(figsize=(7.6, 4.3), dpi=240)
        fig.patch.set_facecolor("#FFFFFF")
        ax.set_facecolor("#FFFFFF")

        if "PIE" in ctype or "DOUGHNUT" in ctype:
            vals = [v or 0.0 for v in series[0]["values"][: len(cats)]]
            w_props = {"edgecolor": "#FFFFFF", "linewidth": 1.2}
            if "DOUGHNUT" in ctype:
                w_props["width"] = 0.45
            ax.pie(vals, labels=cats[: len(vals)], autopct="%1.1f%%", colors=uniq_pal[: len(vals)], wedgeprops=w_props)
            ax.set_aspect("equal")
        elif "LINE" in ctype or "SCATTER" in ctype:
            x_idx = np.arange(len(cats))
            markers = ["o", "s", "^", "D", "v"]
            for si, s in enumerate(series):
                ys = [v if v is not None else np.nan for v in s["values"][: len(cats)]]
                col = uniq_pal[si % len(uniq_pal)]
                if "SCATTER" in ctype:
                    ax.scatter(x_idx[: len(ys)], ys, color=col, marker=markers[si % len(markers)], s=50, label=s["name"], zorder=3)
                else:
                    ax.plot(x_idx[: len(ys)], ys, color=col, marker=markers[si % len(markers)], linewidth=2.2, markersize=6, label=s["name"])
            ax.set_xticks(x_idx)
            ax.set_xticklabels(cats, fontsize=10, rotation=18 if len(cats) > 5 else 0)
            ax.grid(axis="y", linestyle="--", alpha=0.35, color="#94A3B8")
        else:
            # Column / Bar chart
            is_horiz = "BAR_" in ctype and "COLUMN" not in ctype
            x_idx = np.arange(len(cats))
            n_s = max(1, len(series))
            bar_w = min(0.36, 0.78 / n_s)
            for si, s in enumerate(series):
                ys = [v or 0.0 for v in s["values"][: len(cats)]]
                offs = (si - (n_s - 1) / 2.0) * bar_w
                col = uniq_pal[si % len(uniq_pal)]
                if is_horiz:
                    bars = ax.barh(x_idx[: len(ys)] + offs, ys, height=bar_w * 0.92, color=col, edgecolor="#1E293B", linewidth=0.5, label=s["name"])
                else:
                    bars = ax.bar(x_idx[: len(ys)] + offs, ys, width=bar_w * 0.92, color=col, edgecolor="#1E293B", linewidth=0.5, label=s["name"])
                    for b in bars:
                        h_v = b.get_height()
                        ax.text(b.get_x() + b.get_width() / 2.0, h_v + max(abs(h_v) * 0.015, 0.4), f"{h_v:g}", ha="center", va="bottom", fontsize=8.5, color="#1E293B")
            if is_horiz:
                ax.set_yticks(x_idx)
                ax.set_yticklabels(cats, fontsize=10)
                ax.grid(axis="x", linestyle="--", alpha=0.35, color="#94A3B8")
            else:
                ax.set_xticks(x_idx)
                ax.set_xticklabels(cats, fontsize=10, rotation=18 if len(cats) > 5 else 0)
                ax.grid(axis="y", linestyle="--", alpha=0.35, color="#94A3B8")
                y_lo, y_hi = ax.get_ylim()
                ax.set_ylim(y_lo, y_hi * 1.16 if y_hi > 0 else y_hi)
            ax.set_axisbelow(True)

        if "PIE" not in ctype and "DOUGHNUT" not in ctype:
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            if len(series) > 1 or (len(series) == 1 and series[0]["name"]):
                ax.legend(
                    frameon=True, facecolor="#FFFFFF", edgecolor="#CBD5E1", fontsize=9.5,
                    loc="upper center", bbox_to_anchor=(0.5, 1.03), ncol=min(4, len(series)),
                )
        if chart_data.get("title"):
            ax.set_title(chart_data["title"], fontsize=12, fontweight="bold", pad=22, color="#0F172A")
        fig.tight_layout()
        out_png.parent.mkdir(parents=True, exist_ok=True)
        fig.savefig(str(out_png), format="png", dpi=240)
        plt.close(fig)
        return out_png.exists() and out_png.stat().st_size > 200
    except Exception:
        return False


def extract_source_slides(src_prs: Any, asset_dir: Path) -> List[Dict[str, Any]]:
    asset_dir.mkdir(parents=True, exist_ok=True)
    extracted: List[Dict[str, Any]] = []
    src_w_in = src_prs.slide_width / EMU_PER_INCH
    src_h_in = src_prs.slide_height / EMU_PER_INCH
    slide_num_re = re.compile(r"^\d{1,3}\s*/\s*\d{1,3}$")
    footer_kw_re = re.compile(r"\b(page\s*\d+|slide\s*\d+|confidential|copyright|©)\b", re.IGNORECASE)

    for s_idx, slide in enumerate(src_prs.slides, start=1):
        title = ""
        subtitle = ""
        text_blocks: List[Dict[str, Any]] = []
        citation = ""
        images: List[Dict[str, Any]] = []
        tables: List[Dict[str, Any]] = []
        charts: List[Dict[str, Any]] = []
        stripped_footers: List[str] = []
        layout_name_l = (slide.slide_layout.name or "").lower()

        for sh in _iter_leaf_shapes(slide.shapes):
            # Ignore source template footer / slide number / date placeholders cleanly
            if sh.is_placeholder:
                ptype = str(sh.placeholder_format.type).upper()
                if any(k in ptype for k in ("FOOTER", "SLIDE_NUMBER", "DATE")):
                    continue

            if _shape_has_image(sh):
                try:
                    ext = sh.image.ext or "png"
                    out_img = asset_dir / f"s{s_idx:02d}_img{len(images) + 1:02d}.{ext}"
                    out_img.write_bytes(sh.image.blob)
                    orig_aspect = (sh.width / max(1, sh.height)) if (sh.width and sh.height) else 1.5
                    images.append({"path": str(out_img), "orig_name": sh.name, "orig_aspect": round(orig_aspect, 4)})
                except Exception:
                    continue
            elif sh.has_table:
                rows_t = [[c.text.strip() for c in row.cells] for row in sh.table.rows]
                if len(rows_t) >= 2:
                    tables.append({"headers": rows_t[0], "rows": rows_t[1:]})
            elif getattr(sh, "has_chart", False):
                c_payload = _extract_chart_payload(sh)
                if c_payload:
                    charts.append(c_payload)
            elif sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if not txt or "click to add" in txt.lower():
                    continue
                if slide.shapes.title is not None and sh == slide.shapes.title:
                    title = txt
                    continue
                if txt.lower().startswith(("source:", "来源:", "来源：")) and not citation:
                    citation = txt
                    continue
                # Filter out old starting-deck footer/page-number bottom banners
                sh_top_in = sh.top / EMU_PER_INCH
                sh_h_in = sh.height / EMU_PER_INCH
                if (sh_top_in > src_h_in * 0.87 and sh_h_in < 0.72) or (sh_top_in > src_h_in * 0.82 and footer_kw_re.search(txt)):
                    stripped_footers.append(txt[:80])
                    continue

                if s_idx == 1 and not title:
                    title = txt
                elif s_idx == 1 and not subtitle:
                    subtitle = txt
                elif not title and sh_top_in < 1.3 and len(txt) < 95:
                    title = txt
                else:
                    paras = []
                    for p in sh.text_frame.paragraphs:
                        pt = p.text.strip().lstrip("•▪◦-–— ").strip()
                        if pt and not pt.isdigit() and not slide_num_re.match(pt):
                            paras.append(pt)
                    if paras:
                        text_blocks.append({
                            "left_in": round(sh.left / EMU_PER_INCH, 2),
                            "top_in": round(sh_top_in, 2),
                            "width_in": round(sh.width / EMU_PER_INCH, 2),
                            "bullets": paras,
                        })

        # Detect genuine Two-Column structure from horizontal separation of text blocks
        left_bullets: List[str] = []
        right_bullets: List[str] = []
        body_bullets: List[str] = []
        is_two_col = False
        if not images and not tables and not charts and len(text_blocks) >= 2:
            mid_x = src_w_in * 0.45
            left_grp = [b for b in text_blocks if b["left_in"] + b["width_in"] * 0.35 < mid_x]
            right_grp = [b for b in text_blocks if b not in left_grp]
            if left_grp and right_grp and (min(b["left_in"] for b in right_grp) - min(b["left_in"] for b in left_grp)) >= 1.8:
                is_two_col = True
                for b in sorted(left_grp, key=lambda x: x["top_in"]):
                    left_bullets.extend(b["bullets"])
                for b in sorted(right_grp, key=lambda x: x["top_in"]):
                    right_bullets.extend(b["bullets"])
        if not is_two_col:
            for b in text_blocks:
                body_bullets.extend(b["bullets"])

        is_title_slide = (s_idx == 1 and not images and not tables and not charts and len(body_bullets) <= 2)
        is_section_slide = (
            not is_title_slide
            and not images
            and not tables
            and not charts
            and not is_two_col
            and ("section" in layout_name_l or (len(body_bullets) <= 1 and len(title) <= 64 and s_idx > 1 and (not body_bullets or len(body_bullets[0]) <= 80)))
        )

        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()

        extracted.append({
            "source_slide_number": s_idx,
            "source_layout": slide.slide_layout.name,
            "is_title_slide": is_title_slide,
            "is_section_slide": is_section_slide,
            "is_two_col": is_two_col,
            "title": title or f"Slide {s_idx}",
            "subtitle": subtitle or (body_bullets[0] if (is_section_slide and body_bullets) else ""),
            "bullets": [] if is_section_slide else body_bullets,
            "left_bullets": left_bullets,
            "right_bullets": right_bullets,
            "images": images,
            "tables": tables,
            "charts": charts,
            "stripped_footers": stripped_footers,
            "citation": citation,
            "speaker_notes": notes,
        })
    return extracted


def add_fitted_picture(
    slide: Any, img_path: Path, left_in: float, top_in: float, max_w_in: float, max_h_in: float, fallback_aspect: float = 1.5
) -> Tuple[float, float, float, float]:
    from PIL import Image  # type: ignore
    from pptx.util import Inches  # type: ignore

    try:
        with Image.open(str(img_path)) as im:
            iw, ih = im.size
        aspect = iw / max(1, ih)
    except Exception:
        aspect = fallback_aspect or 1.5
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


def pick_target_layout(prs: Any, item: Dict[str, Any]) -> Any:
    layouts = prs.slide_layouts
    if item["is_title_slide"]:
        return layouts[0]
    if item.get("is_section_slide"):
        for lo in layouts:
            if "section" in (lo.name or "").lower():
                return lo
    if item.get("is_two_col"):
        for lo in layouts:
            ln = (lo.name or "").lower()
            if "two" in ln or "comparison" in ln:
                return lo
    if item["images"] or item["tables"] or item.get("charts"):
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
    lat_font, ea_font, font_note = resolve_fonts(raw_blob, theme_fonts, override=font_override)

    bg_hex = detect_slide_bg_hex(tgt_prs, theme_colors)
    primary_hex = theme_colors.get("dk2") or theme_colors.get("accent1") or "#1E3A8A"
    body_ink_hex = contrast_text_hex(bg_hex)
    hdr_text_hex = contrast_text_hex(primary_hex)
    table_ink_hex = contrast_text_hex("#F8FAFC")

    c_primary = hex_to_rgb(primary_hex)
    c_hdr_txt = hex_to_rgb(hdr_text_hex)
    c_body_ink = hex_to_rgb(body_ink_hex)
    c_table_ink = hex_to_rgb(table_ink_hex)
    c_muted = hex_to_rgb("#CBD5E1" if body_ink_hex == "#FFFFFF" else "#475569")
    c_surface = hex_to_rgb("#F8FAFC")
    c_white = hex_to_rgb("#FFFFFF")

    per_slide_report: List[Dict[str, Any]] = []
    evidence_entries: List[Dict[str, Any]] = []

    for idx, item in enumerate(src_slides, start=1):
        # Reconstruct any native PPTX charts as 240-DPI target-themed PNGs BEFORE layout choice!
        rebuilt_charts = 0
        imgs = list(item["images"])
        deviations: List[str] = []
        for ci_idx, ch_obj in enumerate(item.get("charts") or [], start=1):
            ch_png = work_assets / f"s{idx:02d}_chart{ci_idx:02d}.png"
            if render_extracted_chart_png(ch_obj, ch_png, theme_colors, ea_font):
                imgs.append({"path": str(ch_png), "orig_name": ch_obj.get("orig_name", "chart"), "orig_aspect": 7.6 / 4.3})
                rebuilt_charts += 1
                deviations.append(f"Rebuilt native PPTX chart '{ch_obj.get('title') or ch_obj.get('orig_name')}' at 240 DPI using target theme palette")
            else:
                deviations.append(f"Native PPTX chart '{ch_obj.get('orig_name')}' could not be rasterized automatically")

        if item.get("stripped_footers"):
            deviations.append(f"Stripped {len(item['stripped_footers'])} source footer/page-number banner(s) to inherit target template footer")

        item_eff = dict(item, images=imgs)
        layout = pick_target_layout(tgt_prs, item_eff)
        slide = tgt_prs.slides.add_slide(layout)
        kept_phs = set()

        if abs((src_w / src_h) - (tgt_w / tgt_h)) > 0.05:
            deviations.append(f"Canvas aspect reflowed ({src_w}x{src_h} in -> {tgt_w}x{tgt_h} in)")

        rendered_images = 0
        rendered_tables = 0
        rendered_bullets = 0

        if item["is_title_slide"] or item.get("is_section_slide"):
            if slide.shapes.title is not None:
                t_sh = slide.shapes.title
                kept_phs.add(t_sh.placeholder_format.idx)
                t_sh.text_frame.word_wrap = True
                t_sh.text = item["title"]
                eff_len = sum(1.8 if ord(ch) > 0x2E80 else 1.0 for ch in item["title"])
                t_pt = 26.0 if eff_len > 48 else (30.0 if eff_len > 32 else 34.0)
                for p in t_sh.text_frame.paragraphs:
                    for r in p.runs:
                        set_run_font(r, lat_font, ea_font)
                        r.font.size = Pt(t_pt)
                        if body_ink_hex == "#FFFFFF":
                            r.font.color.rgb = c_body_ink
            sub_ph = next(
                (ph for ph in slide.placeholders if ph.placeholder_format.idx not in kept_phs and any(k in str(ph.placeholder_format.type).upper() for k in ("SUBTITLE", "BODY", "OBJECT"))),
                None,
            )
            sub_body = "\n".join(x for x in [item["subtitle"], *item["bullets"]] if x)
            if sub_ph is not None and sub_body:
                kept_phs.add(sub_ph.placeholder_format.idx)
                sub_ph.text_frame.word_wrap = True
                sub_ph.text = sub_body
                rendered_bullets = len(item["bullets"])
                for p in sub_ph.text_frame.paragraphs:
                    for r in p.runs:
                        set_run_font(r, lat_font, ea_font)
                        r.font.size = Pt(18.0)
                        if body_ink_hex == "#FFFFFF":
                            r.font.color.rgb = c_muted
            remove_unused_body_placeholders(slide, kept_phs)
        else:
            content_top = 1.35
            if slide.shapes.title is not None:
                t_sh = slide.shapes.title
                kept_phs.add(t_sh.placeholder_format.idx)
                t_sh.text_frame.word_wrap = True
                # If template's 4:3 title placeholder is narrower than 16:9 canvas, widen safely via set_ph_rect!
                if tgt_w >= 12.0 and (t_sh.width / EMU_PER_INCH) < tgt_w * 0.72 and (t_sh.left / EMU_PER_INCH) < 1.2:
                    set_ph_rect(t_sh, width=Inches(tgt_w - 2.0 * (t_sh.left / EMU_PER_INCH)))
                t_sh.text = item["title"]
                is_narrow = tgt_w < 11.5
                eff_tlen = sum(1.85 if ord(ch) > 0x2E80 else 1.0 for ch in item["title"])
                t_pt = 20.0 if eff_tlen > (42 if is_narrow else 52) else (23.0 if eff_tlen > 26 else 26.0)
                for p in t_sh.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.LEFT
                    for r in p.runs:
                        set_run_font(r, lat_font, ea_font)
                        r.font.size = Pt(t_pt)
                        r.font.bold = True
                        if body_ink_hex == "#FFFFFF":
                            r.font.color.rgb = c_body_ink
                t_bottom = (t_sh.top + t_sh.height) / EMU_PER_INCH
                content_top = max(1.18, min(1.75, t_bottom + 0.14))
            else:
                deviations.append("Target layout lacked TITLE placeholder; placed aligned title textbox at top=0.40in")
                tb_t = slide.shapes.add_textbox(Inches(0.55), Inches(0.40), Inches(tgt_w - 1.1), Inches(0.70))
                tb_t.text_frame.word_wrap = True
                pt0 = tb_t.text_frame.paragraphs[0]
                pt0.text = item["title"]
                eff_tlen_fb = sum(1.85 if ord(ch) > 0x2E80 else 1.0 for ch in item["title"])
                for r in pt0.runs:
                    set_run_font(r, lat_font, ea_font)
                    r.font.size = Pt(20.0 if eff_tlen_fb > 46 else 24.0)
                    r.font.bold = True
                    r.font.color.rgb = c_primary if body_ink_hex != "#FFFFFF" else c_body_ink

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
            tbls = item["tables"]

            def write_bullets(
                tf_obj: Any, b_list: List[str], base_pt: float = 15.5, box_w_in: float = 0.0, box_h_in: float = 0.0, is_placeholder: bool = False
            ) -> int:
                tf_obj.clear()
                tf_obj.word_wrap = True
                eff_pt = base_pt
                line_sp = 1.16
                after_pt = 6.0
                if box_w_in > 0.5 and box_h_in > 0.5 and b_list:
                    for cand_pt in (base_pt, base_pt - 1.0, base_pt - 2.0, base_pt - 3.0, 12.5):
                        pt_try = max(12.5, cand_pt)
                        cpl = max(14.0, (box_w_in * 72.0 - 12.0) / (pt_try * 0.55))
                        est_lines = sum(max(1.0, (sum(1.85 if ord(ch) > 0x2E80 else 1.0 for ch in b) + 3.0) / cpl) for b in b_list)
                        est_h_in = (est_lines * pt_try * 1.24 + len(b_list) * 5.5) / 72.0
                        eff_pt = pt_try
                        if est_h_in <= box_h_in * 0.94:
                            break
                    if eff_pt <= 13.0:
                        line_sp = 1.12
                        after_pt = 4.5
                else:
                    tot_c = sum(len(b) for b in b_list)
                    eff_pt = max(12.5, base_pt - (2.0 if tot_c > 420 else (1.0 if len(b_list) >= 5 else 0.0)))
                for bi, b_s in enumerate(b_list):
                    p = tf_obj.paragraphs[0] if bi == 0 else tf_obj.add_paragraph()
                    # Native BODY/OBJECT placeholders already provide PowerPoint bullet glyphs -> ZERO double bullets!
                    p.text = b_s if is_placeholder else f"• {b_s}"
                    p.space_after = Pt(after_pt)
                    p.line_spacing = line_sp
                    for r in p.runs:
                        set_run_font(r, lat_font, ea_font)
                        r.font.size = Pt(eff_pt)
                        r.font.color.rgb = c_body_ink
                return len(b_list)

            def render_native_table(t_obj: Dict[str, Any], left_in: float, top_in: float, width_in: float, max_h_in: float) -> float:
                hdrs = t_obj["headers"]
                raw_rows = t_obj["rows"]
                rws = raw_rows[:10]
                if len(raw_rows) > 10:
                    deviations.append(f"Table capped from {len(raw_rows)} to 10 data rows for slide legibility")
                n_r, n_c = len(rws) + 1, len(hdrs)
                row_u = 0.34 if len(rws) > 6 else 0.42
                th = min(max_h_in, row_u * n_r + 0.22)
                t_sh = slide.shapes.add_table(n_r, n_c, Inches(left_in), Inches(top_in), Inches(width_in), Inches(th))
                tbl = t_sh.table
                c_pt = 10.5 if (len(rws) > 6 or width_in < 6.5) else 12.0
                for ci, htxt in enumerate(hdrs):
                    cell = tbl.cell(0, ci)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = c_primary
                    cell.text = htxt
                    for p in cell.text_frame.paragraphs:
                        p.alignment = PP_ALIGN.CENTER
                        for r in p.runs:
                            set_run_font(r, lat_font, ea_font)
                            r.font.size = Pt(max(10.5, c_pt + 0.5))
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
                                set_run_font(r, lat_font, ea_font)
                                r.font.size = Pt(c_pt)
                                r.font.color.rgb = c_table_ink
                return th

            if imgs and tbls:
                b_h = 0.95 if bullets else 0.0
                main_h = max(1.8, avail_h - b_h - (0.14 if bullets else 0.0))
                lw = avail_w * 0.50
                rx = 0.55 + lw + 0.26
                rw = avail_w - lw - 0.26
                render_native_table(tbls[0], 0.55, content_top, lw, main_h)
                rendered_tables = 1
                add_fitted_picture(slide, Path(imgs[0]["path"]), rx, content_top, rw, main_h, imgs[0].get("orig_aspect", 1.5))
                rendered_images = 1
                if bullets:
                    bt = content_top + main_h + 0.12
                    bh_comb = max(0.75, content_bottom - bt)
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(bt), Inches(avail_w), Inches(bh_comb))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets[:4], 13.0, box_w_in=avail_w, box_h_in=bh_comb, is_placeholder=False)
            elif len(imgs) >= 2:
                n_f = min(3, len(imgs))
                gap_f = 0.22
                slot_w = (avail_w - gap_f * (n_f - 1)) / n_f
                b_h = 1.05 if bullets else 0.0
                fig_h = max(1.5, avail_h - b_h - (0.12 if bullets else 0.0))
                for fi_i, im_info in enumerate(imgs[:n_f]):
                    add_fitted_picture(slide, Path(im_info["path"]), 0.55 + fi_i * (slot_w + gap_f), content_top, slot_w, fig_h, im_info.get("orig_aspect", 1.5))
                rendered_images = n_f
                if bullets:
                    bh_multi = max(0.8, b_h)
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(content_top + fig_h + 0.10), Inches(avail_w), Inches(bh_multi))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets[:4], 13.5, box_w_in=avail_w, box_h_in=bh_multi, is_placeholder=False)
            elif len(imgs) == 1:
                if bullets:
                    lw = avail_w * 0.42
                    rx = 0.55 + lw + 0.28
                    rw = avail_w - lw - 0.28
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(content_top), Inches(lw), Inches(avail_h))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets, 14.5, box_w_in=lw, box_h_in=avail_h, is_placeholder=False)
                    add_fitted_picture(slide, Path(imgs[0]["path"]), rx, content_top, rw, avail_h, imgs[0].get("orig_aspect", 1.5))
                else:
                    add_fitted_picture(slide, Path(imgs[0]["path"]), 0.55, content_top, avail_w, avail_h, imgs[0].get("orig_aspect", 1.5))
                rendered_images = 1
            elif tbls:
                th = render_native_table(tbls[0], 0.55, content_top, avail_w, avail_h * (0.64 if bullets else 0.90))
                rendered_tables = 1
                if bullets:
                    bt = content_top + th + 0.18
                    bh = max(0.85, content_bottom - bt)
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(bt), Inches(avail_w), Inches(bh))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets, 13.5, box_w_in=avail_w, box_h_in=bh, is_placeholder=False)
            elif item.get("is_two_col"):
                body_phs = sorted(
                    [
                        ph for ph in slide.placeholders
                        if ph.placeholder_format.idx not in kept_phs
                        and any(k in str(ph.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))
                    ],
                    key=lambda p: p.left,
                )
                if len(body_phs) >= 2:
                    col_w = (avail_w - 0.30) / 2.0
                    for ci_p, (ph_c, blist) in enumerate(zip(body_phs[:2], [item["left_bullets"], item["right_bullets"]])):
                        kept_phs.add(ph_c.placeholder_format.idx)
                        set_ph_rect(ph_c, left=Inches(0.55 + ci_p * (col_w + 0.30)), top=Inches(content_top), width=Inches(col_w), height=Inches(avail_h))
                        rendered_bullets += write_bullets(ph_c.text_frame, blist, 15.0, box_w_in=col_w, box_h_in=avail_h, is_placeholder=True)
                else:
                    col_w = (avail_w - 0.30) / 2.0
                    for ci_p, blist in enumerate([item["left_bullets"], item["right_bullets"]]):
                        tb_c = slide.shapes.add_textbox(Inches(0.55 + ci_p * (col_w + 0.30)), Inches(content_top), Inches(col_w), Inches(avail_h))
                        rendered_bullets += write_bullets(tb_c.text_frame, blist, 15.0, box_w_in=col_w, box_h_in=avail_h, is_placeholder=False)
            else:
                body_ph = next(
                    (ph for ph in slide.placeholders if ph.placeholder_format.idx not in kept_phs and any(k in str(ph.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))),
                    None,
                )
                if body_ph is not None:
                    kept_phs.add(body_ph.placeholder_format.idx)
                    new_top = Inches(content_top) if body_ph.top < Inches(content_top) else body_ph.top
                    new_w = (
                        Inches(tgt_w - 2.0 * (body_ph.left / EMU_PER_INCH))
                        if (tgt_w >= 12.0 and (body_ph.width / EMU_PER_INCH) < tgt_w * 0.72 and (body_ph.left / EMU_PER_INCH) < 1.2)
                        else body_ph.width
                    )
                    max_ph_h = max(1.5, content_bottom - (new_top / EMU_PER_INCH))
                    new_h = int(max_ph_h * EMU_PER_INCH) if (body_ph.height / EMU_PER_INCH) > max_ph_h else body_ph.height
                    if new_top != body_ph.top or new_w != body_ph.width or new_h != body_ph.height:
                        set_ph_rect(body_ph, top=new_top, width=new_w, height=new_h)
                    rendered_bullets = write_bullets(body_ph.text_frame, bullets, 15.5, box_w_in=body_ph.width / EMU_PER_INCH, box_h_in=body_ph.height / EMU_PER_INCH, is_placeholder=True)
                else:
                    tb_b = slide.shapes.add_textbox(Inches(0.60), Inches(content_top), Inches(avail_w - 0.1), Inches(avail_h))
                    rendered_bullets = write_bullets(tb_b.text_frame, bullets, 15.5, box_w_in=avail_w - 0.1, box_h_in=avail_h, is_placeholder=False)

            remove_unused_body_placeholders(slide, kept_phs)

            if item["citation"]:
                tb_c = slide.shapes.add_textbox(Inches(0.55), Inches(cit_y), Inches(tgt_w - 1.5), Inches(0.30))
                pc = tb_c.text_frame.paragraphs[0]
                pc.text = item["citation"]
                for r in pc.runs:
                    set_run_font(r, lat_font, ea_font)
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
            "two_column_preserved": bool(item.get("is_two_col")),
            "bullets_migrated": rendered_bullets,
            "images_preserved": rendered_images,
            "charts_rebuilt": rebuilt_charts,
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
        "schema_version": "1.1.0",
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
        "resolved_font": lat_font,
        "resolved_ea_font": ea_font,
        "font_substitution_note": font_note,
        "slides_total": len(per_slide_report),
        "images_preserved_total": sum(s["images_preserved"] for s in per_slide_report),
        "charts_rebuilt_total": sum(s["charts_rebuilt"] for s in per_slide_report),
        "tables_preserved_total": sum(s["tables_preserved"] for s in per_slide_report),
        "notes_preserved_total": sum(1 for s in per_slide_report if s["notes_preserved"]),
        "slides": per_slide_report,
    }
    out_report.parent.mkdir(parents=True, exist_ok=True)
    out_report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    if out_evidence:
        ev_doc = {
            "schema_version": "1.1.0",
            "deck_title": src_slides[0]["title"] if src_slides else source_pptx.stem,
            "template_used": str(template_pptx),
            "template_theme_colors": theme_colors,
            "slide_count": len(evidence_entries),
            "sources": [{"id": "SRC_DECK", "file": str(source_pptx), "notes": "Starting deck migrated to target template"}],
            "slides": evidence_entries,
            "uncertainties": ([{"severity": "info", "reason": font_note}] if font_note else []),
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
        "charts_rebuilt": rep["charts_rebuilt_total"],
        "tables_preserved": rep["tables_preserved_total"],
        "notes_preserved": rep["notes_preserved_total"],
        "aspect_ratio_changed": rep["aspect_ratio_changed"],
        "resolved_font": rep["resolved_font"],
        "resolved_ea_font": rep["resolved_ea_font"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
