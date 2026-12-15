#!/usr/bin/env python3
"""Deep PPTX template & starting-deck inspector (Master, Layouts, Theme Colors, Theme Fonts, Footers).

Extracts exact Slide Master structure, Slide Layouts, placeholder indices/types/bounds,
a:clrScheme 12 theme colors, a:fontScheme major/minor Latin & CJK fonts, footer safe-band,
and existing slides/notes so migrate_deck_to_template.py and build_deck.py inherit the
target institutional/conference template with 100% fidelity.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Tuple


EMU_PER_INCH = 914400.0
DRAWING_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def emu_in(val: Any) -> float:
    return round(float(val or 0) / EMU_PER_INCH, 3)


def _iter_all_shapes(shapes: Any):
    for sh in shapes:
        yield sh
        if getattr(sh, "shape_type", None) == 6 and hasattr(sh, "shapes"):
            yield from _iter_all_shapes(sh.shapes)


def extract_theme_spec(prs: Any) -> Tuple[Dict[str, str], Dict[str, str]]:
    """Extract a:clrScheme colors and a:fontScheme major/minor fonts from primary Slide Master."""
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
                fscheme = root.find(".//a:fontScheme", DRAWING_NS)
                if fscheme is not None:
                    for key_name, tag_name in [("major", "a:majorFont"), ("minor", "a:minorFont")]:
                        blk = fscheme.find(tag_name, DRAWING_NS)
                        if blk is not None:
                            lat = blk.find("a:latin", DRAWING_NS)
                            ea = blk.find("a:ea", DRAWING_NS)
                            if lat is not None and lat.attrib.get("typeface"):
                                fonts[f"{key_name}_latin"] = lat.attrib["typeface"]
                            if ea is not None and ea.attrib.get("typeface"):
                                fonts[f"{key_name}_ea"] = ea.attrib["typeface"]
                break
    except Exception:
        pass
    return colors, fonts


def inspect_pptx(pptx_path: Path) -> Dict[str, Any]:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_path))
    w_in = emu_in(prs.slide_width)
    h_in = emu_in(prs.slide_height)

    layouts_info: List[Dict[str, Any]] = []
    recommendations: Dict[str, int] = {}

    for idx, layout in enumerate(prs.slide_layouts):
        phs: List[Dict[str, Any]] = []
        ph_types: List[str] = []
        for ph in layout.placeholders:
            ptype = str(ph.placeholder_format.type).split("(")[0].strip()
            ph_types.append(ptype)
            phs.append({
                "idx": ph.placeholder_format.idx,
                "name": ph.name,
                "type": ptype,
                "left_in": emu_in(ph.left),
                "top_in": emu_in(ph.top),
                "width_in": emu_in(ph.width),
                "height_in": emu_in(ph.height),
            })
        lname = layout.name or f"Layout_{idx}"
        lname_l = lname.lower()
        body_cnt = sum(1 for t in ph_types if any(k in t for k in ("BODY", "OBJECT", "PICTURE", "TABLE")))
        has_title = any("TITLE" in t for t in ph_types)

        if "title" not in recommendations and ("title slide" in lname_l or ("CENTER_TITLE" in ph_types or "SUBTITLE" in ph_types)):
            recommendations["title"] = idx
        if "two_column" not in recommendations and ("two" in lname_l or "comparison" in lname_l or body_cnt >= 2):
            recommendations["two_column"] = idx
        if "content" not in recommendations and has_title and body_cnt >= 1 and idx != recommendations.get("title"):
            recommendations["content"] = idx
        if "title_only" not in recommendations and has_title and body_cnt == 0 and idx != recommendations.get("title"):
            recommendations["title_only"] = idx
        if "blank" not in recommendations and ("blank" in lname_l or len(phs) == 0):
            recommendations["blank"] = idx

        layouts_info.append({
            "layout_index": idx,
            "name": lname,
            "placeholder_count": len(phs),
            "placeholders": phs,
        })

    if "title" not in recommendations and layouts_info:
        recommendations["title"] = 0
    if "content" not in recommendations and len(layouts_info) > 1:
        recommendations["content"] = 1
    elif "content" not in recommendations and layouts_info:
        recommendations["content"] = 0

    existing_slides: List[Dict[str, Any]] = []
    fonts_seen = set()
    for s_idx, slide in enumerate(prs.slides, start=1):
        title_txt = ""
        body_texts: List[str] = []
        img_cnt = 0
        tbl_cnt = 0
        chart_cnt = 0
        for sh in _iter_all_shapes(slide.shapes):
            if sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if txt:
                    if slide.shapes.title is not None and sh == slide.shapes.title:
                        title_txt = txt
                    else:
                        body_texts.append(txt[:200])
                for para in sh.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font and run.font.name:
                            fonts_seen.add(run.font.name)
            if sh.shape_type == 13:
                img_cnt += 1
            elif sh.shape_type == 14:
                try:
                    _ = sh.image.blob
                    img_cnt += 1
                except Exception:
                    pass
            if sh.has_table:
                tbl_cnt += 1
            if getattr(sh, "has_chart", False):
                chart_cnt += 1
        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        existing_slides.append({
            "slide_number": s_idx,
            "layout_name": slide.slide_layout.name,
            "title": title_txt,
            "text_snippets": body_texts[:5],
            "image_count": img_cnt,
            "table_count": tbl_cnt,
            "chart_count": chart_cnt,
            "notes_preview": notes_txt[:200],
            "shape_count": len(slide.shapes),
        })

    theme_colors, theme_fonts = extract_theme_spec(prs)
    footer_tops = [
        ph["top_in"]
        for lo in layouts_info
        for ph in lo["placeholders"]
        if any(k in ph["type"].upper() for k in ("FOOTER", "SLIDE_NUMBER", "DATE")) and ph["top_in"] > h_in * 0.75
    ]

    return {
        "schema_version": "1.2.0",
        "file": str(pptx_path),
        "sha256": sha256_file(pptx_path),
        "slide_width_in": w_in,
        "slide_height_in": h_in,
        "aspect_ratio": round(w_in / h_in, 3) if h_in else None,
        "slide_master_count": len(prs.slide_masters),
        "theme_colors": theme_colors,
        "theme_fonts": theme_fonts,
        "footer_top_in": round(min(footer_tops), 3) if footer_tops else None,
        "layout_count": len(layouts_info),
        "recommended_layouts": recommendations,
        "layouts": layouts_info,
        "existing_slide_count": len(existing_slides),
        "existing_slides": existing_slides,
        "fonts_detected": sorted(fonts_seen),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect a PPTX template or starting deck.")
    parser.add_argument("--pptx", required=True, help="Path to template or starting .pptx")
    parser.add_argument("--out", required=True, help="Output template_profile.json path")
    args = parser.parse_args()

    p = Path(args.pptx)
    if not p.exists():
        raise FileNotFoundError(f"PPTX not found: {p}")
    profile = inspect_pptx(p)
    out_p = Path(args.out)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "status": "ok",
        "file": str(p),
        "size_in": [profile["slide_width_in"], profile["slide_height_in"]],
        "layouts": profile["layout_count"],
        "theme_colors": len(profile["theme_colors"]),
        "theme_fonts": profile["theme_fonts"],
        "existing_slides": profile["existing_slide_count"],
        "recommended_layouts": profile["recommended_layouts"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
