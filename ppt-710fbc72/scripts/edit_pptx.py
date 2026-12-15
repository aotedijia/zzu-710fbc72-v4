#!/usr/bin/env python3
"""Source-preserving in-place PPTX editor for starting decks & post-review revisions.

Preserves Slide Masters, Slide Layouts, theme styling, and untouched slides/shapes while
applying atomic edits and generating a verifiable change_log.json.

Supported operations:
  update_title, update_bullets, replace_text, update_notes, replace_image,
  add_image, update_table_cell, add_citation_strip, insert_slide,
  delete_slide, reorder_slides.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional


CJK_RE = re.compile(r"[\u3400-\u9fff\uf900-\ufaff]")
_CACHED_CJK_FONT: Optional[str] = None
_CACHED_LATIN_FALLBACK: Optional[str] = None


def has_cjk(text: str) -> bool:
    return bool(CJK_RE.search(text or ""))


def _detect_installed_cjk_font() -> str:
    global _CACHED_CJK_FONT
    if _CACHED_CJK_FONT is not None:
        return _CACHED_CJK_FONT
    preferred = [
        "Noto Sans CJK SC",
        "Noto Serif CJK SC",
        "WenQuanYi Zen Hei",
        "Source Han Sans SC",
        "Microsoft YaHei",
        "SimHei",
    ]
    fc_list = shutil.which("fc-list")
    if fc_list:
        try:
            proc = subprocess.run([fc_list, ":lang=zh", "family"], capture_output=True, text=True, timeout=5, check=False)
            if proc.returncode == 0 and proc.stdout.strip():
                avail = {line.split(",")[0].strip() for line in proc.stdout.splitlines() if line.strip()}
                for cand in preferred:
                    if cand in avail:
                        _CACHED_CJK_FONT = cand
                        return cand
                if avail:
                    _CACHED_CJK_FONT = sorted(avail)[0]
                    return _CACHED_CJK_FONT
        except Exception:
            pass
    _CACHED_CJK_FONT = "Noto Sans CJK SC"
    return _CACHED_CJK_FONT


def pick_font(text: str, default_latin: str = "Arial") -> str:
    if has_cjk(text):
        return _detect_installed_cjk_font()
    return default_latin


A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def set_ph_rect(ph: Any, left: Any = None, top: Any = None, width: Any = None, height: Any = None) -> None:
    ol, ot, ow, oh = ph.left, ph.top, ph.width, ph.height
    ph.left = ol if left is None else left
    ph.top = ot if top is None else top
    ph.width = ow if width is None else width
    ph.height = oh if height is None else height


def set_run_font(run: Any, font_name: str, ea_font: Optional[str] = None) -> None:
    from lxml import etree  # type: ignore

    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    ea_name = ea_font or font_name
    ea_tag, lat_tag, cs_tag = f"{{{A_NS}}}ea", f"{{{A_NS}}}latin", f"{{{A_NS}}}cs"
    existing_ea = rPr.find(ea_tag)
    if existing_ea is not None:
        existing_ea.set("typeface", ea_name)
    else:
        ea_el = etree.Element(ea_tag)
        ea_el.set("typeface", ea_name)
        lat_el, cs_el = rPr.find(lat_tag), rPr.find(cs_tag)
        if lat_el is not None:
            lat_el.addnext(ea_el)
        elif cs_el is not None:
            cs_el.addprevious(ea_el)
        else:
            rPr.append(ea_el)


def clear_extra_paragraphs(tf: Any) -> None:
    """Remove trailing ghost paragraphs (>1st) so single-line title/cell updates never leave stale lines."""
    for p in list(tf.paragraphs)[1:]:
        p_el = p._p
        if p_el.getparent() is not None:
            p_el.getparent().remove(p_el)


def _is_picture_shape(sh: Any) -> bool:
    if sh.shape_type == 13:
        return True
    if sh.shape_type == 14:
        try:
            _ = sh.image.blob
            return True
        except Exception:
            return False
    return False


def iter_all_shapes(shapes: Any) -> Iterator[Any]:
    for sh in shapes:
        yield sh
        if getattr(sh, "shape_type", None) == 6 and hasattr(sh, "shapes"):
            yield from iter_all_shapes(sh.shapes)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def get_slide(prs: Any, slide_number: int):
    idx = int(slide_number) - 1
    if idx < 0 or idx >= len(prs.slides):
        return None
    return prs.slides[idx]


def apply_ops(prs: Any, ops: List[Dict[str, Any]]) -> Dict[str, Any]:
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore

    initial_count = len(prs.slides)
    records: List[Dict[str, Any]] = []
    modified_slides = set()

    for idx, op in enumerate(ops):
        action = str(op.get("op") or op.get("action") or "").strip().lower()
        rec: Dict[str, Any] = {"index": idx, "op": action, "status": "applied", "reason": op.get("reason", "")}

        if action in {"update_title", "replace_title"}:
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                target_sh = sl.shapes.title or next((s for s in sl.shapes if s.has_text_frame and s.text_frame.text.strip()), None)
                if target_sh is None:
                    rec["status"], rec["error"] = "failed", f"No title shape found on slide {sn}."
                else:
                    rec["slide_number"] = sn
                    rec["before"] = target_sh.text_frame.text
                    # Preserve run formatting on first paragraph and remove ghost trailing paragraphs
                    new_t = str(op["new_title"])
                    p0 = target_sh.text_frame.paragraphs[0]
                    if p0.runs:
                        p0.runs[0].text = new_t
                        if has_cjk(new_t):
                            set_run_font(p0.runs[0], pick_font(new_t, p0.runs[0].font.name or "Arial"))
                        for extra_r in p0.runs[1:]:
                            extra_r.text = ""
                    else:
                        p0.text = new_t
                        if has_cjk(new_t):
                            for r in p0.runs:
                                set_run_font(r, pick_font(new_t, "Arial"))
                    clear_extra_paragraphs(target_sh.text_frame)
                    rec["after"] = target_sh.text_frame.text
                    modified_slides.add(sn)

        elif action in {"update_bullets", "replace_bullets"}:
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                body_sh = next(
                    (s for s in sl.shapes if s.has_text_frame and s != sl.shapes.title and "Source:" not in s.text_frame.text and "Key Claim:" not in s.text_frame.text),
                    None,
                )
                if body_sh is None:
                    rec["status"], rec["error"] = "failed", f"No body text shape found on slide {sn}."
                else:
                    rec["slide_number"] = sn
                    rec["before"] = body_sh.text_frame.text[:300]
                    tf = body_sh.text_frame
                    # Capture existing font style from first run if present
                    fname, fsize = "Arial", Pt(15)
                    for p in tf.paragraphs:
                        for r in p.runs:
                            if r.font.name:
                                fname = r.font.name
                            if r.font.size:
                                fsize = r.font.size
                            break
                        break
                    tf.clear()
                    tf.word_wrap = True
                    is_body_ph = bool(body_sh.is_placeholder and int(body_sh.placeholder_format.type) in (2, 7))
                    for bi, b in enumerate(op.get("bullets") or []):
                        p = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
                        b_s = str(b).strip().lstrip("•▪◦ ").strip() if is_body_ph else str(b).strip()
                        p.text = b_s if is_body_ph else (f"• {b_s}" if not b_s.startswith(("•", "-", "▪")) else b_s)
                        p.space_after = Pt(6)
                        eff_font = pick_font(b_s, fname)
                        for r in p.runs:
                            set_run_font(r, eff_font)
                            r.font.size = fsize
                    rec["after"] = tf.text[:300]
                    modified_slides.add(sn)

        elif action == "replace_text":
            find_s, repl_s = str(op.get("find", "")), str(op.get("replace", ""))
            scope_sn = op.get("slide_number")
            if not find_s:
                rec["status"], rec["error"] = "failed", "replace_text requires a non-empty 'find' string."
                records.append(rec)
                continue
            hits = 0
            for s_i, sl in enumerate(prs.slides, start=1):
                if scope_sn is not None and s_i != int(scope_sn):
                    continue
                for sh in iter_all_shapes(sl.shapes):
                    if sh.has_text_frame:
                        for p in sh.text_frame.paragraphs:
                            if find_s in p.text:
                                if any(find_s in r.text for r in p.runs):
                                    for r in p.runs:
                                        if find_s in r.text:
                                            r.text = r.text.replace(find_s, repl_s)
                                            if has_cjk(repl_s):
                                                r.font.name = pick_font(repl_s, r.font.name or "Arial")
                                            hits += 1
                                else:
                                    p.text = p.text.replace(find_s, repl_s)
                                    if has_cjk(repl_s):
                                        for r in p.runs:
                                            r.font.name = pick_font(repl_s, r.font.name or "Arial")
                                    hits += 1
                                modified_slides.add(s_i)
                    if sh.has_table:
                        for row in sh.table.rows:
                            for cell in row.cells:
                                if find_s in cell.text:
                                    cell_hit = False
                                    for p in cell.text_frame.paragraphs:
                                        if find_s in p.text:
                                            if any(find_s in r.text for r in p.runs):
                                                for r in p.runs:
                                                    if find_s in r.text:
                                                        r.text = r.text.replace(find_s, repl_s)
                                                        if has_cjk(repl_s):
                                                            r.font.name = pick_font(repl_s, r.font.name or "Arial")
                                                        hits += 1
                                                        cell_hit = True
                                            else:
                                                p.text = p.text.replace(find_s, repl_s)
                                                hits += 1
                                                cell_hit = True
                                    if not cell_hit:
                                        cell.text = cell.text.replace(find_s, repl_s)
                                        hits += 1
                                    modified_slides.add(s_i)
            if hits == 0:
                rec["status"], rec["error"] = "failed", f"Text {find_s!r} not found."
            else:
                rec["before"], rec["after"], rec["matched_count"] = find_s, repl_s, hits

        elif action == "update_notes":
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                rec["slide_number"] = sn
                ns = sl.notes_slide
                rec["before"] = ns.notes_text_frame.text[:250]
                ns.notes_text_frame.text = str(op.get("new_notes") or "")
                rec["after"] = ns.notes_text_frame.text[:250]
                modified_slides.add(sn)

        elif action == "replace_image":
            sn = int(op.get("slide_number", 1))
            img_p = Path(str(op.get("image_path") or ""))
            sl = get_slide(prs, sn)
            if sl is None or not img_p.exists():
                rec["status"], rec["error"] = "failed", f"Invalid slide {sn} or missing image {img_p}."
            else:
                old_pic = next((s for s in iter_all_shapes(sl.shapes) if _is_picture_shape(s)), None)
                if old_pic is None:
                    rec["status"], rec["error"] = "failed", f"No picture shape on slide {sn}."
                else:
                    from PIL import Image  # type: ignore

                    l, t, max_w, max_h = old_pic.left, old_pic.top, old_pic.width, old_pic.height
                    sp = old_pic._element
                    sp.getparent().remove(sp)
                    with Image.open(str(img_p)) as im:
                        iw, ih = im.size
                    aspect = iw / max(1, ih)
                    if (max_w / max(1, max_h)) > aspect:
                        nh = max_h
                        nw = int(nh * aspect)
                    else:
                        nw = max_w
                        nh = int(nw / aspect)
                    sl.shapes.add_picture(str(img_p), l + (max_w - nw) // 2, t + (max_h - nh) // 2, width=nw, height=nh)
                    rec["slide_number"] = sn
                    rec["after"] = str(img_p)
                    modified_slides.add(sn)

        elif action == "add_image":
            sn = int(op.get("slide_number", 1))
            img_p = Path(str(op.get("image_path") or ""))
            sl = get_slide(prs, sn)
            if sl is None or not img_p.exists():
                rec["status"], rec["error"] = "failed", f"Invalid slide {sn} or missing image {img_p}."
            else:
                from PIL import Image  # type: ignore

                sw_in = prs.slide_width / 914400.0
                sh_in = prs.slide_height / 914400.0
                margin = 0.25
                req_l = float(op.get("left_in", sw_in * 0.52))
                req_t = float(op.get("top_in", 1.55))
                req_w = float(op.get("max_width_in", sw_in - req_l - 0.50))
                req_h = float(op.get("max_height_in", sh_in - req_t - 0.75))

                # Clamp bounding box strictly inside slide canvas (safe for both 4:3 and 16:9)
                box_l = max(margin, min(req_l, sw_in - 1.2))
                box_t = max(margin, min(req_t, sh_in - 1.2))
                box_w = max(0.8, min(req_w, sw_in - box_l - margin))
                box_h = max(0.8, min(req_h, sh_in - box_t - 0.55))

                with Image.open(str(img_p)) as im:
                    iw, ih = im.size
                aspect = iw / max(1, ih)
                if (box_w / max(0.01, box_h)) > aspect:
                    nh = box_h
                    nw = nh * aspect
                else:
                    nw = box_w
                    nh = nw / aspect
                pic_l = box_l + (box_w - nw) / 2.0
                pic_t = box_t + (box_h - nh) / 2.0
                sl.shapes.add_picture(str(img_p), Inches(pic_l), Inches(pic_t), width=Inches(nw), height=Inches(nh))
                rec["slide_number"] = sn
                rec["after"] = str(img_p)
                modified_slides.add(sn)

        elif action == "add_citation_strip":
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                sw_in = prs.slide_width / 914400.0
                sh_in = prs.slide_height / 914400.0
                cit_txt = str(op.get("citation") or "")
                # Clamp above any footer/slide_number placeholder
                footer_top = sh_in - 0.44
                for ph in sl.placeholders:
                    ph_type = int(ph.placeholder_format.type)
                    if ph_type in (13, 15, 16):  # SLIDE_NUMBER, FOOTER, DATE
                        footer_top = min(footer_top, (ph.top / 914400.0) - 0.36)
                tb = sl.shapes.add_textbox(Inches(0.55), Inches(max(0.5, footer_top)), Inches(sw_in - 1.5), Inches(0.32))
                p = tb.text_frame.paragraphs[0]
                p.text = cit_txt
                cit_font = pick_font(cit_txt, "Arial")
                for r in p.runs:
                    r.font.name = cit_font
                    r.font.size = Pt(10.0)
                    r.font.italic = True
                    r.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
                rec["slide_number"] = sn
                rec["after"] = p.text
                modified_slides.add(sn)

        elif action == "insert_slide":
            sw_in = prs.slide_width / 914400.0
            sh_in = prs.slide_height / 914400.0
            li = int(op.get("layout_index", 1 if len(prs.slide_layouts) > 1 else 0))
            if li < 0 or li >= len(prs.slide_layouts):
                li = 1 if len(prs.slide_layouts) > 1 else 0
            sl = prs.slides.add_slide(prs.slide_layouts[li])

            # Detect footer safe ceiling on this layout
            safe_bottom_in = sh_in - 0.55
            for ph in sl.placeholders:
                ph_type = int(ph.placeholder_format.type)
                if ph_type in (13, 15, 16):
                    safe_bottom_in = min(safe_bottom_in, (ph.top / 914400.0) - 0.12)

            title_txt = str(op.get("title") or "").strip()
            used_phs = set()
            if title_txt:
                if sl.shapes.title is not None:
                    sl.shapes.title.text_frame.text = title_txt
                    used_phs.add(sl.shapes.title.placeholder_format.idx)
                    if has_cjk(title_txt):
                        for p in sl.shapes.title.text_frame.paragraphs:
                            for r in p.runs:
                                r.font.name = pick_font(title_txt, r.font.name or "Arial")
                else:
                    tb_t = sl.shapes.add_textbox(Inches(0.55), Inches(0.35), Inches(sw_in - 1.1), Inches(0.75))
                    p_t = tb_t.text_frame.paragraphs[0]
                    p_t.text = title_txt
                    for r in p_t.runs:
                        r.font.name = pick_font(title_txt, "Arial")
                        r.font.size = Pt(22.0)
                        r.font.bold = True

            bullets = [str(b).strip() for b in (op.get("bullets") or []) if str(b).strip()]
            if bullets:
                body_ph = next(
                    (
                        ph
                        for ph in sl.placeholders
                        if ph.placeholder_format.idx not in used_phs and int(ph.placeholder_format.type) in (2, 7)
                    ),
                    None,
                )
                if body_ph is not None:
                    used_phs.add(body_ph.placeholder_format.idx)
                    max_h = Inches(max(1.2, safe_bottom_in - (body_ph.top / 914400.0)))
                    if body_ph.height > max_h:
                        set_ph_rect(body_ph, height=max_h)
                    tf = body_ph.text_frame
                    ins_is_ph = True
                else:
                    tb_b = sl.shapes.add_textbox(Inches(0.65), Inches(1.35), Inches(sw_in - 1.3), Inches(max(1.5, safe_bottom_in - 1.45)))
                    tf = tb_b.text_frame
                    ins_is_ph = False
                tf.clear()
                tf.word_wrap = True
                for bi, b_s in enumerate(bullets):
                    p = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
                    clean_b = b_s.lstrip("•▪◦ ").strip() if ins_is_ph else b_s
                    p.text = clean_b if ins_is_ph else (f"• {clean_b}" if not clean_b.startswith(("•", "-", "▪")) else clean_b)
                    p.space_after = Pt(6)
                    bf = pick_font(clean_b, "Arial")
                    for r in p.runs:
                        set_run_font(r, bf)
                        r.font.size = Pt(14.5)

            # Remove any unused body/object/subtitle placeholders to prevent ghost boxes
            for ph in list(sl.placeholders):
                ph_type = int(ph.placeholder_format.type)
                if ph.placeholder_format.idx not in used_phs and ph_type not in (13, 15, 16):
                    sp = ph._element
                    if sp.getparent() is not None:
                        sp.getparent().remove(sp)

            notes_txt = str(op.get("speaker_notes") or "").strip()
            if notes_txt:
                sl.notes_slide.notes_text_frame.text = notes_txt

            # Optional 1-based insertion position
            pos = op.get("position")
            if pos is not None:
                target_idx = max(0, min(len(prs.slides) - 1, int(pos) - 1))
                sld_id_lst = prs.slides._sldIdLst
                new_elem = sld_id_lst[-1]
                sld_id_lst.remove(new_elem)
                sld_id_lst.insert(target_idx, new_elem)
                new_sn = target_idx + 1
            else:
                new_sn = len(prs.slides)
            rec["slide_number"] = new_sn
            rec["after"] = f"inserted slide {new_sn}: {title_txt[:80]}"
            modified_slides.add(new_sn)

        elif action == "update_table_cell":
            sn = int(op.get("slide_number", 1))
            r_idx, c_idx = int(op.get("row", 0)), int(op.get("col", 0))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                tbl_sh = next((s for s in iter_all_shapes(sl.shapes) if s.has_table), None)
                if tbl_sh is None:
                    rec["status"], rec["error"] = "failed", f"No table found on slide {sn}."
                else:
                    tbl = tbl_sh.table
                    if r_idx < 0 or r_idx >= len(tbl.rows) or c_idx < 0 or c_idx >= len(tbl.columns):
                        rec["status"], rec["error"] = "failed", f"Cell ({r_idx},{c_idx}) out of table bounds."
                    else:
                        cell = tbl.cell(r_idx, c_idx)
                        rec["slide_number"] = sn
                        rec["before"] = cell.text
                        new_val = str(op.get("new_text") or "")
                        p0 = cell.text_frame.paragraphs[0]
                        if p0.runs:
                            p0.runs[0].text = new_val
                            for extra_r in p0.runs[1:]:
                                extra_r.text = ""
                        else:
                            p0.text = new_val
                        rec["after"] = cell.text
                        modified_slides.add(sn)

        elif action == "delete_slide":
            sn = int(op.get("slide_number", 1))
            idx_del = sn - 1
            if idx_del < 0 or idx_del >= len(prs.slides):
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                sld_id_lst = prs.slides._sldIdLst
                sld_id = sld_id_lst[idx_del]
                prs.part.drop_rel(sld_id.rId)
                sld_id_lst.remove(sld_id)
                rec["slide_number"] = sn
                rec["after"] = "deleted"

        elif action == "reorder_slides":
            order = [int(x) - 1 for x in (op.get("new_order") or [])]
            if sorted(order) != list(range(len(prs.slides))):
                rec["status"], rec["error"] = "failed", f"Invalid new_order {op.get('new_order')} for {len(prs.slides)} slides."
            else:
                sld_id_lst = prs.slides._sldIdLst
                elems = list(sld_id_lst)
                for e in elems:
                    sld_id_lst.remove(e)
                for oi in order:
                    sld_id_lst.append(elems[oi])
                rec["after"] = op.get("new_order")
        else:
            rec["status"], rec["error"] = "failed", f"Unsupported op '{action}'."

        records.append(rec)

    return {
        "schema_version": "1.0.0",
        "source_preserving": True,
        "summary": {
            "initial_slide_count": initial_count,
            "final_slide_count": len(prs.slides),
            "total_operations": len(ops),
            "applied": sum(1 for r in records if r["status"] == "applied"),
            "failed": sum(1 for r in records if r["status"] == "failed"),
            "modified_slide_numbers": sorted(modified_slides),
        },
        "operations": records,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply source-preserving edits to an existing PPTX deck.")
    parser.add_argument("--input-pptx", required=True)
    parser.add_argument("--ops", required=True)
    parser.add_argument("--out-pptx", required=True)
    parser.add_argument("--out-changelog", required=True)
    args = parser.parse_args()

    from pptx import Presentation  # type: ignore

    in_p = Path(args.input_pptx)
    prs = Presentation(str(in_p))
    raw_ops = json.loads(Path(args.ops).read_text(encoding="utf-8-sig"))
    ops = raw_ops["operations"] if isinstance(raw_ops, dict) and "operations" in raw_ops else raw_ops

    clog = apply_ops(prs, ops)
    clog["input_pptx"] = str(in_p)
    clog["input_pptx_sha256"] = sha256_file(in_p)

    out_p = Path(args.out_pptx)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_p))
    clog["output_pptx"] = str(out_p)
    clog["output_pptx_sha256"] = sha256_file(out_p)

    out_c = Path(args.out_changelog)
    out_c.parent.mkdir(parents=True, exist_ok=True)
    out_c.write_text(json.dumps(clog, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(clog["summary"], ensure_ascii=False, indent=2))
    return 0 if clog["summary"]["failed"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
