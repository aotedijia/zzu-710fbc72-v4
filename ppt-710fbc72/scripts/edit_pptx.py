#!/usr/bin/env python3
"""Source-preserving in-place PPTX editor for starting decks & post-review revisions.

Preserves Slide Masters, Slide Layouts, theme styling, and untouched slides/shapes while
applying atomic edits and generating a verifiable change_log.json.

Supported operations:
  update_title, update_bullets, replace_text, update_notes, replace_image,
  add_citation_strip, delete_slide, reorder_slides.
"""

from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
from typing import Any, Dict, List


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
                    # Preserve run formatting on first paragraph
                    p0 = target_sh.text_frame.paragraphs[0]
                    if p0.runs:
                        p0.runs[0].text = str(op["new_title"])
                        for extra_r in p0.runs[1:]:
                            extra_r.text = ""
                    else:
                        p0.text = str(op["new_title"])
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
                    is_ph = bool(getattr(body_sh, "is_placeholder", False))
                    tf.clear()
                    tf.word_wrap = True
                    from pptx.oxml.ns import qn  # type: ignore
                    from pptx.oxml.xmlchemy import OxmlElement  # type: ignore
                    for bi, b in enumerate(op.get("bullets") or []):
                        p = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
                        b_s = str(b).strip()
                        if is_ph:
                            p.text = b_s.lstrip("•▪- ").strip() if b_s.startswith(("• ", "▪ ", "- ")) else b_s
                        else:
                            p.text = f"• {b_s}" if not b_s.startswith(("•", "-", "▪")) else b_s
                        p.space_after = Pt(6)
                        for r in p.runs:
                            r.font.name = fname
                            r.font.size = fsize
                            try:
                                rPr = r._r.get_or_add_rPr()
                                ea = rPr.find(qn("a:ea"))
                                if ea is None:
                                    ea = OxmlElement("a:ea")
                                    latin = rPr.find(qn("a:latin"))
                                    if latin is not None:
                                        latin.addnext(ea)
                                    else:
                                        rPr.append(ea)
                                ea.set("typeface", fname)
                            except Exception:
                                pass
                    rec["after"] = tf.text[:300]
                    modified_slides.add(sn)

        elif action == "replace_text":
            find_s, repl_s = str(op.get("find", "")), str(op.get("replace", ""))
            scope_sn = op.get("slide_number")
            hits = 0
            for s_i, sl in enumerate(prs.slides, start=1):
                if scope_sn is not None and s_i != int(scope_sn):
                    continue
                for sh in sl.shapes:
                    if sh.has_text_frame:
                        for p in sh.text_frame.paragraphs:
                            if find_s in p.text:
                                if any(find_s in r.text for r in p.runs):
                                    for r in p.runs:
                                        if find_s in r.text:
                                            r.text = r.text.replace(find_s, repl_s)
                                            hits += 1
                                else:
                                    p.text = p.text.replace(find_s, repl_s)
                                    hits += 1
                                modified_slides.add(s_i)
                    if sh.has_table:
                        for row in sh.table.rows:
                            for cell in row.cells:
                                if find_s in cell.text:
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
                old_pic = next((s for s in sl.shapes if s.shape_type == 13), None)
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

        elif action == "add_citation_strip":
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                sw_in = prs.slide_width / 914400.0
                sh_in = prs.slide_height / 914400.0
                tb = sl.shapes.add_textbox(Inches(0.55), Inches(sh_in - 0.44), Inches(sw_in - 1.5), Inches(0.32))
                p = tb.text_frame.paragraphs[0]
                p.text = str(op.get("citation") or "")
                for r in p.runs:
                    r.font.name = "Arial"
                    r.font.size = Pt(10.0)
                    r.font.italic = True
                    r.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
                rec["slide_number"] = sn
                rec["after"] = p.text
                modified_slides.add(sn)

        elif action == "update_table_cell":
            sn = int(op.get("slide_number", 1))
            r_idx, c_idx = int(op.get("row", 0)), int(op.get("col", 0))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                tbl_sh = next((s for s in sl.shapes if s.has_table), None)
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
