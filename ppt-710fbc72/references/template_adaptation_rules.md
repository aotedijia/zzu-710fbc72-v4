# Academic PPT Template & Format Adaptation Standard

## 1. True Template Inheritance (Never Fake It)

A presentation is only genuinely adapted to a target `.pptx` template when ALL of the following hold on **100% of slides** (not just slides 1–3):
1. **Slide Master & Layouts**: Every slide is instantiated directly from `target_template.pptx`'s `prs.slide_layouts`, preserving its Slide Master, background graphics, institutional logos, footers, and slide numbers.
2. **Theme Colors (`a:clrScheme`)**: Table headers, callout borders, and emphasis accents inherit `dk1`, `dk2`, `accent1`, `accent2`, `accent3` from the target master's theme XML rather than hardcoding mismatched colors.
3. **Theme Fonts (`a:fontScheme`) + CJK Safety**: Latin headings/body inherit `majorFont`/`minorFont` (when installed) with automatic `fc-list` CJK fallback (`Noto Sans CJK SC` / `WenQuanYi Micro Hei` / `Microsoft YaHei`) so LibreOffice PDF exports never render tofu boxes.
4. **Placeholder Hygiene**: Unused empty body placeholders are removed so zero `"Click to add text"` ghost boxes appear; `FOOTER` / `SLIDE_NUMBER` / `DATE` placeholders remain intact and unobstructed.

## 2. Geometry Reflow Across Aspect Ratios (4:3 ↔ 16:9)

- Compute `safe_top` directly below the target layout's title placeholder (`title.top + title.height + 0.16 in`).
- Compute `safe_bottom` directly above the target layout's `FOOTER`/`SLIDE_NUMBER` band (`min(footer_tops) - 0.36 in`).
- Reflow content dynamically into `[0.55 in, slide_w - 0.55 in] × [safe_top, safe_bottom]`:
  - **Single Figure + Text**: 42% left bullets / 55% right figure (aspect-ratio locked via Pillow pixel dimensions; ≤ 8% distortion allowed).
  - **Multi-Figure (`figures[]`)**: 2–3 equal columns horizontally with independent captions + optional bottom bullets.
  - **Wide Tables**: Cap at ≤ 7 data rows per slide, adaptive 11–12.5 pt font, inheriting target master `dk2`/`accent1` header fill with WCAG contrast check (`>= 4.5:1`).

## 3. Batch Consistency & Verification Criteria

Audited automatically across ALL slides by `render_and_audit_pptx.py --template <target.pptx>`:
- `template_master_inheritance`: Output dimensions, Slide Master count, and `a:clrScheme` match target template; every slide layout belongs to the target master.
- `batch_consistency_check`: Content-slide title top coordinates stay aligned (`variance <= 0.35 in`), body font families stay uniform (`<= 2` families), and zero legacy slides remain unadapted.
- `wcag_color_contrast`: Explicit foreground text colors achieve legible contrast against their container fills (`>= 4.5:1` body, `>= 3.0:1` large titles).
- `image_aspect_ratio_check`: Zero stretched figures across the entire deck.
- `pdf_export_sanity` & `png_visual_sanity`: LibreOffice PDF page count equals PPTX slide count with selectable text and zero blank/clipped slides.
