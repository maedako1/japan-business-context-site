from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.util import Pt


@dataclass(frozen=True)
class SlideSpec:
    title: str
    bullets: list[str]
    icon: str | None = None
    note: str | None = None


TEMPLATE = Path("20251203_RRDJ_ACT_OPEX_v4.pptx")
OUTPUT = Path("Japan_Business_Context_Briefing_Aptos.pptx")
OUTPUT_V2 = Path("Japan_Business_Context_Briefing_Aptos_icons.pptx")


APTOS = "Aptos"

NAVY = RGBColor(0x0C, 0x1F, 0x33)
MIST = RGBColor(0xEE, 0xF1, 0xF6)
LINE = RGBColor(0xD8, 0xDE, 0xE8)
ACCENT = RGBColor(0xB4, 0x35, 0x3A)


def _set_run_font(run, *, size_pt: int, bold: bool | None = None, color: RGBColor | None = None) -> None:
    run.font.name = APTOS
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color


def _set_shape_text(
    shape,
    *,
    text: str,
    size_pt: int,
    bold: bool | None = None,
    color: RGBColor | None = None,
) -> None:
    if not shape.has_text_frame:
        return
    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    _set_run_font(run, size_pt=size_pt, bold=bold, color=color)


def _set_bullets(shape, *, bullets: list[str], size_pt: int) -> None:
    if not shape.has_text_frame:
        return
    tf = shape.text_frame
    tf.clear()
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = b
        p.level = 0
        # Apply font to the paragraph's first run (python-pptx creates runs on-demand)
        if not p.runs:
            run = p.add_run()
            run.text = ""
        for run in p.runs:
            _set_run_font(run, size_pt=size_pt, bold=None, color=None)


def _delete_all_slides(prs: Presentation) -> None:
    # python-pptx doesn't have a public API for deletion; this is the standard safe hack.
    sldIdLst = prs.slides._sldIdLst  # noqa: SLF001
    for sldId in list(sldIdLst):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)


def _add_icon_badge(slide, *, glyph: str, accent: bool) -> None:
    """
    Recreate the site's "icon-box": a small rounded square with a single glyph inside.
    Using a glyph keeps everything vector, editable, and Aptos-only (no image deps).
    """
    left = Pt(24)  # ~0.33in
    top = Pt(82)   # sits under the title area in the template
    size = Pt(36)

    box = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        left,
        top,
        size,
        size,
    )
    box.fill.solid()
    box.fill.fore_color.rgb = MIST
    box.line.color.rgb = LINE
    box.line.width = Pt(1)

    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = 1  # center
    run = p.add_run()
    run.text = glyph
    _set_run_font(run, size_pt=18, bold=True, color=(ACCENT if accent else NAVY))
    tf.margin_left = Pt(0)
    tf.margin_right = Pt(0)
    tf.margin_top = Pt(6)
    tf.margin_bottom = Pt(0)

    # Thin accent bar (optional) to echo the site's section numbering vibe.
    bar = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Pt(24),
        Pt(70),
        Pt(2),
        Pt(60),
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = ACCENT if accent else NAVY
    bar.line.fill.background()


def main() -> None:
    if not TEMPLATE.exists():
        raise SystemExit(f"Template not found: {TEMPLATE}")

    prs = Presentation(str(TEMPLATE))
    _delete_all_slides(prs)

    # Layout mapping (from template inspection):
    # 0: title slide with subtitle placeholders
    # 5: title and content
    title_layout = prs.slide_layouts[0]
    content_layout = prs.slide_layouts[5]

    slides: list[SlideSpec] = [
        SlideSpec(
            title="Japan Business Context",
            bullets=[
                "5–10 min executive briefing (CFO lens)",
                "Mature market + new inflation after long deflation",
                "Three anchors: stability, cash, align-first decisions",
            ],
            icon=None,
        ),
        SlideSpec(
            title="01 Environment (what matters)",
            bullets=[
                "Mature, slow-moving demand: execution beats macro bets",
                "Inflation is new: costs rise before price acceptance",
                "Trust/quality bar is high: failures are expensive and slow to repair",
                "Controls are strong: exceptions and new bets take time",
            ],
            icon="↗",
        ),
        SlideSpec(
            title="02 Decisions (how Japan says “yes”)",
            bullets=[
                "Nemawashi first: align stakeholders off-line",
                "Ringi is formal approval of pre-agreed direction",
                "Silence often means “alignment still in progress”",
                "Finance helps by providing facts + scenarios early",
            ],
            icon="◎",
        ),
        SlideSpec(
            title="03 Finance & Ops (5 practical angles)",
            bullets=[
                "Cash & collections: DSO culture drives working capital",
                "Pricing: list vs discounts vs tenure; inflation ≠ margin recovery",
                "FX & imports: hedge / IC rules needed for predictability",
                "Evidence & audits: documentation depth is non-negotiable",
                "Capex & forecast: staged gates + scenario bridges beat single points",
            ],
            icon="¥",
        ),
        SlideSpec(
            title="04 Role of Japan Finance",
            bullets=[
                "Translator between HQ governance and local execution",
                "Make trade-offs visible before Ringi queues",
                "Flag cash/credit/customs/tax risks early to keep options open",
            ],
            icon="↔",
        ),
        SlideSpec(
            title="05 HQ ↔ Japan friction (and fix)",
            bullets=[
                "Mismatch is timing + transparency, not intent",
                "Fix: weekly facts (cash + milestones), agreed escalation triggers, explicit RACI",
            ],
            icon="!",
        ),
        SlideSpec(
            title="Takeaways (4 lines)",
            bullets=[
                "Rhythm: front-load alignment; own a realistic timeline",
                "Trust: reduces quality/price dispute cost; complements discipline",
                "Horizon: relationships pay back over years; avoid only quarterly KPIs",
                "Leadership: empower local leads; keep a Board-ready narrative",
            ],
            icon="✓",
        ),
    ]

    # Font sizing (big on purpose)
    title_pt = 44
    subtitle_pt = 24
    body_pt = 28

    for idx, spec in enumerate(slides):
        layout = title_layout if idx == 0 else content_layout
        slide = prs.slides.add_slide(layout)

        # Title placeholder usually index 0 in placeholders collection
        if slide.shapes.title is not None:
            _set_shape_text(slide.shapes.title, text=spec.title, size_pt=title_pt, bold=True)

        # On title slide, use the first body placeholder as "subtitle" and add 2 more lines as bullets.
        if idx == 0:
            body_ph = None
            for shp in slide.shapes:
                if getattr(shp, "is_placeholder", False) and shp.placeholder_format.type == 7:  # subtitle
                    body_ph = shp
                    break
            if body_ph is None:
                # fallback: first available text placeholder that isn't the title
                for shp in slide.shapes:
                    if shp.has_text_frame and shp is not slide.shapes.title:
                        body_ph = shp
                        break
            if body_ph is not None:
                # Put bullets as short subtitle lines
                _set_bullets(body_ph, bullets=spec.bullets, size_pt=subtitle_pt)
            continue

        if spec.icon:
            _add_icon_badge(slide, glyph=spec.icon, accent=True)

        # Content placeholder: prefer BODY placeholder type 13
        body = None
        for shp in slide.shapes:
            if getattr(shp, "is_placeholder", False) and int(shp.placeholder_format.type) == 13:
                body = shp
                break
        if body is None:
            # fallback: any non-title text frame
            for shp in slide.shapes:
                if shp.has_text_frame and shp is not slide.shapes.title:
                    body = shp
                    break

        if body is not None:
            _set_bullets(body, bullets=spec.bullets, size_pt=body_pt)

    # Make sure default theme fonts don't override runs (runs are set explicitly above).
    # If the previous output is open in PowerPoint, Windows locks the file.
    # Write a new file name to avoid permission errors.
    out = OUTPUT_V2
    prs.save(str(out))
    print(f"Written: {out}")


if __name__ == "__main__":
    main()

