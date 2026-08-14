#!/usr/bin/env python3
"""Generate Mini CV / Resumo Profissional PPTX — Flow Executive Finders layout.

Uses the EXACT bullet shape (custom FREEFORM diamond) and the EXACT measurements
from the official Flow template (Mini CV PPT.pptx). Each item gets its own
small textbox + its own bullet shape positioned absolutely, so text never gets
out of sync with bullets.

  Slide:     900x600pt (12.5" x 8.333")
  Avatar:    (15, 7.5) 52.5pt
  Name:      (75.5, 23.8) Fira Sans Bold 15pt #666
  LinkedIn:  12pt PNG icon next to name
  Logo:      (831, 19.9) PNG 54x24pt (right-aligned)
  Sections:  Fira Sans Bold 10.5pt #666, divider line beneath (#D0D0D0)
  Body:      Fira Sans 9pt #666
  Bullets:   4.5pt freeform diamond (template path) color #666666
"""
from __future__ import annotations
import argparse, copy, json
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

SKILL_DIR = Path(__file__).resolve().parent.parent
DEFAULT_LOGO = SKILL_DIR / "assets" / "flow_logo.png"
LINKEDIN_ICON = SKILL_DIR / "assets" / "linkedin_icon.png"

SLIDE_W_IN = 12.5
SLIDE_H_IN = 8.333

FONT_NAME = "Fira Sans"
TEXT_GRAY = RGBColor(0x66, 0x66, 0x66)
RULE_GRAY = RGBColor(0xD0, 0xD0, 0xD0)
BULLET_GRAY = RGBColor(0x66, 0x66, 0x66)
AVATAR_BG = RGBColor(0xE5, 0xE7, 0xEB)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

NAME_FONT = 15
SECTION_FONT = 10.5
BODY_FONT = 9
LINE_HEIGHT_PT = 16.5

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def pt_to_in(pt): return pt / 72.0


def initials(name):
    parts = [p for p in name.split() if p]
    if not parts: return "?"
    if len(parts) == 1: return parts[0][:2].upper()
    return (parts[0][0] + parts[-1][0]).upper()


def edu_text(item):
    degree = (item.get("degree") or "").strip()
    course = (item.get("course") or "").strip() or None
    institution = (item.get("institution") or "").strip()
    parts = [p for p in [degree, course, institution] if p]
    return " - ".join(parts), (item.get("years") or "").strip()


def _count_lines(comp):
    return 1 + len(comp.get("positions") or [])


def _split_two(items):
    if not items: return [], []
    total = sum(_count_lines(c) for c in items)
    target = total / 2
    left, right, running = [], [], 0
    for c in items:
        if running < target:
            left.append(c); running += _count_lines(c)
        else:
            right.append(c)
    return left, right


def add_run(p, text, *, bold=False, size=BODY_FONT, color=TEXT_GRAY):
    r = p.add_run()
    r.text = text
    r.font.bold = bold
    r.font.size = Pt(size)
    r.font.color.rgb = color
    r.font.name = FONT_NAME
    return r


def add_textbox(slide, left_pt, top_pt, width_pt, height_pt):
    box = slide.shapes.add_textbox(
        Inches(pt_to_in(left_pt)), Inches(pt_to_in(top_pt)),
        Inches(pt_to_in(width_pt)), Inches(pt_to_in(height_pt))
    )
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    return box, tf


# Diamond bullet path extracted directly from the template's FREEFORM shape.
# 57150 EMU = 4.5pt — gives an asymmetrical lozenge that matches Flow's brand.
BULLET_PATH_XML = """<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>
  <a:rect l="l" t="t" r="r" b="b"/>
  <a:pathLst>
    <a:path w="57150" h="57150">
      <a:moveTo><a:pt x="32364" y="57145"/></a:moveTo>
      <a:lnTo><a:pt x="24785" y="57145"/></a:lnTo>
      <a:lnTo><a:pt x="21140" y="56419"/></a:lnTo>
      <a:lnTo><a:pt x="0" y="32361"/></a:lnTo>
      <a:lnTo><a:pt x="0" y="24785"/></a:lnTo>
      <a:lnTo><a:pt x="24785" y="0"/></a:lnTo>
      <a:lnTo><a:pt x="32364" y="0"/></a:lnTo>
      <a:lnTo><a:pt x="57150" y="28574"/></a:lnTo>
      <a:lnTo><a:pt x="57149" y="32361"/></a:lnTo>
      <a:lnTo><a:pt x="32364" y="57145"/></a:lnTo>
      <a:close/>
    </a:path>
  </a:pathLst>
</a:custGeom>"""


def add_bullet(slide, x_pt, y_pt):
    """Add a diamond bullet (FREEFORM) at given pt position, matching template."""
    a = NS_A; p = NS_P
    spTree = slide.shapes._spTree
    # Build the <p:sp> XML for a freeform bullet
    sp_xml = f"""<p:sp xmlns:p="{p}" xmlns:a="{a}">
  <p:nvSpPr>
    <p:cNvPr id="9999" name="bullet"/>
    <p:cNvSpPr/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm>
      <a:off x="{int(x_pt*12700)}" y="{int(y_pt*12700)}"/>
      <a:ext cx="57150" cy="57150"/>
    </a:xfrm>
    {BULLET_PATH_XML}
    <a:solidFill><a:srgbClr val="666666"/></a:solidFill>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
  <p:txBody>
    <a:bodyPr/>
    <a:lstStyle/>
    <a:p/>
  </p:txBody>
</p:sp>"""
    sp = etree.fromstring(sp_xml)
    spTree.append(sp)


def _circular_photo(photo_path):
    """Center-crop the photo to a square and apply a circular alpha mask.

    Returns the path of a temporary RGBA PNG. This guarantees the avatar is
    round in ANY viewer (PowerPoint, LibreOffice, Google Slides, Keynote),
    instead of relying on shape-crop features that some renderers ignore.
    Falls back to the original file if Pillow is unavailable.
    """
    try:
        from PIL import Image, ImageDraw, ImageOps
    except ImportError:
        return str(photo_path)
    import tempfile
    img = Image.open(photo_path)
    img = ImageOps.exif_transpose(img).convert("RGBA")
    # Center-crop to square (also fixes distortion of non-square photos)
    side = min(img.size)
    left = (img.width - side) // 2
    top = (img.height - side) // 2
    img = img.crop((left, top, left + side, top + side))
    # Circular mask, supersampled 4x for a smooth anti-aliased edge
    ss = side * 4
    mask = Image.new("L", (ss, ss), 0)
    ImageDraw.Draw(mask).ellipse((0, 0, ss - 1, ss - 1), fill=255)
    mask = mask.resize((side, side), Image.LANCZOS)
    img.putalpha(mask)
    tmp = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
    img.save(tmp.name, "PNG")
    return tmp.name


def add_avatar(slide, person, left_pt, top_pt, size_pt):
    photo = person.get("photo_path")
    if photo and Path(photo).expanduser().exists():
        slide.shapes.add_picture(
            _circular_photo(Path(photo).expanduser()),
            Inches(pt_to_in(left_pt)), Inches(pt_to_in(top_pt)),
            Inches(pt_to_in(size_pt)), Inches(pt_to_in(size_pt))
        )
        return
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL,
        Inches(pt_to_in(left_pt)), Inches(pt_to_in(top_pt)),
        Inches(pt_to_in(size_pt)), Inches(pt_to_in(size_pt))
    )
    shape.fill.solid(); shape.fill.fore_color.rgb = AVATAR_BG
    shape.line.fill.background()
    tf = shape.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    add_run(p, initials(person.get("name", "?")), bold=True, size=20, color=WHITE)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE


def _add_hyperlink_to_picture(pic_shape, url):
    """Attach a click-action hyperlink to a picture shape via XML manipulation,
    so the LinkedIn icon becomes clickable in PowerPoint."""
    if not url:
        return
    a = NS_A
    # Normalize URL — ensure scheme
    if not url.startswith("http"):
        url = "https://" + url.lstrip("/")
    # python-pptx Picture has .click_action — use it
    try:
        pic_shape.click_action.hyperlink.address = url
    except Exception:
        # Fallback: manipulate XML directly
        nvSpPr = pic_shape._element.find(f"{{http://schemas.openxmlformats.org/presentationml/2006/main}}nvPicPr")
        if nvSpPr is None:
            nvSpPr = pic_shape._element.find(f"{{http://schemas.openxmlformats.org/presentationml/2006/main}}nvSpPr")
        if nvSpPr is None:
            return
        cNvPr = nvSpPr.find(f"{{http://schemas.openxmlformats.org/presentationml/2006/main}}cNvPr")
        if cNvPr is None:
            return
        slide_part = pic_shape._parent.part
        rId = slide_part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
        from pptx.oxml.ns import qn
        hlinkClick = etree.SubElement(cNvPr, f"{{{a}}}hlinkClick")
        hlinkClick.set(qn("r:id"), rId)


def add_linkedin_icon(slide, left_pt, top_pt, size_pt=12.0, url=None):
    if LINKEDIN_ICON.exists():
        pic = slide.shapes.add_picture(
            str(LINKEDIN_ICON),
            Inches(pt_to_in(left_pt)), Inches(pt_to_in(top_pt)),
            Inches(pt_to_in(size_pt)), Inches(pt_to_in(size_pt))
        )
        if url:
            _add_hyperlink_to_picture(pic, url)


def add_logo(slide, logo_path, right_pt, top_pt, height_pt=24.0):
    if logo_path and Path(logo_path).expanduser().exists():
        pic = slide.shapes.add_picture(
            str(Path(logo_path).expanduser()),
            Inches(0), Inches(pt_to_in(top_pt)),
            height=Inches(pt_to_in(height_pt))
        )
        pic.left = Inches(pt_to_in(right_pt)) - pic.width


def add_horizontal_rule(slide, left_pt, top_pt, width_pt, thickness_pt=0.6):
    """Draw the divider line as a thin filled rectangle — no connector and no
    shadow/effects, so it renders as a clean solid line in both PowerPoint
    and LibreOffice."""
    from pptx.enum.shapes import MSO_SHAPE as _MS
    rect = slide.shapes.add_shape(
        _MS.RECTANGLE,
        Inches(pt_to_in(left_pt)), Inches(pt_to_in(top_pt)),
        Inches(pt_to_in(width_pt)), Inches(pt_to_in(thickness_pt))
    )
    rect.fill.solid()
    rect.fill.fore_color.rgb = RULE_GRAY
    rect.line.fill.background()
    # Strip any shadow/glow/effects added by the default rectangle style
    spPr = rect._element.find(f"{{{NS_P}}}spPr")
    if spPr is not None:
        # remove existing effectLst if any
        for el in spPr.findall(f"{{{NS_A}}}effectLst"):
            spPr.remove(el)
        # add empty effectLst to explicitly say "no effects"
        effect = etree.SubElement(spPr, f"{{{NS_A}}}effectLst")
    return rect


def build_person_slide(prs, person, logo_path):
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)

    # Avatar
    add_avatar(slide, person, left_pt=15.0, top_pt=7.5, size_pt=52.5)

    # Name + LinkedIn
    name = person.get("name", "")
    _, name_tf = add_textbox(slide, 75.5, 23.8, 400, 19.2)
    p = name_tf.paragraphs[0]
    add_run(p, name, bold=True, size=NAME_FONT)
    # Approximate name width: Fira Sans Bold 15pt ~ 8pt/char
    estimated_name_end = 75.5 + max(45, 8.6 * len(name))
    add_linkedin_icon(slide, estimated_name_end + 8, 26.0, size_pt=12.0, url=person.get('linkedin_url'))

    # Logo
    add_logo(slide, logo_path, right_pt=885.0, top_pt=19.9, height_pt=24.0)

    # --- Education section ---
    edu_title_y = 67.2
    _, tf = add_textbox(slide, 15.0, edu_title_y, 870, 14)
    p = tf.paragraphs[0]
    add_run(p, "Formação Acadêmica", bold=True, size=SECTION_FONT)
    edu_rule_y = 85.5
    add_horizontal_rule(slide, 15.0, edu_rule_y, 870)

    edu_items = person.get("education") or []
    item_y = 89.0  # first bullet/text top
    for it in edu_items:
        # Bullet at the same Y as the text's optical center
        add_bullet(slide, x_pt=16.5, y_pt=item_y + 4.5)
        _, tf = add_textbox(slide, 30, item_y, 855, LINE_HEIGHT_PT)
        p = tf.paragraphs[0]
        bold, years = edu_text(it)
        add_run(p, bold, bold=True, size=BODY_FONT)
        if years:
            add_run(p, " (" + years + ")", bold=False, size=BODY_FONT)
        item_y += LINE_HEIGHT_PT

    # --- Experience section ---
    exp_title_y = item_y + 6.0
    _, tf = add_textbox(slide, 15.0, exp_title_y, 870, 14)
    p = tf.paragraphs[0]
    add_run(p, "Experiência Profissional", bold=True, size=SECTION_FONT)
    exp_rule_y = exp_title_y + 14.5
    add_horizontal_rule(slide, 15.0, exp_rule_y, 870)

    exp_items = person.get("experience") or []
    left_items, right_items = _split_two(exp_items)
    col_first_y = exp_rule_y + 4.5

    def render_column(items, bullet_x, text_x, text_w):
        y = col_first_y
        first = True
        for comp in items:
            if not first:
                y += 4.5  # extra gap between companies
            first = False
            add_bullet(slide, x_pt=bullet_x, y_pt=y + 4.5)
            _, tf = add_textbox(slide, text_x, y, text_w, LINE_HEIGHT_PT)
            p = tf.paragraphs[0]
            company = (comp.get("company") or "").strip()
            years = (comp.get("years") or "").strip()
            add_run(p, company, bold=True, size=BODY_FONT)
            if years:
                add_run(p, " (" + years + ")", bold=False, size=BODY_FONT)
            y += LINE_HEIGHT_PT
            for pos in (comp.get("positions") or []):
                add_bullet(slide, x_pt=bullet_x, y_pt=y + 4.5)
                _, tf = add_textbox(slide, text_x, y, text_w, LINE_HEIGHT_PT)
                p = tf.paragraphs[0]
                title = (pos.get("title") or "").strip()
                py = (pos.get("years") or "").strip()
                text = title + (" (" + py + ")" if py else "")
                add_run(p, text, bold=False, size=BODY_FONT)
                y += LINE_HEIGHT_PT

    render_column(left_items, bullet_x=18.7, text_x=31.2, text_w=420)
    render_column(right_items, bullet_x=453.0, text_x=465.5, text_w=420)


def build_logo_slide(prs, logo_path):
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)
    p = logo_path if (logo_path and Path(logo_path).expanduser().exists()) else (str(DEFAULT_LOGO) if DEFAULT_LOGO.exists() else None)
    if p:
        pic = slide.shapes.add_picture(p, Inches(0), Inches(0), height=Inches(1.4))
        pic.left = (prs.slide_width - pic.width) // 2
        pic.top = (prs.slide_height - pic.height) // 2


def safe_filename(name):
    return "".join(c for c in name if c.isalnum() or c in " -_").strip() or "person"


def resolve_logo(data):
    user_logo = data.get("logo_path")
    if user_logo and Path(user_logo).expanduser().exists():
        return user_logo
    if DEFAULT_LOGO.exists():
        return str(DEFAULT_LOGO)
    return None


def build_pptx(people, logo_path):
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W_IN)
    prs.slide_height = Inches(SLIDE_H_IN)
    for person in people:
        build_person_slide(prs, person, logo_path)
    build_logo_slide(prs, logo_path)
    return prs


def generate(data_path, output, output_dir, split):
    data = json.loads(Path(data_path).read_text(encoding="utf-8"))
    people = data.get("people") or []
    if not people: raise SystemExit("No 'people' in data JSON.")
    logo_path = resolve_logo(data)
    written = []
    if split:
        out_dir = Path(output_dir or ".")
        out_dir.mkdir(parents=True, exist_ok=True)
        for person in people:
            prs = build_pptx([person], logo_path)
            target = out_dir / ("Resumo Profissional - " + safe_filename(person.get("name", "person")) + ".pptx")
            prs.save(str(target))
            written.append(str(target))
    else:
        target = Path(output) if output else Path(output_dir or ".") / "Resumo Profissional.pptx"
        target.parent.mkdir(parents=True, exist_ok=True)
        prs = build_pptx(people, logo_path)
        prs.save(str(target))
        written.append(str(target))
    return written


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data", required=True)
    ap.add_argument("--output")
    ap.add_argument("--output-dir")
    ap.add_argument("--split", action="store_true")
    args = ap.parse_args()
    for f in generate(args.data, args.output, args.output_dir, args.split):
        print(f)


if __name__ == "__main__":
    main()
