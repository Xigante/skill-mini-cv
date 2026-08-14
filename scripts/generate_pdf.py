#!/usr/bin/env python3
"""Generate Mini CV / Resumo Profissional PDF — Flow Executive Finders layout.

Layout coordinates taken directly from the official Flow PPT template
(Mini CV PPT.pptx). All sizes are in pt on a 900x600 landscape page.

  Avatar     (15, 7.5)    52.5x52.5
  Name       (75.5, 23.8) Fira Sans Bold 15pt
  LinkedIn   12pt right of name (template uses (195.8, 24.8) for "Luciane Effting")
  Logo       (831, 19.9)  54x24pt (right-aligned at x=885)
  Edu title  (14, 67.2)   Fira Sans Bold 10.5pt
  Edu rule   y=85.5       870pt wide #d1d1d1
  Edu items  start at y~93, bullets at x=16.5, text at x=30, line height 16.5pt
  Exp title  computed (after edu items)
  Exp rule   immediately under title
  Exp left   bullets at x=18.7, text at x=31.2
  Exp right  bullets at x=453,  text at x=465.5
  Bullets    4.5x4.5pt filled gray circles
  Colors     text #666666, rule #d1d1d1
"""
from __future__ import annotations
import argparse, base64, html as html_lib, json
from pathlib import Path
from weasyprint import HTML

SKILL_DIR = Path(__file__).resolve().parent.parent
DEFAULT_LOGO = SKILL_DIR / "assets" / "flow_logo.png"
LINKEDIN_ICON = SKILL_DIR / "assets" / "linkedin_icon.png"


def file_data_uri(path):
    if not path: return None
    p = Path(path).expanduser()
    if not p.exists(): return None
    ext = p.suffix.lower().lstrip(".")
    mime = {"png":"image/png","jpg":"image/jpeg","jpeg":"image/jpeg",
            "gif":"image/gif","svg":"image/svg+xml","webp":"image/webp"}.get(ext, "application/octet-stream")
    data = base64.b64encode(p.read_bytes()).decode("ascii")
    return "data:" + mime + ";base64," + data


def initials(name):
    parts = [p for p in name.split() if p]
    if not parts: return "?"
    if len(parts) == 1: return parts[0][:2].upper()
    return (parts[0][0] + parts[-1][0]).upper()


def edu_label(item):
    degree = (item.get("degree") or "").strip()
    course = (item.get("course") or "").strip() or None
    institution = (item.get("institution") or "").strip()
    parts = [p for p in [degree, course, institution] if p]
    return " - ".join(parts), (item.get("years") or "").strip()


def _count_lines(comp):
    return 1 + len(comp.get("positions") or [])


def _split_into_two_columns(items):
    """Match the original Flow split: keep filling left column until cumulative
    lines reach half of total, then send the remainder to the right column."""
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


def render_edu_item(item, top_pt):
    """Render a single education item as absolutely-positioned bullet+text."""
    bold, years = edu_label(item)
    years_part = ' <span class="muted">(' + html_lib.escape(years) + ')</span>' if years else ""
    return (
        '<div class="bullet" style="top:' + str(top_pt + 5.5) + 'pt; left: 16.5pt;">' + BULLET_SVG + '</div>'
        '<div class="item" style="top:' + str(top_pt) + 'pt; left: 30pt; right: 30pt;">'
        '<span class="b">' + html_lib.escape(bold) + '</span>' + years_part +
        '</div>'
    )


def render_exp_column(items, bullet_x, text_x, text_right, start_top_pt, line_height=16.5):
    """Render an experience column. Returns the HTML and the final y."""
    parts = []
    y = start_top_pt
    first_company = True
    for comp in items:
        if not first_company:
            y += 4.5  # extra gap before each new company (template-matched)
        first_company = False
        # Company header
        company = (comp.get("company") or "").strip()
        years = (comp.get("years") or "").strip()
        yp = ' <span class="muted">(' + html_lib.escape(years) + ')</span>' if years else ""
        parts.append(
            '<div class="bullet" style="top:' + str(y + 5.5) + 'pt; left:' + str(bullet_x) + 'pt;">' + BULLET_SVG + '</div>'
            '<div class="item" style="top:' + str(y) + 'pt; left:' + str(text_x) + 'pt; right:' + str(900 - text_right) + 'pt;">'
            '<span class="b">' + html_lib.escape(company) + '</span>' + yp +
            '</div>'
        )
        y += line_height
        for pos in (comp.get("positions") or []):
            title = (pos.get("title") or "").strip()
            py = (pos.get("years") or "").strip()
            pyp = ' (' + html_lib.escape(py) + ')' if py else ""
            parts.append(
                '<div class="bullet" style="top:' + str(y + 5.5) + 'pt; left:' + str(bullet_x) + 'pt;">' + BULLET_SVG + '</div>'
                '<div class="item" style="top:' + str(y) + 'pt; left:' + str(text_x) + 'pt; right:' + str(900 - text_right) + 'pt;">' +
                html_lib.escape(title) + pyp +
                '</div>'
            )
            y += line_height
    return "".join(parts), y


BULLET_SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 57150 57150" width="4.5pt" height="4.5pt" preserveAspectRatio="none"><path fill="#666666" d="M 32364 57145 L 24785 57145 L 21140 56419 L 0 32361 L 0 24785 L 24785 0 L 32364 0 L 57150 28574 L 57149 32361 Z"/></svg>'


CSS_TEMPLATE = """
@page { size: 900pt 600pt; margin: 0; }
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; }
body {
    font-family: "Fira Sans", "Open Sans", "Segoe UI", "Helvetica Neue", Arial, sans-serif;
    color: #666666;
    font-size: 9pt;
    line-height: 1.4;
}
.page {
    width: 900pt;
    height: 600pt;
    position: relative;
    page-break-after: always;
}
.page:last-child { page-break-after: auto; }

.avatar {
    position: absolute;
    left: 15pt; top: 7.5pt;
    width: 52.5pt; height: 52.5pt;
    border-radius: 50%;
    background: #e5e7eb;
    color: #ffffff;
    font-weight: 700;
    font-size: 20pt;
    display: flex;
    align-items: center;
    justify-content: center;
    overflow: hidden;
}
.avatar img { width: 100%; height: 100%; object-fit: cover; }

.name {
    position: absolute;
    left: 75.5pt; top: 23.8pt;
    font-size: 15pt;
    font-weight: 700;
    color: #666666;
    white-space: nowrap;
}
.linkedin {
    position: absolute;
    top: 26pt;
    width: 12pt; height: 12pt;
}
.linkedin img { width: 12pt; height: 12pt; }

.logo {
    position: absolute;
    top: 19.9pt;
    right: 15pt;
}
.logo img { height: 24pt; width: auto; max-width: 80pt; }

.section-title {
    position: absolute;
    left: 14pt;
    font-size: 10.5pt;
    font-weight: 700;
    color: #666666;
    line-height: 1;
}
.section-title.edu { top: 67.2pt; }

.rule {
    position: absolute;
    left: 15pt;
    width: 870pt;
    height: 0.7pt;
    background: #d1d1d1;
}
.rule.edu { top: 85.5pt; }

.bullet {
    position: absolute;
    width: 4.5pt;
    height: 4.5pt;
}
.item {
    position: absolute;
    height: 14pt;
    line-height: 1.4;
    overflow: visible;
}
.b { font-weight: 700; }
.muted { font-weight: 400; }

.logo-only {
    width: 900pt;
    height: 600pt;
    display: flex;
    align-items: center;
    justify-content: center;
}
.logo-only img { height: 100pt; width: auto; }
"""


def render_person_page(person, logo_data, linkedin_data):
    name = person.get("name", "")
    photo = file_data_uri(person.get("photo_path"))
    if photo:
        avatar = '<div class="avatar"><img src="' + photo + '"/></div>'
    else:
        avatar = '<div class="avatar">' + html_lib.escape(initials(name)) + '</div>'

    # LinkedIn position — estimate name end based on character count
    # Fira Sans Bold 15pt averages ~9.2pt/char
    estimated_name_end = 75.5 + max(45, 9.2 * len(name))
    linkedin_left = estimated_name_end + 6
    linkedin_url = (person.get("linkedin_url") or "").strip()
    if linkedin_data:
        icon_inner = '<img src="' + linkedin_data + '"/>'
        if linkedin_url:
            # Normalize URL: ensure it has a scheme so PDF readers open it correctly
            href = linkedin_url
            if not href.startswith("http"):
                href = "https://" + href.lstrip("/")
            icon_inner = '<a href="' + html_lib.escape(href, quote=True) + '">' + icon_inner + '</a>'
        linkedin_html = (
            '<div class="linkedin" style="left:' + str(linkedin_left) + 'pt;">'
            + icon_inner + '</div>'
        )
    else:
        linkedin_html = ""

    logo_html = '<div class="logo"><img src="' + logo_data + '"/></div>' if logo_data else ""

    edu_items = person.get("education") or []
    edu_start = 93.0
    edu_lh = 16.5
    edu_html = "".join(render_edu_item(it, edu_start + i * edu_lh) for i, it in enumerate(edu_items))
    edu_end = edu_start + len(edu_items) * edu_lh

    # Experience section
    exp_title_top = edu_end + 8.0
    exp_rule_top = exp_title_top + 14.5
    exp_items_top = exp_rule_top + 8.0

    left_items, right_items = _split_into_two_columns(person.get("experience") or [])
    left_html, _ = render_exp_column(left_items, bullet_x=18.7, text_x=31.2, text_right=435, start_top_pt=exp_items_top)
    right_html, _ = render_exp_column(right_items, bullet_x=453.0, text_x=465.5, text_right=885, start_top_pt=exp_items_top)

    return (
        '<div class="page">'
        + avatar +
        '<div class="name">' + html_lib.escape(name) + '</div>'
        + linkedin_html
        + logo_html +
        '<div class="section-title edu">Formação Acadêmica</div>'
        '<div class="rule edu"></div>'
        + edu_html +
        '<div class="section-title" style="top:' + str(exp_title_top) + 'pt;">Experiência Profissional</div>'
        '<div class="rule" style="top:' + str(exp_rule_top) + 'pt;"></div>'
        + left_html + right_html +
        '</div>'
    )


def render_logo_page(logo_data):
    if logo_data:
        logo_html = '<img src="' + logo_data + '"/>'
    else:
        logo_html = ''
    return '<div class="logo-only">' + logo_html + '</div>'


def render_html(people, logo_data, linkedin_data, include_logo_page):
    pages = [render_person_page(p, logo_data, linkedin_data) for p in people]
    if include_logo_page:
        pages.append(render_logo_page(logo_data))
    return ('<!DOCTYPE html><html><head><meta charset="utf-8"><style>' + CSS_TEMPLATE +
            '</style></head><body>' + "".join(pages) + '</body></html>')


def safe_filename(name):
    return "".join(c for c in name if c.isalnum() or c in " -_").strip() or "person"


def resolve_logo(data):
    user_logo = data.get("logo_path")
    if user_logo and Path(user_logo).expanduser().exists():
        return file_data_uri(user_logo)
    if DEFAULT_LOGO.exists():
        return file_data_uri(str(DEFAULT_LOGO))
    return None


def resolve_linkedin_icon():
    if LINKEDIN_ICON.exists():
        return file_data_uri(str(LINKEDIN_ICON))
    return None


def generate(data_path, output, output_dir, split):
    data = json.loads(Path(data_path).read_text(encoding="utf-8"))
    people = data.get("people") or []
    if not people: raise SystemExit("No 'people' in data JSON.")
    logo_data = resolve_logo(data)
    linkedin_data = resolve_linkedin_icon()
    written = []
    if split:
        out_dir = Path(output_dir or ".")
        out_dir.mkdir(parents=True, exist_ok=True)
        for person in people:
            html = render_html([person], logo_data, linkedin_data, include_logo_page=True)
            target = out_dir / ("Resumo Profissional - " + safe_filename(person.get("name", "person")) + ".pdf")
            HTML(string=html).write_pdf(str(target))
            written.append(str(target))
    else:
        target = Path(output) if output else Path(output_dir or ".") / "Resumo Profissional.pdf"
        target.parent.mkdir(parents=True, exist_ok=True)
        html = render_html(people, logo_data, linkedin_data, include_logo_page=True)
        HTML(string=html).write_pdf(str(target))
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
