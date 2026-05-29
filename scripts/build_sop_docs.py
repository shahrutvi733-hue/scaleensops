"""
Build polished Word (.docx) and PDF versions of any Scaleen SOP markdown file.

Usage:
    python3 scripts/build_sop_docs.py docs/services/performance-marketing.md

Output (same folder as source):
    Scaleen-Performance-Marketing-SOP-v1.0.docx
    Scaleen-Performance-Marketing-SOP-v1.0.pdf

Requires: pandoc, python-docx, weasyprint, markdown
"""
from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
from pathlib import Path

import markdown as md_lib
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from weasyprint import CSS, HTML

# ---------------------------------------------------------------------------
# Brand palette (tasteful neutral; tweak when Scaleen brand guide is finalised)
# ---------------------------------------------------------------------------
BRAND = {
    "h1": RGBColor(0x0F, 0x17, 0x2A),  # slate-900
    "h2": RGBColor(0x0E, 0x74, 0x90),  # cyan-700 (accent)
    "h3": RGBColor(0x33, 0x41, 0x55),  # slate-700
    "h4": RGBColor(0x47, 0x55, 0x69),  # slate-600
    "body": RGBColor(0x1F, 0x29, 0x37),  # slate-800
}
BRAND_HEX = {
    "h1": "#0F172A",
    "h2": "#0E7490",
    "h3": "#334155",
    "h4": "#475569",
    "body": "#1F2937",
    "muted": "#64748B",
    "code_bg": "#F1F5F9",
    "border": "#CBD5E1",
    "accent_bg": "#F0FDFA",
}
BODY_FONT = "Calibri"
MONO_FONT = "Consolas"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def derive_output_name(src: Path) -> tuple[str, str]:
    """Return (filename_base, version_string) derived from the source markdown."""
    text = src.read_text(encoding="utf-8")
    title_match = re.search(r"^#\s+(.+)$", text, re.MULTILINE)
    title = title_match.group(1) if title_match else src.stem
    vmatch = re.search(r"v(\d+\.\d+)", title)
    version = f"v{vmatch.group(1)}" if vmatch else "v1.0"
    slug_words = re.split(r"[-_\s]+", src.stem)
    slug = "-".join(w.capitalize() for w in slug_words if w)
    return f"Scaleen-{slug}-SOP-{version}", version


# ---------------------------------------------------------------------------
# DOCX pipeline (pandoc -> python-docx polish)
# ---------------------------------------------------------------------------
def run_pandoc_to_docx(src: Path, out: Path) -> None:
    if not shutil.which("pandoc"):
        sys.exit("pandoc is not installed. Aborting.")
    subprocess.run(
        [
            "pandoc", str(src),
            "-f", "markdown",
            "-t", "docx",
            "--toc",
            "--toc-depth=2",
            "--highlight-style=tango",
            "-o", str(out),
        ],
        check=True,
    )


def set_run_font(run, *, name=BODY_FONT, size=None, color=None, bold=None):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), name)
    run.font.name = name
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    if bold is not None:
        run.font.bold = bold


def style_headings(doc: Document) -> None:
    style_specs = {
        "Heading 1": (22, BRAND["h1"], True),
        "Heading 2": (16, BRAND["h2"], True),
        "Heading 3": (13, BRAND["h3"], True),
        "Heading 4": (11, BRAND["h4"], True),
        "Title":     (28, BRAND["h1"], True),
    }
    for style in doc.styles:
        try:
            name = style.name
        except Exception:
            continue
        if name not in style_specs:
            continue
        size, color, bold = style_specs[name]
        try:
            font = style.font
            font.name = BODY_FONT
            font.size = Pt(size)
            font.color.rgb = color
            font.bold = bold
        except Exception:
            pass


def style_body(doc: Document) -> None:
    for style in doc.styles:
        try:
            if style.name == "Normal":
                style.font.name = BODY_FONT
                style.font.size = Pt(11)
                style.font.color.rgb = BRAND["body"]
                break
        except Exception:
            continue


def style_tables(doc: Document) -> None:
    for tbl in doc.tables:
        try:
            tbl.style = "Light Grid Accent 1"
        except (KeyError, ValueError):
            pass
        for row in tbl.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        set_run_font(run, size=10)


def insert_cover_page(doc: Document, *, title: str, subtitle: str,
                      version: str, classification: str) -> None:
    body = doc.element.body
    existing = list(body)
    sectPr = body.find(qn("w:sectPr"))
    for child in existing:
        if child.tag != qn("w:sectPr"):
            body.remove(child)

    def add(text, *, size, color, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER,
            space_before=0, space_after=10):
        p = doc.add_paragraph()
        p.alignment = align
        pf = p.paragraph_format
        pf.space_before = Pt(space_before)
        pf.space_after = Pt(space_after)
        run = p.add_run(text)
        set_run_font(run, size=size, color=color, bold=bold)
        return p

    for _ in range(5):
        doc.add_paragraph()
    add("SCALEEN", size=14, color=BRAND["h2"], bold=True, space_after=6)
    add(title, size=30, color=BRAND["h1"], bold=True, space_after=8)
    add(subtitle, size=14, color=BRAND["h3"], space_after=24)
    div = doc.add_paragraph()
    div.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run_font(div.add_run("— — —"), size=14, color=BRAND["h2"])
    for _ in range(7):
        doc.add_paragraph()
    add(f"Version: {version}", size=11, color=BRAND["h3"], space_after=4)
    add("Owner: Founder", size=11, color=BRAND["h3"], space_after=4)
    add("Last Reviewed: May 2026", size=11, color=BRAND["h3"], space_after=4)
    add(classification, size=10, color=BRAND["h4"], bold=True, space_after=24)

    # page break
    pb = doc.add_paragraph().add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    pb._element.append(br)

    for child in existing:
        if child.tag != qn("w:sectPr"):
            body.append(child)
    if sectPr is not None:
        body.append(sectPr)


def polish_docx(path: Path, *, title: str, version: str) -> None:
    doc = Document(path)
    style_body(doc)
    style_headings(doc)
    style_tables(doc)
    insert_cover_page(
        doc,
        title=title,
        subtitle="Internal Standard Operating Procedure",
        version=version,
        classification="INTERNAL — CONFIDENTIAL",
    )
    doc.save(path)


# ---------------------------------------------------------------------------
# PDF pipeline (markdown -> styled HTML -> WeasyPrint)
# ---------------------------------------------------------------------------
def pdf_css(version: str) -> str:
    return f"""
@page {{
    size: A4;
    margin: 22mm 18mm 22mm 18mm;
    @bottom-center {{
        content: "Scaleen — Performance Marketing SOP {version}  ·  page " counter(page) " / " counter(pages);
        font-family: {BODY_FONT}, Arial, sans-serif;
        font-size: 9pt;
        color: {BRAND_HEX['muted']};
    }}
}}
@page cover {{ margin: 0; @bottom-center {{ content: ""; }} }}

html {{
    font-family: {BODY_FONT}, "Segoe UI", Arial, sans-serif;
    font-size: 11pt;
    color: {BRAND_HEX['body']};
    line-height: 1.55;
}}
body {{ margin: 0; padding: 0; }}

.cover {{
    page: cover;
    height: 297mm;
    display: flex;
    flex-direction: column;
    justify-content: center;
    align-items: center;
    padding: 30mm;
    background: linear-gradient(180deg, #0F172A 0%, #0E7490 100%);
    color: white;
    text-align: center;
    page-break-after: always;
}}
.cover .brand {{ font-size: 14pt; letter-spacing: 6px; color: #E0F2FE; margin-bottom: 24px; font-weight: 600; }}
.cover h1 {{ font-size: 36pt; color: white; margin: 0 0 12px 0; line-height: 1.15; font-weight: 700; border: none; }}
.cover .subtitle {{ font-size: 14pt; color: #CBD5E1; margin-bottom: 60px; font-weight: 400; }}
.cover .meta {{
    font-size: 11pt; color: #E2E8F0; line-height: 1.9;
    border-top: 1px solid rgba(255,255,255,0.25); padding-top: 24px; width: 60%;
}}
.cover .meta strong {{ color: white; }}
.cover .classification {{ margin-top: 36px; font-size: 9pt; letter-spacing: 4px; color: #FDE68A; font-weight: 600; }}

h1 {{
    font-size: 22pt; color: {BRAND_HEX['h1']};
    margin-top: 18pt; margin-bottom: 6pt;
    padding-bottom: 4pt; border-bottom: 2px solid {BRAND_HEX['h2']};
    page-break-after: avoid;
}}
h2 {{ font-size: 16pt; color: {BRAND_HEX['h2']}; margin-top: 16pt; margin-bottom: 4pt; page-break-after: avoid; }}
h3 {{ font-size: 13pt; color: {BRAND_HEX['h3']}; margin-top: 12pt; margin-bottom: 3pt; page-break-after: avoid; }}
h4 {{ font-size: 11pt; color: {BRAND_HEX['h4']}; text-transform: uppercase; letter-spacing: 0.5px; margin-top: 10pt; margin-bottom: 2pt; }}

p {{ margin: 6pt 0; }}
strong {{ color: {BRAND_HEX['h1']}; }}

blockquote {{
    border-left: 4px solid {BRAND_HEX['h2']};
    background: {BRAND_HEX['accent_bg']};
    padding: 10pt 14pt; margin: 12pt 0;
    color: {BRAND_HEX['h3']}; font-size: 10.5pt;
}}
blockquote p {{ margin: 4pt 0; }}

ul, ol {{ margin: 6pt 0; padding-left: 22pt; }}
li {{ margin: 2pt 0; }}

code {{
    font-family: {MONO_FONT}, "Courier New", monospace;
    background: {BRAND_HEX['code_bg']};
    padding: 1pt 4pt; border-radius: 3px;
    font-size: 9.5pt; color: {BRAND_HEX['h1']};
}}
pre {{
    background: {BRAND_HEX['code_bg']};
    border-left: 3px solid {BRAND_HEX['h2']};
    padding: 10pt 12pt; border-radius: 4px;
    font-size: 9pt; line-height: 1.45;
    white-space: pre-wrap; overflow-wrap: break-word;
    page-break-inside: avoid;
}}
pre code {{ background: transparent; padding: 0; font-size: 9pt; }}

table {{
    border-collapse: collapse; width: 100%;
    margin: 10pt 0; font-size: 10pt;
    page-break-inside: avoid;
}}
th {{
    background: {BRAND_HEX['h1']}; color: white;
    padding: 6pt 8pt; text-align: left;
    font-weight: 600; border: 1px solid {BRAND_HEX['h1']};
}}
td {{
    padding: 5pt 8pt; border: 1px solid {BRAND_HEX['border']};
    vertical-align: top;
}}
tr:nth-child(even) td {{ background: #F8FAFC; }}

hr {{ border: none; border-top: 1px solid {BRAND_HEX['border']}; margin: 16pt 0; }}

.toc {{
    background: #F8FAFC; border: 1px solid {BRAND_HEX['border']};
    padding: 14pt 20pt; margin: 12pt 0 24pt 0;
    page-break-after: always;
}}
.toc h2 {{
    margin-top: 0; color: {BRAND_HEX['h1']};
    border-bottom: 1px solid {BRAND_HEX['border']};
    padding-bottom: 4pt;
}}
.toc ul {{ list-style: none; padding-left: 0; }}
.toc ul ul {{ padding-left: 18pt; }}
.toc li {{ margin: 3pt 0; }}
.toc a {{ color: {BRAND_HEX['body']}; text-decoration: none; }}
"""


def build_pdf(src: Path, out_pdf: Path, *, title: str, version: str) -> None:
    md_text = src.read_text(encoding="utf-8")
    # Strip leading H1 since cover page replaces it
    md_text = re.sub(r"^#\s+.+\n", "", md_text, count=1)

    html_body = md_lib.markdown(
        md_text,
        extensions=["extra", "tables", "fenced_code", "sane_lists", "toc"],
        extension_configs={"toc": {"toc_depth": "2-3"}},
    )

    # Build TOC HTML
    toc_md = md_lib.Markdown(extensions=["toc", "tables", "fenced_code"],
                             extension_configs={"toc": {"toc_depth": "2-3"}})
    toc_md.convert(md_text)
    toc_html = f'<div class="toc"><h2>Contents</h2>{toc_md.toc}</div>'

    cover_html = f"""
    <section class="cover">
      <div class="brand">SCALEEN</div>
      <h1>{title}</h1>
      <div class="subtitle">Internal Standard Operating Procedure</div>
      <div class="meta">
        <div><strong>Version:</strong> {version}</div>
        <div><strong>Owner:</strong> Founder</div>
        <div><strong>Last Reviewed:</strong> May 2026</div>
      </div>
      <div class="classification">INTERNAL  ·  CONFIDENTIAL</div>
    </section>
    """

    full_html = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>{title}</title></head>
<body>{cover_html}<main>{toc_html}{html_body}</main></body></html>
"""
    HTML(string=full_html).write_pdf(target=str(out_pdf), stylesheets=[CSS(string=pdf_css(version))])


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> None:
    parser = argparse.ArgumentParser(description="Build polished Scaleen SOP docs from a markdown source.")
    parser.add_argument("source", type=Path)
    parser.add_argument("--title", default="Performance Marketing")
    args = parser.parse_args()

    src: Path = args.source.resolve()
    if not src.exists():
        sys.exit(f"Source not found: {src}")

    base_name, version = derive_output_name(src)
    out_dir = src.parent
    out_docx = out_dir / f"{base_name}.docx"
    out_pdf = out_dir / f"{base_name}.pdf"

    print(f"  Source : {src}")
    print(f"  DOCX   : {out_docx}")
    print(f"  PDF    : {out_pdf}")
    print(f"  Version: {version}")

    print("[1/3] Pandoc -> raw .docx")
    run_pandoc_to_docx(src, out_docx)

    print("[2/3] Polishing .docx (cover, brand colors, tables, fonts)")
    polish_docx(out_docx, title=args.title, version=version)

    print("[3/3] Building branded PDF")
    build_pdf(src, out_pdf, title=args.title, version=version)

    print("Done.")


if __name__ == "__main__":
    main()
