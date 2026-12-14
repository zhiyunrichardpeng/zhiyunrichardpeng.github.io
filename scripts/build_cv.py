#!/usr/bin/env python3
"""
Build script for Zhiyun (Richard) Peng's Website CV, Word (.docx), and PDF (.pdf).

Single source of truth: data/cv-data.json
Outputs:
  1. data/cv-data.js                  (browser-ready data loaded by cv.html)
  2. assets/cv/Zhiyun_Peng_CV.docx    (editable native Microsoft Word CV)
  3. assets/cv/Zhiyun_Peng_CV.pdf     (print-ready PDF rendered from cv.html)

Usage:
  py scripts/build_cv.py
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from urllib.parse import quote

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
DATA_JSON = ROOT / "data" / "cv-data.json"
DATA_JS = ROOT / "data" / "cv-data.js"
CV_HTML = ROOT / "cv.html"
OUT_DIR = ROOT / "assets" / "cv"
DOCX_OUT = OUT_DIR / "Zhiyun_Peng_CV.docx"
PDF_OUT = OUT_DIR / "Zhiyun_Peng_CV.pdf"

# Colors
COLOR_PRIMARY = RGBColor(0x0F, 0x17, 0x2A)    # Dark slate
COLOR_SECONDARY = RGBColor(0x33, 0x41, 0x55)  # Muted slate
COLOR_MUTED = RGBColor(0x64, 0x74, 0x8B)      # Gray
COLOR_ACCENT = RGBColor(0xA6, 0x19, 0x2E)     # SFU Crimson (academic print tone)
COLOR_LINK = RGBColor(0x03, 0x69, 0xA1)       # Academic blue
COLOR_GREEN = RGBColor(0x04, 0x78, 0x57)      # Accepted badge green

CONTENT_WIDTH_IN = 7.1  # 8.5 - 2 * 0.7 margins

SELF_NAME_RE = re.compile(
    r"(Zhiyun\s*\(Richard\)\s*Peng|Peng\s+Zhiyun|Zhiyun\s+Peng|Peng\s+Z\b)"
)


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.5, bold: bool = False, color_hex: str = "0369A1"):
    """Add a clickable hyperlink run to a python-docx paragraph."""
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")

    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)

    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    rPr.append(c)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(szCs)

    if bold:
        rPr.append(OxmlElement("w:b"))

    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink


def set_paragraph_bottom_border(paragraph, color_hex: str = "A6192E", size: str = "8"):
    """Add a clean bottom rule under section headings."""
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "3")
    bottom.set(qn("w:color"), color_hex)
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_page_number_field(paragraph, field_name: str):
    """Insert a Word field such as PAGE or NUMPAGES."""
    run = paragraph.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(8.5)
    run.font.color.rgb = COLOR_MUTED

    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = f" {field_name} "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")

    r = run._r
    r.append(fldChar1)
    r.append(instrText)
    r.append(fldChar2)
    r.append(fldChar3)


def add_run(p, text: str, size: float = 10.0, bold: bool = False, italic: bool = False, color: RGBColor = COLOR_PRIMARY):
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    r.font.color.rgb = color
    return r


def add_authors_with_highlight(p, authors: str, size: float = 9.5):
    """Add author string with Zhiyun Peng bolded."""
    pos = 0
    for m in SELF_NAME_RE.finditer(authors):
        if m.start() > pos:
            add_run(p, authors[pos:m.start()], size=size, color=COLOR_SECONDARY)
        add_run(p, m.group(0), size=size, bold=True, color=COLOR_PRIMARY)
        pos = m.end()
    if pos < len(authors):
        add_run(p, authors[pos:], size=size, color=COLOR_SECONDARY)


def add_section_heading(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    set_paragraph_bottom_border(p, color_hex="A6192E", size="6")
    add_run(p, title.upper(), size=11, bold=True, color=COLOR_ACCENT)
    return p


def add_right_tab_paragraph(doc: Document, space_before: float = 4, space_after: float = 1, keep_with_next: bool = False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_with_next = keep_with_next
    p.paragraph_format.tab_stops.add_tab_stop(Inches(CONTENT_WIDTH_IN), WD_TAB_ALIGNMENT.RIGHT)
    return p


def build_data_js(data: dict):
    js_content = (
        "// Auto-generated from data/cv-data.json by scripts/build_cv.py\n"
        "// Edit data/cv-data.json and run `py scripts/build_cv.py` to update.\n"
        f"window.CV_DATA = {json.dumps(data, ensure_ascii=False, indent=2)};\n"
    )
    DATA_JS.write_text(js_content, encoding="utf-8")
    print(f"[OK] Wrote {DATA_JS.relative_to(ROOT)}")


def build_docx(data: dict):
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    doc = Document()

    # Configure page setup (US Letter, clean margins)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.7)
        section.footer_distance = Inches(0.32)

        # Footer with name + page X of Y
        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(fp, f"{data['personal']['name']}  —  Curriculum Vitae  |  Page ", size=8.5, color=COLOR_MUTED)
        add_page_number_field(fp, "PAGE")
        add_run(fp, " of ", size=8.5, color=COLOR_MUTED)
        add_page_number_field(fp, "NUMPAGES")

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)
    normal.font.color.rgb = COLOR_PRIMARY

    # ---------------- HEADER ----------------
    personal = data["personal"]
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_name.paragraph_format.space_before = Pt(0)
    p_name.paragraph_format.space_after = Pt(2)
    add_run(p_name, personal["name"], size=18, bold=True, color=COLOR_PRIMARY)

    p_affil = doc.add_paragraph()
    p_affil.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_affil.paragraph_format.space_before = Pt(0)
    p_affil.paragraph_format.space_after = Pt(1)
    add_run(p_affil, f"{personal['department']} | {personal['institution']}", size=10, color=COLOR_SECONDARY)

    p_addr = doc.add_paragraph()
    p_addr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_addr.paragraph_format.space_before = Pt(0)
    p_addr.paragraph_format.space_after = Pt(2)
    contact_prefix = personal["address"]
    if personal.get("phone"):
        contact_prefix += f"  |  Mobile: {personal['phone']}"
    add_run(p_addr, f"{contact_prefix}  |  Email: ", size=9.5, color=COLOR_SECONDARY)
    add_hyperlink(p_addr, personal["email"], f"mailto:{personal['email']}", font_size=9.5)

    p_links = doc.add_paragraph()
    p_links.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_links.paragraph_format.space_before = Pt(0)
    p_links.paragraph_format.space_after = Pt(4)
    link_items = [
        ("Website", personal.get("website")),
        ("Google Scholar", personal.get("google_scholar")),
        ("LinkedIn", personal.get("linkedin")),
        ("GitHub", personal.get("github")),
    ]
    link_items = [(lbl, url) for lbl, url in link_items if url]
    for idx, (lbl, url) in enumerate(link_items):
        if idx > 0:
            add_run(p_links, "   |   ", size=9, color=COLOR_MUTED)
        add_hyperlink(p_links, lbl, url, font_size=9)

    # ---------------- EDUCATION ----------------
    add_section_heading(doc, "Education")
    for edu in data["education"]:
        p = add_right_tab_paragraph(doc, space_before=4, space_after=1, keep_with_next=True)
        add_run(p, f"{edu['institution']}", size=10, bold=True, color=COLOR_PRIMARY)
        add_run(p, f", {edu['location']}", size=10, color=COLOR_SECONDARY)
        add_run(p, f"\t{edu['period']}", size=9.5, bold=True, color=COLOR_SECONDARY)

        p2 = doc.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(2)
        p2.paragraph_format.left_indent = Inches(0.15)
        add_run(p2, edu["degree"], size=9.5, italic=True, color=COLOR_PRIMARY)
        if edu.get("details"):
            add_run(p2, "  —  " + "  |  ".join(edu["details"]), size=9.5, color=COLOR_SECONDARY)

    # ---------------- TEACHING EXPERIENCE ----------------
    add_section_heading(doc, "Teaching Experience")
    course_num = 1
    for group in data["teaching_experience"]:
        p = add_right_tab_paragraph(doc, space_before=4, space_after=1, keep_with_next=True)
        add_run(p, f"{group['role']}", size=10, bold=True, color=COLOR_PRIMARY)
        add_run(p, f", {group['institution']}", size=10, color=COLOR_SECONDARY)
        add_run(p, f"\t{group['location']}", size=9.5, color=COLOR_SECONDARY)

        for c in group["courses"]:
            pc = doc.add_paragraph()
            pc.paragraph_format.space_before = Pt(1)
            pc.paragraph_format.space_after = Pt(2)
            pc.paragraph_format.left_indent = Inches(0.28)
            pc.paragraph_format.first_line_indent = Inches(-0.2)
            add_run(pc, f"{course_num}. ", size=9.5, bold=True, color=COLOR_SECONDARY)
            add_run(pc, f"{c['code']} {c['title']}", size=9.5, bold=True, color=COLOR_PRIMARY)
            add_run(pc, f", {c['term']}.", size=9.5, color=COLOR_SECONDARY)
            if c.get("details"):
                add_run(pc, f" {c['details']}.", size=9.5, color=COLOR_SECONDARY)
            if c.get("url"):
                add_run(pc, " [", size=9, color=COLOR_MUTED)
                add_hyperlink(pc, "Course Website", c["url"], font_size=9)
                add_run(pc, "]", size=9, color=COLOR_MUTED)
            course_num += 1

    # ---------------- TEACHING INTERESTS ----------------
    if data.get("teaching_interests"):
        add_section_heading(doc, "Teaching Interests")
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        add_run(p, "; ".join(data["teaching_interests"]), size=9.5, color=COLOR_PRIMARY)

    # ---------------- RELATED COURSES TAKEN ----------------
    if data.get("related_courses"):
        add_section_heading(doc, "Related Courses Taken")
        rc = data["related_courses"]
        if rc.get("graduate"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            add_run(p, "Graduate Courses: ", size=9.5, bold=True, color=COLOR_PRIMARY)
            parts = []
            for item in rc["graduate"]:
                meta = [x for x in (item.get("term"), item.get("grade")) if x]
                parts.append(f"{item['course']} ({', '.join(meta)})" if meta else item["course"])
            add_run(p, "; ".join(parts) + ".", size=9.5, color=COLOR_SECONDARY)
        if rc.get("additional"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            add_run(p, "Additional Courses: ", size=9.5, bold=True, color=COLOR_PRIMARY)
            parts = [
                f"{item['course']} ({item['term']})" if item.get("term") else item["course"]
                for item in rc["additional"]
            ]
            add_run(p, "; ".join(parts) + ".", size=9.5, color=COLOR_SECONDARY)

    # ---------------- PUBLICATIONS ----------------
    add_section_heading(doc, "Publications")
    for pgroup in data["publication_groups"]:
        psub = doc.add_paragraph()
        psub.paragraph_format.space_before = Pt(5)
        psub.paragraph_format.space_after = Pt(2)
        psub.paragraph_format.keep_with_next = True
        add_run(psub, pgroup["title"], size=10, bold=True, color=COLOR_PRIMARY)

        for idx, item in enumerate(pgroup["items"], start=1):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.left_indent = Inches(0.28)
            p.paragraph_format.first_line_indent = Inches(-0.22)
            p.paragraph_format.line_spacing = 1.12

            add_run(p, f"{idx}. ", size=9.5, bold=True, color=COLOR_SECONDARY)

            if item.get("badge"):
                badge_color = COLOR_GREEN if item.get("badge_type") == "accepted" else COLOR_ACCENT
                add_run(p, f"[{item['badge']}] ", size=9, bold=True, color=badge_color)

            if item.get("area"):
                if item.get("date"):
                    add_run(p, f"{item['date']} — ", size=9.5, bold=True, color=COLOR_SECONDARY)
                add_run(p, f"{item['area']}: ", size=9.5, italic=True, color=COLOR_SECONDARY)
            elif item.get("authors"):
                add_authors_with_highlight(p, item["authors"], size=9.5)
                sep = " " if item["authors"].rstrip().endswith(".") else ". "
                add_run(p, sep, size=9.5, color=COLOR_SECONDARY)

            if item.get("title_url"):
                add_hyperlink(p, item["title"], item["title_url"], font_size=9.5, bold=True)
                add_run(p, ". ", size=9.5, color=COLOR_PRIMARY)
            else:
                add_run(p, f"{item['title']}. ", size=9.5, bold=True, color=COLOR_PRIMARY)

            if item.get("venue"):
                add_run(p, item["venue"], size=9.5, italic=True, color=COLOR_SECONDARY)
            if item.get("metrics"):
                add_run(p, f" ({item['metrics']})", size=9, color=COLOR_MUTED)

            if item.get("links"):
                add_run(p, " ", size=9)
                for l_idx, lnk in enumerate(item["links"]):
                    if l_idx > 0:
                        add_run(p, " ", size=9)
                    add_run(p, "[", size=8.8, color=COLOR_MUTED)
                    add_hyperlink(p, lnk["label"], lnk["url"], font_size=8.8)
                    add_run(p, "]", size=8.8, color=COLOR_MUTED)

    # ---------------- PROFESSIONAL ACTIVITY ----------------
    if data.get("professional_activity"):
        add_section_heading(doc, "Professional Activity")
        pa = data["professional_activity"]
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        add_run(p, pa["summary"], size=9.5, color=COLOR_PRIMARY)
        for idx, item in enumerate(pa["items"], start=1):
            pi = doc.add_paragraph()
            pi.paragraph_format.space_before = Pt(1)
            pi.paragraph_format.space_after = Pt(1.5)
            pi.paragraph_format.left_indent = Inches(0.28)
            pi.paragraph_format.first_line_indent = Inches(-0.2)
            add_run(pi, f"{idx}. ", size=9.5, bold=True, color=COLOR_SECONDARY)
            add_run(pi, item, size=9.5, color=COLOR_SECONDARY)

    # ---------------- RESEARCH EXPERIENCE ----------------
    add_section_heading(doc, "Research Experience")
    for org in data["research_experience"]:
        p = add_right_tab_paragraph(doc, space_before=5, space_after=1, keep_with_next=True)
        add_run(p, org["institution"], size=10, bold=True, color=COLOR_PRIMARY)
        add_run(p, f"\t{org['location']}", size=9.5, color=COLOR_SECONDARY)

        p_role = add_right_tab_paragraph(doc, space_before=0, space_after=2, keep_with_next=True)
        add_run(p_role, org["role_summary"], size=9.5, italic=True, color=COLOR_SECONDARY)
        add_run(p_role, f"\t{org['period']}", size=9.5, bold=True, color=COLOR_SECONDARY)

        for idx, entry in enumerate(org["entries"], start=1):
            pe = add_right_tab_paragraph(doc, space_before=1.5, space_after=0.5, keep_with_next=True)
            pe.paragraph_format.left_indent = Inches(0.26)
            pe.paragraph_format.first_line_indent = Inches(-0.18)
            add_run(pe, f"{idx}. ", size=9.5, bold=True, color=COLOR_SECONDARY)
            add_run(pe, entry["title"], size=9.5, bold=True, color=COLOR_PRIMARY)
            if entry.get("period"):
                add_run(pe, f"\t{entry['period']}", size=9, color=COLOR_MUTED)

            pd = doc.add_paragraph()
            pd.paragraph_format.space_before = Pt(0)
            pd.paragraph_format.space_after = Pt(2.5)
            pd.paragraph_format.left_indent = Inches(0.26)
            pd.paragraph_format.line_spacing = 1.12
            add_run(pd, entry["description"], size=9.5, color=COLOR_SECONDARY)

    # ---------------- AWARDS, HONORS AND CERTIFICATES ----------------
    add_section_heading(doc, "Awards, Honors and Certificates")
    for idx, award in enumerate(data["awards"], start=1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0.5)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.left_indent = Inches(0.32)
        p.paragraph_format.first_line_indent = Inches(-0.26)
        p.paragraph_format.line_spacing = 1.08
        add_run(p, f"{idx}. ", size=9, bold=True, color=COLOR_SECONDARY)
        add_run(p, award, size=9, color=COLOR_PRIMARY)

    # ---------------- TECHNICAL SKILLS ----------------
    add_section_heading(doc, "Technical Skills")
    for skill in data["technical_skills"]:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(2)
        add_run(p, f"{skill['category']}: ", size=9.5, bold=True, color=COLOR_PRIMARY)
        add_run(p, skill["items"], size=9.5, color=COLOR_SECONDARY)

    doc.save(DOCX_OUT)
    print(f"[OK] Wrote {DOCX_OUT.relative_to(ROOT)} ({DOCX_OUT.stat().st_size:,} bytes)")


def find_browser() -> str | None:
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        shutil.which("msedge"),
        shutil.which("chrome"),
        shutil.which("google-chrome"),
        shutil.which("chromium"),
    ]
    for c in candidates:
        if c and Path(c).exists():
            return str(c)
    return None


def build_pdf():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    browser = find_browser()
    if not browser:
        print("[WARN] Neither Edge nor Chrome found; skipping automatic PDF generation.", file=sys.stderr)
        return

    file_url = "file:///" + quote(CV_HTML.resolve().as_posix(), safe="/:") + "?print=1"
    with tempfile.TemporaryDirectory(prefix="cv_pdf_", ignore_cleanup_errors=True) as tmpdir:
        cmd = [
            browser,
            "--headless",
            "--disable-gpu",
            "--no-first-run",
            "--disable-extensions",
            f"--user-data-dir={tmpdir}",
            "--no-pdf-header-footer",
            f"--print-to-pdf={PDF_OUT.resolve()}",
            file_url,
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        if res.returncode != 0 or not PDF_OUT.exists() or PDF_OUT.stat().st_size < 1000:
            print(f"[ERR] PDF build failed (rc={res.returncode}): {res.stderr}", file=sys.stderr)
            sys.exit(1)

    print(f"[OK] Wrote {PDF_OUT.relative_to(ROOT)} ({PDF_OUT.stat().st_size:,} bytes)")


def main():
    if not DATA_JSON.exists():
        print(f"[ERR] Missing {DATA_JSON}", file=sys.stderr)
        sys.exit(1)
    data = json.loads(DATA_JSON.read_text(encoding="utf-8"))
    build_data_js(data)
    build_docx(data)
    if CV_HTML.exists():
        build_pdf()
    else:
        print("[INFO] cv.html not found yet; skipped PDF step.")


if __name__ == "__main__":
    main()
