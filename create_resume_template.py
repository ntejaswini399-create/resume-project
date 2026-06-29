from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

NAVY = "2F3A4D"
LIGHT_GRAY = "E6E6E6"
WHITE = "FFFFFF"
BLACK = "111111"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_border(cell, top=None, bottom=None, left=None, right=None, color="2F3A4D", size="8"):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    for edge_name, value in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        tag = "w:{}".format(edge_name)
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        if value:
            element.set(qn("w:val"), value)
            element.set(qn("w:sz"), size)
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), color)
        else:
            element.set(qn("w:val"), "nil")


def set_cell_margins(cell, top=80, start=80, bottom=80, end=80):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn("w:" + m))
        if node is None:
            node = OxmlElement("w:" + m)
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_cell_width(cell, width_inches):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(width_inches * 1440)))
    tc_w.set(qn("w:type"), "dxa")


def set_repeat_table_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def add_text(paragraph, text, size=10, bold=False, color=BLACK, all_caps=False, font="Aptos"):
    run = paragraph.add_run(text.upper() if all_caps else text)
    run.font.name = font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    return run


def paragraph_format(paragraph, before=0, after=0, line_spacing=1.0, alignment=None):
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = line_spacing
    if alignment is not None:
        paragraph.alignment = alignment


def add_sidebar_heading(cell, title):
    p = cell.add_paragraph()
    paragraph_format(p, before=13, after=3)
    add_text(p, title, size=14, bold=True, color=NAVY, all_caps=True)
    p2 = cell.add_paragraph()
    paragraph_format(p2, before=0, after=7)
    p2.paragraph_format.left_indent = Inches(0)
    set_paragraph_bottom_border(p2, color=NAVY, size="8")


def set_paragraph_bottom_border(paragraph, color=NAVY, size="6"):
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = p_pr.find(qn("w:pBdr"))
    if p_bdr is None:
        p_bdr = OxmlElement("w:pBdr")
        p_pr.append(p_bdr)
    bottom = p_bdr.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        p_bdr.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)


def add_sidebar_line(cell, icon, label, value):
    p = cell.add_paragraph()
    paragraph_format(p, after=3)
    add_text(p, icon + "  ", size=9, bold=True, color=NAVY, font="Segoe UI Symbol")
    add_text(p, label + ":  ", size=8.5, bold=True, color=BLACK)
    add_text(p, value, size=8.5, color=BLACK)


def add_bullet(cell, text, size=9):
    p = cell.add_paragraph(style=None)
    paragraph_format(p, after=4)
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.12)
    add_text(p, "•  " + text, size=size, color=BLACK)


def add_main_section(cell, icon, heading, body_callback):
    section = cell.add_table(rows=1, cols=2)
    section.alignment = WD_TABLE_ALIGNMENT.LEFT
    section.autofit = False
    section.columns[0].width = Inches(0.45)
    section.columns[1].width = Inches(4.85)
    for row in section.rows:
        for c in row.cells:
            set_cell_border(c)
            set_cell_margins(c, 0, 0, 0, 0)
    icon_cell, content_cell = section.rows[0].cells
    set_cell_width(icon_cell, 0.45)
    set_cell_width(content_cell, 4.85)
    p_icon = icon_cell.paragraphs[0]
    paragraph_format(p_icon, before=3, after=0, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    r = add_text(p_icon, icon, size=15, bold=True, color=WHITE, font="Segoe UI Symbol")
    r.font.highlight_color = None
    set_cell_shading(icon_cell, NAVY)
    icon_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

    p_head = content_cell.paragraphs[0]
    paragraph_format(p_head, before=0, after=3)
    add_text(p_head, heading, size=14, bold=True, color=NAVY, all_caps=True)
    set_paragraph_bottom_border(p_head, color=NAVY, size="7")
    body_callback(content_cell)


def build_document():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.25)
    section.bottom_margin = Inches(0.25)
    section.left_margin = Inches(0.25)
    section.right_margin = Inches(0.25)

    for style_name in ("Normal",):
        style = doc.styles[style_name]
        style.font.name = "Aptos"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Aptos")
        style.font.size = Pt(10)

    outer = doc.add_table(rows=2, cols=1)
    outer.alignment = WD_TABLE_ALIGNMENT.CENTER
    outer.autofit = False
    outer.columns[0].width = Inches(8.0)
    for row in outer.rows:
        for cell in row.cells:
            set_cell_width(cell, 8.0)
            set_cell_border(cell)
            set_cell_margins(cell, 0, 0, 0, 0)

    header = outer.rows[0].cells[0]
    set_cell_shading(header, NAVY)
    header.height = Inches(1.75)
    header.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = header.paragraphs[0]
    paragraph_format(p, before=30, after=28, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    add_text(p, "[YOUR FULL NAME]", size=24, bold=True, color=WHITE, all_caps=True)

    content = outer.rows[1].cells[0]
    main_table = content.add_table(rows=1, cols=2)
    main_table.autofit = False
    main_table.columns[0].width = Inches(2.4)
    main_table.columns[1].width = Inches(5.6)
    left, right = main_table.rows[0].cells
    set_cell_width(left, 2.4)
    set_cell_width(right, 5.6)
    set_cell_shading(left, LIGHT_GRAY)
    set_cell_shading(right, WHITE)
    set_cell_border(left)
    set_cell_border(right)
    set_cell_margins(left, 180, 220, 180, 220)
    set_cell_margins(right, 420, 160, 160, 160)

    photo = left.paragraphs[0]
    paragraph_format(photo, before=0, after=20, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    add_text(photo, "◯", size=82, bold=True, color=WHITE, font="Segoe UI Symbol")
    avatar = left.add_paragraph()
    paragraph_format(avatar, before=-68, after=15, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    add_text(avatar, "●\n◕", size=38, bold=True, color="5B6776", font="Segoe UI Symbol")

    add_sidebar_heading(left, "Contact")
    add_sidebar_line(left, "☎", "Phone", "[Your Number]")
    add_sidebar_line(left, "✉", "Email", "[Your Email]")
    add_sidebar_line(left, "●", "Location", "[City, State]")
    add_sidebar_line(left, "in", "LinkedIn", "[Your Profile]")

    add_sidebar_heading(left, "Certifications")
    p = left.add_paragraph()
    paragraph_format(p, after=8)
    add_text(p, "[Certification Name],", size=9, bold=True)
    add_bullet(left, "[Institute], [Year]", size=8.5)

    add_sidebar_heading(left, "Languages")
    add_bullet(left, "English (Fluent)", size=8.5)
    add_bullet(left, "Hindi (Fluent)", size=8.5)
    add_bullet(left, "Etc.", size=8.5)

    def career(cell):
        p = cell.add_paragraph()
        paragraph_format(p, after=9, line_spacing=1.05)
        add_text(p, "Motivated and detail-oriented [Your Profession/Graduate] seeking a position in [Industry/Job Role] to apply skills and contribute to organizational growth.", size=11)

    def skills(cell):
        add_bullet(cell, "Technical: [MS Office, Excel, Programming Languages, Tools]", size=10)
        add_bullet(cell, "Soft Skills: [Communication, Problem-Solving, Teamwork]", size=10)

    def experience(cell):
        p = cell.add_paragraph()
        paragraph_format(p, after=5)
        add_text(p, "Job Title - [Company Name] [Month, Year] - [Month, Year]", size=9.5, bold=True)
        for item in ("Key responsibility or achievement #1", "Key responsibility or achievement #2", "Key responsibility or achievement #3"):
            add_bullet(cell, item, size=8.8)

    def education(cell):
        add_bullet(cell, "B.Tech in Computer Science | XYZ University | 2024", size=9)
        add_bullet(cell, "CGPA: 8.5/10", size=9)

    def projects(cell):
        p = cell.add_paragraph()
        paragraph_format(p, after=6)
        add_text(p, "Project/Internship Title - [Company/Institute Name]", size=9.5, bold=True)
        p = cell.add_paragraph()
        paragraph_format(p, after=5)
        add_text(p, "Brief description of the project or work done", size=9)
        p = cell.add_paragraph()
        paragraph_format(p, after=0)
        add_text(p, "Tools/technologies used (if any)", size=9)

    add_main_section(right, "♟", "Career Objective", career)
    add_main_section(right, "▣", "Key Skills", skills)
    add_main_section(right, "☞", "Experience (Skip if Fresher)", experience)
    add_main_section(right, "☞", "Education", education)
    add_main_section(right, "☞", "Projects / Internships (For Freshers)", projects)

    footer = right.add_paragraph()
    paragraph_format(footer, before=3, after=0, alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    add_text(footer, "© Shine.com. All rights reserved", size=8, bold=True)
    return doc


if __name__ == "__main__":
    document = build_document()
    document.save("Resume_Template.docx")
