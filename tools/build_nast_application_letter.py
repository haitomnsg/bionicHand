from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT = Path("D:/BionicHand/proposal/NAST_Application_Cover_Letter.docx")


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in {"top": top, "start": start, "bottom": bottom, "end": end}.items():
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths):
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths)))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_grid = tbl.tblGrid
    if tbl_grid is None:
        tbl_grid = OxmlElement("w:tblGrid")
        tbl.append(tbl_grid)
    for child in list(tbl_grid):
        tbl_grid.remove(child)
    for width in widths:
        grid_col = OxmlElement("w:gridCol")
        grid_col.set(qn("w:w"), str(width))
        tbl_grid.append(grid_col)

    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.tcW
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths[idx]))
            tc_w.set(qn("w:type"), "dxa")
            set_cell_margins(cell)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_run(run, font="Calibri", size=11, bold=False, color="000000"):
    run.font.name = font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def add_paragraph(doc, text="", bold=False, size=11, after=6, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.10
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    set_run(r, size=size, bold=bold)
    return p


def main():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    title = add_paragraph(
        doc,
        "Application / Cover Letter",
        bold=True,
        size=16,
        after=8,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )
    title.runs[0].font.color.rgb = RGBColor.from_string("2E74B5")

    subtitle = add_paragraph(
        doc,
        "Submission of Research Proposal to Nepal Academy of Science and Technology (NAST)",
        size=11,
        after=14,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )
    subtitle.runs[0].font.color.rgb = RGBColor.from_string("555555")

    meta = doc.add_table(rows=4, cols=2)
    meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta.style = "Table Grid"
    set_table_geometry(meta, [2700, 6660])
    rows = [
        ("Applicant", "Sunil Regmi"),
        ("Institution", "Kathmandu University, Dhulikhel, Kavre"),
        ("Contact", "+977 984-3613779 | sunil.regmi@ku.edu.np"),
        ("Proposal Title", "Development of an EMG-Controlled Tendon-Driven Bionic Hand with Hall-Effect Feedback"),
    ]
    for idx, (label, value) in enumerate(rows):
        cells = meta.rows[idx].cells
        set_cell_shading(cells[0], "F2F4F7")
        cells[0].paragraphs[0].add_run(label)
        cells[1].paragraphs[0].add_run(value)
        set_run(cells[0].paragraphs[0].runs[0], bold=True)
        set_run(cells[1].paragraphs[0].runs[0])

    add_paragraph(doc, "", after=8)
    add_paragraph(doc, "Date: ____________________", after=12)
    add_paragraph(doc, "To,", after=0)
    add_paragraph(doc, "The Program Coordinator / Concerned Authority", after=0)
    add_paragraph(doc, "Young Scientist Research Support Program", after=0)
    add_paragraph(doc, "Nepal Academy of Science and Technology (NAST)", after=0)
    add_paragraph(doc, "Khumaltar, Lalitpur, Nepal", after=12)

    p = add_paragraph(
        doc,
        "Subject: Submission of research proposal under the Young Scientist Research Support Program",
        bold=True,
        after=12,
    )
    p.runs[0].font.color.rgb = RGBColor.from_string("1F4D78")

    add_paragraph(doc, "Dear Sir/Madam,", after=8)

    add_paragraph(
        doc,
        "I respectfully submit my research proposal titled \"Development of an EMG-Controlled Tendon-Driven "
        "Bionic Hand with Hall-Effect Feedback\" for consideration under the Young Scientist Research Support "
        "Program of Nepal Academy of Science and Technology (NAST).",
        after=8,
    )
    add_paragraph(
        doc,
        "The proposed research aims to design, fabricate, and test a low-cost EMG-controlled tendon-driven "
        "bionic hand prototype using 3D-printed mechanical parts, servo actuation, ESP32-based control, and "
        "Hall-effect feedback for improved grip reliability. The project is intended to support practical "
        "research in robotics, biomedical instrumentation, prosthetics, assistive technology, and locally "
        "buildable innovation.",
        after=8,
    )
    add_paragraph(
        doc,
        "I request NAST to accept the enclosed proposal for review and consideration. I confirm that the "
        "information provided in the proposal is true to the best of my knowledge and that I am prepared to "
        "provide any additional documents, clarification, or institutional recommendation required during "
        "submission or evaluation.",
        after=10,
    )

    add_paragraph(doc, "Documents enclosed / to be attached if requested:", bold=True, after=6)
    add_paragraph(
        doc,
        "Research proposal document; institutional recommendation letter from Kathmandu University, if required; "
        "applicant identification or student/institutional document, if required; and any additional forms or "
        "declarations requested by NAST at the submission counter.",
        after=10,
    )

    add_paragraph(doc, "", after=18)
    add_paragraph(doc, "Sincerely,", after=18)
    add_paragraph(doc, "Signature: ______________________________", after=8)
    add_paragraph(doc, "Name: Sunil Regmi", after=2)
    add_paragraph(doc, "Contact No.: +977 984-3613779", after=2)
    add_paragraph(doc, "Email: sunil.regmi@ku.edu.np", after=2)
    add_paragraph(doc, "Institution: Kathmandu University, Dhulikhel, Kavre", after=2)

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.paragraph_format.space_before = Pt(6)
    run = footer.add_run("Application/Cover Letter - NAST Young Scientist Research Support Program")
    set_run(run, size=9, color="555555")

    OUT.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
