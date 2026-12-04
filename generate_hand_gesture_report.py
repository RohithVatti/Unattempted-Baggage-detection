"""
Script to generate the complete, professional Microsoft Word Course Project Report
for Vishwajeet Survase (Registration Number: 12413324), Lovely Professional University.
Course: CSE471
Project: Hand Gesture Controller
"""

import os
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

def set_cell_background(cell, hex_color):
    """Set background color of a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag.endswith('shd'):
            tcPr.remove(child)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    """Set inner padding of a table cell (in dxa: 20 dxa = 1 pt)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)

def set_table_borders(table, color="D1D5DB", sz="4", val="single"):
    """Set thin clean borders for a table."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="none"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def add_code_block(doc, code_text):
    """Add a shaded code block with monospaced font and left accent border."""
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    
    cell = table.cell(0, 0)
    cell.width = Inches(6.3)
    set_cell_background(cell, "F8FAFC")
    set_cell_margins(cell, top=100, bottom=100, left=160, right=160)
    
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="2B6CB0"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05
    run = p.add_run(code_text.strip())
    run.font.name = "Consolas"
    run.font.size = Pt(8.5)
    run.font.color.rgb = RGBColor(30, 41, 59)
    
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)

def build_report():
    doc = Document()
    
    # Page Margins
    section = doc.sections[0]
    section.top_margin = Inches(1.0)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(1.15)
    section.right_margin = Inches(1.0)
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    
    # First page header/footer separation
    section.different_first_page_header_footer = True
    
    # Color Palette
    NAVY_HEX = "1B365D"
    SLATE_HEX = "2B6CB0"
    NAVY_RGB = RGBColor(27, 54, 93)
    SLATE_RGB = RGBColor(43, 108, 176)
    BODY_RGB = RGBColor(45, 55, 72)
    GRAY_RGB = RGBColor(100, 116, 139)
    
    # Base Normal Style
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Arial'
    normal_style.font.size = Pt(11)
    normal_style.font.color.rgb = BODY_RGB
    
    # Header & Footer
    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hrun = hp.add_run("CSE471: Computer Vision & AI | School of Computer Science & Engineering, LPU")
    hrun.font.name = "Arial"
    hrun.font.size = Pt(8.5)
    hrun.font.color.rgb = GRAY_RGB
    
    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    frun1 = fp.add_run("Project Report: Hand Gesture Controller                         ")
    frun1.font.name = "Arial"
    frun1.font.size = Pt(8.5)
    frun1.font.color.rgb = GRAY_RGB
    frun2 = fp.add_run("LPU CSE471")
    frun2.font.name = "Arial"
    frun2.font.size = Pt(8.5)
    frun2.font.color.rgb = GRAY_RGB

    print("Generating Cover Page...")
    # =========================================================================
    # PAGE 1: COVER PAGE
    # =========================================================================
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(14)
    p_logo.paragraph_format.space_after = Pt(20)
    if os.path.exists("report_assets/lpu_logo.png"):
        p_logo.add_run().add_picture("report_assets/lpu_logo.png", width=Inches(3.8))
        
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(8)
    p_title.paragraph_format.space_after = Pt(6)
    r_title = p_title.add_run("PROJECT REPORT\nON")
    r_title.font.name = "Arial"
    r_title.font.size = Pt(20)
    r_title.bold = True
    r_title.font.color.rgb = NAVY_RGB
    
    p_proj = doc.add_paragraph()
    p_proj.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_proj.paragraph_format.space_before = Pt(4)
    p_proj.paragraph_format.space_after = Pt(12)
    r_proj = p_proj.add_run("“HAND GESTURE CONTROLLER”")
    r_proj.font.name = "Arial"
    r_proj.font.size = Pt(18)
    r_proj.bold = True
    r_proj.font.color.rgb = SLATE_RGB
    
    p_course = doc.add_paragraph()
    p_course.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_course.paragraph_format.space_before = Pt(0)
    p_course.paragraph_format.space_after = Pt(40)
    r_course = p_course.add_run("Course Code: CSE471")
    r_course.font.name = "Arial"
    r_course.font.size = Pt(13)
    r_course.bold = True
    r_course.font.color.rgb = NAVY_RGB
    
    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(4)
    r_sub = p_sub.add_run("Submitted by")
    r_sub.font.size = Pt(11)
    
    p_name = doc.add_paragraph()
    p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_name.paragraph_format.space_after = Pt(4)
    r_name = p_name.add_run("VISHWAJEET SURVASE")
    r_name.font.size = Pt(13)
    r_name.bold = True
    r_name.font.color.rgb = NAVY_RGB
    
    p_reg = doc.add_paragraph()
    p_reg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_reg.paragraph_format.space_after = Pt(44)
    r_reg = p_reg.add_run("Registration Number: 12413324")
    r_reg.font.size = Pt(12)
    r_reg.bold = True
    r_reg.font.color.rgb = BODY_RGB
    
    p_ful = doc.add_paragraph()
    p_ful.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ful.paragraph_format.space_after = Pt(6)
    r_ful = p_ful.add_run("In partial fulfillment for the requirements of the award of the degree of")
    r_ful.font.size = Pt(11)
    
    p_deg = doc.add_paragraph()
    p_deg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_deg.paragraph_format.space_after = Pt(36)
    r_deg = p_deg.add_run("Bachelor of Technology in Computer Science and Engineering\n“BTech CSE”")
    r_deg.font.size = Pt(12)
    r_deg.bold = True
    r_deg.font.color.rgb = NAVY_RGB
    
    p_sch = doc.add_paragraph()
    p_sch.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sch.paragraph_format.space_after = Pt(2)
    r_sch = p_sch.add_run("“School Of Computer Science and Engineering” Lovely Professional University")
    r_sch.font.size = Pt(11)
    r_sch.bold = True
    
    p_city = doc.add_paragraph()
    p_city.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_city.paragraph_format.space_after = Pt(0)
    r_city = p_city.add_run("Phagwara, Punjab")
    r_city.font.size = Pt(11)
    
    doc.add_page_break()

    # =========================================================================
    # PAGE 2: DECLARATION & CERTIFICATE OF APPROVAL
    # =========================================================================
    p_dec_title = doc.add_paragraph()
    p_dec_title.paragraph_format.space_before = Pt(10)
    p_dec_title.paragraph_format.space_after = Pt(14)
    r_dec_title = p_dec_title.add_run("DECLARATION")
    r_dec_title.font.name = "Arial"
    r_dec_title.font.size = Pt(16)
    r_dec_title.bold = True
    r_dec_title.font.color.rgb = NAVY_RGB
    
    p_dec1 = doc.add_paragraph()
    p_dec1.paragraph_format.space_after = Pt(12)
    p_dec1.paragraph_format.line_spacing = 1.25
    p_dec1.add_run(
        "I, Vishwajeet Survase, student of Bachelor of Technology in Computer Science and Engineering at the "
        "School of Computer Science and Engineering, Lovely Professional University, hereby declare that the project entitled "
        "“HAND GESTURE CONTROLLER” submitted for the course CSE471 is an authentic record of original work carried out by me. "
        "This project has been developed under academic supervision and complies with all institutional guidelines."
    )
    
    p_dec2 = doc.add_paragraph()
    p_dec2.paragraph_format.space_after = Pt(16)
    p_dec2.paragraph_format.line_spacing = 1.25
    p_dec2.add_run(
        "I further declare that this report has not been submitted previously to this or any other university or institution "
        "for the award of any degree, diploma, or academic credit."
    )
    
    p_sig_tbl = doc.add_table(rows=1, cols=2)
    p_sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    p_sig_tbl.autofit = False
    
    c1, c2 = p_sig_tbl.rows[0].cells
    c1.width = Inches(3.2)
    c2.width = Inches(3.1)
    
    p1 = c1.paragraphs[0]
    p1.add_run("Date: November 2026\nPlace: Phagwara, Punjab").font.size = Pt(10.5)
    
    p2 = c2.paragraphs[0]
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_sn = p2.add_run("VISHWAJEET SURVASE\n")
    r_sn.bold = True
    r_sn.font.size = Pt(11)
    p2.add_run("Registration Number: 12413324\nSchool of Computer Science & Engineering").font.size = Pt(10)
    
    # CERTIFICATE OF EVALUATION
    p_cert_title = doc.add_paragraph()
    p_cert_title.paragraph_format.space_before = Pt(26)
    p_cert_title.paragraph_format.space_after = Pt(12)
    r_cert_title = p_cert_title.add_run("CERTIFICATE OF APPROVAL")
    r_cert_title.font.name = "Arial"
    r_cert_title.font.size = Pt(16)
    r_cert_title.bold = True
    r_cert_title.font.color.rgb = NAVY_RGB
    
    p_cb1 = doc.add_paragraph()
    p_cb1.paragraph_format.space_after = Pt(12)
    p_cb1.paragraph_format.line_spacing = 1.25
    p_cb1.add_run(
        "This is to certify that the project entitled “HAND GESTURE CONTROLLER” submitted by Vishwajeet Survase "
        "(Registration Number: 12413324) in partial fulfillment of the requirements for the course CSE471 in Bachelor of Technology "
        "in Computer Science and Engineering at the School of Computer Science and Engineering, Lovely Professional University, "
        "has been evaluated and approved as a bonafide record of academic project work."
    )
    
    p_appr_tbl = doc.add_table(rows=1, cols=2)
    p_appr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    p_appr_tbl.autofit = False
    
    ac1, ac2 = p_appr_tbl.rows[0].cells
    ac1.width = Inches(3.2)
    ac2.width = Inches(3.1)
    
    ap1 = ac1.paragraphs[0]
    ap1.paragraph_format.space_before = Pt(28)
    ap1.add_run("_____________________________\nCourse Instructor / Faculty Guide\nCourse: CSE471\nLovely Professional University").font.size = Pt(10)
    
    ap2 = ac2.paragraphs[0]
    ap2.paragraph_format.space_before = Pt(28)
    ap2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    ap2.add_run("_____________________________\nHead of Department / Program Chair\nSchool of Computer Science & Engineering\nLovely Professional University").font.size = Pt(10)
    
    doc.add_page_break()

    # =========================================================================
    # PAGE 3: ACKNOWLEDGEMENT & TABLE OF CONTENTS
    # =========================================================================
    p_ack_title = doc.add_paragraph()
    p_ack_title.paragraph_format.space_before = Pt(10)
    p_ack_title.paragraph_format.space_after = Pt(10)
    r_ack_title = p_ack_title.add_run("ACKNOWLEDGEMENT")
    r_ack_title.font.name = "Arial"
    r_ack_title.font.size = Pt(16)
    r_ack_title.bold = True
    r_ack_title.font.color.rgb = NAVY_RGB
    
    p_ack = doc.add_paragraph()
    p_ack.paragraph_format.space_after = Pt(10)
    p_ack.paragraph_format.line_spacing = 1.25
    p_ack.add_run(
        "I wish to express my deepest gratitude to all the individuals who contributed to the successful completion "
        "of this project for the course CSE471.\n\n"
        "I am immensely grateful to my Course Faculty and Mentors at Lovely Professional University for their valuable guidance, "
        "constructive feedback, and intellectual stimulation throughout the conception and implementation of this Hand Gesture Controller. "
        "Their insights in computer vision algorithms, real-time spatial processing, and software engineering principles proved invaluable.\n\n"
        "I also extend my heartfelt thanks to the School of Computer Science and Engineering for providing the academic resources, "
        "modern computing infrastructure, and supportive environment required to conduct this work. Finally, I thank my family and "
        "colleagues for their continuous encouragement and moral support."
    )
    
    # Table of Contents
    p_toc_title = doc.add_paragraph()
    p_toc_title.paragraph_format.space_before = Pt(12)
    p_toc_title.paragraph_format.space_after = Pt(8)
    r_toc_title = p_toc_title.add_run("TABLE OF CONTENTS")
    r_toc_title.font.name = "Arial"
    r_toc_title.font.size = Pt(16)
    r_toc_title.bold = True
    r_toc_title.font.color.rgb = NAVY_RGB
    
    toc_table = doc.add_table(rows=1, cols=3)
    toc_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    toc_table.autofit = False
    
    col_w_toc = [Inches(1.0), Inches(4.5), Inches(0.8)]
    for idx, (cell, w, title) in enumerate(zip(toc_table.rows[0].cells, col_w_toc, ["Section", "Title", "Page No."])):
        cell.width = w
        set_cell_background(cell, "F1F5F9")
        set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if idx == 2 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = NAVY_RGB
        
    toc_data = [
        ("", "List of Figures", "ii"),
        ("", "List of Tables", "ii"),
        ("1.", "Introduction", "3"),
        ("2.", "Problem Statement", "3"),
        ("3.", "Objectives", "4"),
        ("4.", "Technologies Used", "4"),
        ("5.", "System Architecture", "5"),
        ("6.", "Methodology (Steps 1 – 8)", "7"),
        ("7.", "Features of the System", "10"),
        ("8.", "Results and Performance Evaluation", "11"),
        ("9.", "Advantages", "12"),
        ("10.", "Limitations", "12"),
        ("11.", "Future Enhancements", "13"),
        ("12.", "Conclusion", "13"),
        ("13.", "References", "14"),
    ]
    
    for s_no, s_title, s_pg in toc_data:
        row_cells = toc_table.add_row().cells
        for idx, (cell, w) in enumerate(zip(row_cells, col_w_toc)):
            cell.width = w
            set_cell_margins(cell, top=35, bottom=35, left=80, right=80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if idx == 2 else WD_ALIGN_PARAGRAPH.LEFT
            val = s_no if idx == 0 else (s_title if idx == 1 else s_pg)
            r = p.add_run(val)
            r.font.size = Pt(9.5)
            if s_no in ["1.", "2.", "3.", "4.", "5.", "6.", "7.", "8.", "9.", "10.", "11.", "12.", "13."]:
                r.bold = True
                r.font.color.rgb = NAVY_RGB
            else:
                r.font.color.rgb = GRAY_RGB
                
    set_table_borders(toc_table, color="E2E8F0")
    
    doc.add_page_break()

    # =========================================================================
    # PAGE 4: LIST OF FIGURES & LIST OF TABLES
    # =========================================================================
    p_lof_title = doc.add_paragraph()
    p_lof_title.paragraph_format.space_before = Pt(10)
    p_lof_title.paragraph_format.space_after = Pt(8)
    r_lof_title = p_lof_title.add_run("LIST OF FIGURES")
    r_lof_title.font.name = "Arial"
    r_lof_title.font.size = Pt(16)
    r_lof_title.bold = True
    r_lof_title.font.color.rgb = NAVY_RGB
    
    figures_list = [
        ("Figure 1", "Hand Gesture Controller System Architecture & Workflow Pipeline", "5"),
        ("Figure 2", "MediaPipe 21 Hand Landmarks & Gesture Interpretation Schematic", "8"),
    ]
    
    lof_table = doc.add_table(rows=1, cols=3)
    lof_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    lof_table.autofit = False
    
    for idx, (cell, w, title) in enumerate(zip(lof_table.rows[0].cells, col_w_toc, ["Figure No.", "Title", "Page No."])):
        cell.width = w
        set_cell_background(cell, "F1F5F9")
        set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if idx == 2 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = NAVY_RGB
        
    for fno, ftitle, fpage in figures_list:
        row_cells = lof_table.add_row().cells
        for idx, (cell, w) in enumerate(zip(row_cells, col_w_toc)):
            cell.width = w
            set_cell_margins(cell, top=40, bottom=40, left=80, right=80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if idx == 2 else WD_ALIGN_PARAGRAPH.LEFT
            val = fno if idx == 0 else (ftitle if idx == 1 else fpage)
            r = p.add_run(val)
            r.font.size = Pt(9.5)
            r.font.color.rgb = BODY_RGB
            
    set_table_borders(lof_table, color="E2E8F0")
    
    # LIST OF TABLES
    p_lot_title = doc.add_paragraph()
    p_lot_title.paragraph_format.space_before = Pt(20)
    p_lot_title.paragraph_format.space_after = Pt(8)
    r_lot_title = p_lot_title.add_run("LIST OF TABLES")
    r_lot_title.font.name = "Arial"
    r_lot_title.font.size = Pt(16)
    r_lot_title.bold = True
    r_lot_title.font.color.rgb = NAVY_RGB
    
    tables_list = [
        ("Table 1", "Core Technologies, Libraries, and Runtime Platforms Used", "4"),
        ("Table 2", "System Architecture Components and Source Code Modules", "6"),
        ("Table 3", "Hand Gesture Geometric Rules and Corresponding Desktop Actions", "9"),
        ("Table 4", "Automated Test Suite Coverage (24 Unit and Integration Tests)", "11"),
    ]
    
    lot_table = doc.add_table(rows=1, cols=3)
    lot_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    lot_table.autofit = False
    
    for idx, (cell, w, title) in enumerate(zip(lot_table.rows[0].cells, col_w_toc, ["Table No.", "Title", "Page No."])):
        cell.width = w
        set_cell_background(cell, "F1F5F9")
        set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if idx == 2 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = NAVY_RGB
        
    for tno, ttitle, tpage in tables_list:
        row_cells = lot_table.add_row().cells
        for idx, (cell, w) in enumerate(zip(row_cells, col_w_toc)):
            cell.width = w
            set_cell_margins(cell, top=40, bottom=40, left=80, right=80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if idx == 2 else WD_ALIGN_PARAGRAPH.LEFT
            val = tno if idx == 0 else (ttitle if idx == 1 else tpage)
            r = p.add_run(val)
            r.font.size = Pt(9.5)
            r.font.color.rgb = BODY_RGB
            
    set_table_borders(lot_table, color="E2E8F0")

    # =========================================================================
    # SECTION 1: INTRODUCTION
    # =========================================================================
    p_s1 = doc.add_paragraph()
    p_s1.paragraph_format.space_before = Pt(24)
    p_s1.paragraph_format.space_after = Pt(8)
    r_s1 = p_s1.add_run("1. Introduction")
    r_s1.font.name = "Arial"
    r_s1.font.size = Pt(15)
    r_s1.bold = True
    r_s1.font.color.rgb = NAVY_RGB
    
    p_s1_b1 = doc.add_paragraph()
    p_s1_b1.paragraph_format.space_after = Pt(10)
    p_s1_b1.paragraph_format.line_spacing = 1.25
    p_s1_b1.add_run(
        "The Hand Gesture Controller is a computer vision-based desktop application designed to enable users to interact "
        "with a computer through natural hand gestures captured by a standard commodity webcam. The system translates selected "
        "hand movements into everyday computer operations such as cursor movement, mouse clicks, dragging, scrolling, system volume "
        "adjustment, and interactive virtual drawing."
    )
    
    p_s1_b2 = doc.add_paragraph()
    p_s1_b2.paragraph_format.space_after = Pt(10)
    p_s1_b2.paragraph_format.line_spacing = 1.25
    p_s1_b2.add_run(
        "The application utilizes OpenCV to capture real-time video frames and MediaPipe's pre-trained hand-tracking solution "
        "to detect and localize 21 spatial landmarks on the human hand. By applying geometric calculations and rule-based decision logic, "
        "the application interprets landmark positions and finger configurations into distinct intentional gestures. "
        "Furthermore, the project includes an interactive Air Canvas module that allows users to draw, erase, select colors and brush sizes, "
        "undo strokes, and export drawings directly as PNG image files."
    )

    # =========================================================================
    # SECTION 2: PROBLEM STATEMENT
    # =========================================================================
    p_s2 = doc.add_paragraph()
    p_s2.paragraph_format.space_before = Pt(16)
    p_s2.paragraph_format.space_after = Pt(8)
    r_s2 = p_s2.add_run("2. Problem Statement")
    r_s2.font.name = "Arial"
    r_s2.font.size = Pt(15)
    r_s2.bold = True
    r_s2.font.color.rgb = NAVY_RGB
    
    p_s2_b1 = doc.add_paragraph()
    p_s2_b1.paragraph_format.space_after = Pt(10)
    p_s2_b1.paragraph_format.line_spacing = 1.25
    p_s2_b1.add_run(
        "Conventional human-computer interaction relies overwhelmingly on physical input hardware such as mice, trackpads, and keyboards. "
        "While highly effective for standard desk environments, physical peripherals present severe limitations in specific scenarios: "
        "during public presentations and lectures, interactive demonstrations, sterile medical or kitchen environments where touching physical "
        "devices is unhygienic, or for individuals with temporary or permanent motor impairments requiring touch-free accessibility solutions."
    )
    
    p_s2_b2 = doc.add_paragraph()
    p_s2_b2.paragraph_format.space_after = Pt(6)
    p_s2_b2.paragraph_format.line_spacing = 1.25
    p_s2_b2.add_run("The specific objectives addressed by this project are to:")
    
    prob_pts = [
        "Develop an accessible, webcam-based interface for recognizing predefined hand gestures in real time without proprietary sensor hardware.",
        "Accurately translate recognized hand gestures into standard operating system events (cursor movement, left click, right click, drag, scroll).",
        "Provide touch-free, palm-relative system volume adjustments through intuitive distance gestures.",
        "Implement an Air Canvas subsystem supporting gestural drawing, erasing, color selection, stroke undoing, and image saving.",
        "Deliver a clean, responsive graphical overlay providing visual feedback, application state, and gesture guidance."
    ]
    for pt in prob_pts:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.left_indent = Inches(0.25)
        p.add_run("• ").bold = True
        p.add_run(pt).font.size = Pt(10.5)

    # =========================================================================
    # SECTION 3: OBJECTIVES
    # =========================================================================
    p_s3 = doc.add_paragraph()
    p_s3.paragraph_format.space_before = Pt(16)
    p_s3.paragraph_format.space_after = Pt(8)
    r_s3 = p_s3.add_run("3. Objectives")
    r_s3.font.name = "Arial"
    r_s3.font.size = Pt(15)
    r_s3.bold = True
    r_s3.font.color.rgb = NAVY_RGB
    
    objectives_list = [
        "Continuous Video Capture: Capture live video streams from a standard webcam and process consecutive frames with minimal latency.",
        "Hand Landmark Detection: Detect the user's hand and reliably extract 21 3D spatial landmarks using Google MediaPipe.",
        "Rule-Based Geometric Interpretation: Formulate geometric heuristics and palm-relative thresholds to interpret finger states.",
        "Desktop Automation: Control mouse cursor positioning, left-clicking, right-clicking, dragging, and smooth scrolling via PyAutoGUI.",
        "System Volume Control: Regulate Windows audio endpoints using distance measurements between thumb and index landmarks via PyCAW.",
        "Virtual Air Canvas: Create a multi-layer drawing environment with color selection, brush sizing, stroke undo, and image export.",
        "Interaction Stability: Implement multi-frame confirmation (4 frames), adaptive speed-based cursor smoothing, and an 8-frame tracking loss grace period.",
        "Automated Logic Verification: Construct a comprehensive suite of 24 automated unit tests using synthetic landmarks and mocked OS interfaces."
    ]
    for obj in objectives_list:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.left_indent = Inches(0.25)
        parts = obj.split(":", 1)
        r_o1 = p.add_run("• " + parts[0] + ": ")
        r_o1.bold = True
        r_o1.font.color.rgb = NAVY_RGB
        p.add_run(parts[1]).font.size = Pt(10.5)

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: TECHNOLOGIES USED
    # =========================================================================
    p_s4 = doc.add_paragraph()
    p_s4.paragraph_format.space_before = Pt(10)
    p_s4.paragraph_format.space_after = Pt(8)
    r_s4 = p_s4.add_run("4. Technologies Used")
    r_s4.font.name = "Arial"
    r_s4.font.size = Pt(15)
    r_s4.bold = True
    r_s4.font.color.rgb = NAVY_RGB
    
    p_s4_desc = doc.add_paragraph()
    p_s4_desc.paragraph_format.space_after = Pt(8)
    p_s4_desc.add_run(
        "The project is developed entirely using open-source Python libraries, leveraging specialized modules for "
        "computer vision, machine learning inference, desktop automation, and unit testing as detailed in Table 1:"
    )
    
    # Table 1: Technologies
    tech_table = doc.add_table(rows=1, cols=3)
    tech_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tech_table.autofit = False
    
    t_widths = [Inches(1.8), Inches(1.3), Inches(3.2)]
    for idx, (cell, w, title) in enumerate(zip(tech_table.rows[0].cells, t_widths, ["Category & Tool", "Version", "Role & Functional Scope"])):
        cell.width = w
        set_cell_background(cell, NAVY_HEX)
        set_cell_margins(cell, top=70, bottom=70, left=90, right=90)
        p = cell.paragraphs[0]
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(255, 255, 255)
        
    tech_entries = [
        ("Python", "3.12", "Core high-level programming language powering the application logic and object-oriented pipeline."),
        ("OpenCV (contrib)", "4.8+ / 5.0", "Captures live webcam video, applies horizontal mirroring, renders HUD overlays, and handles graphics."),
        ("MediaPipe", "0.10.21", "Google ML framework providing pre-trained real-time 3D hand tracking and 21 landmark extraction."),
        ("NumPy", "1.26.4", "Optimized vector array mathematics for Euclidean distance calculations and matrix coordinate mapping."),
        ("PyAutoGUI", "0.9.54+", "Cross-platform desktop automation library for programmatic cursor positioning, clicks, drags, and scrolling."),
        ("PyCAW", "2024+", "Python Core Audio Windows library providing programmatic control over Windows master volume endpoints."),
        ("pynput", "1.7.6+", "Keyboard and mouse event monitoring for optional global hotkeys and emergency input handling."),
        ("pytest", "8.0+", "Testing framework powering 24 automated unit tests with synthetic landmarks and mocked devices."),
        ("VS Code & Windows", "11 / 10", "Integrated development environment and target 64-bit operating system runtime environment.")
    ]
    
    for idx, (tool, ver, role) in enumerate(tech_entries):
        row_cells = tech_table.add_row().cells
        bg_col = "F8FAFC" if idx % 2 == 1 else "FFFFFF"
        for c_idx, (cell, w, val) in enumerate(zip(row_cells, t_widths, [tool, ver, role])):
            cell.width = w
            set_cell_background(cell, bg_col)
            set_cell_margins(cell, top=50, bottom=50, left=90, right=90)
            p = cell.paragraphs[0]
            r = p.add_run(val)
            r.font.size = Pt(9.0)
            if c_idx == 0:
                r.bold = True
                r.font.color.rgb = NAVY_RGB
            else:
                r.font.color.rgb = BODY_RGB
                
    set_table_borders(tech_table, color="CBD5E1")
    
    p_t1_cap = doc.add_paragraph()
    p_t1_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t1_cap.paragraph_format.space_before = Pt(6)
    p_t1_cap.paragraph_format.space_after = Pt(14)
    r_t1c = p_t1_cap.add_run("Table 1: Core Technologies, Frameworks, and Tools Utilized in the Project")
    r_t1c.italic = True
    r_t1c.font.size = Pt(9.5)
    r_t1c.font.color.rgb = GRAY_RGB

    # =========================================================================
    # SECTION 5: SYSTEM ARCHITECTURE
    # =========================================================================
    p_s5 = doc.add_paragraph()
    p_s5.paragraph_format.space_before = Pt(14)
    p_s5.paragraph_format.space_after = Pt(8)
    r_s5 = p_s5.add_run("5. System Architecture")
    r_s5.font.name = "Arial"
    r_s5.font.size = Pt(15)
    r_s5.bold = True
    r_s5.font.color.rgb = NAVY_RGB
    
    p_s5_desc = doc.add_paragraph()
    p_s5_desc.paragraph_format.space_after = Pt(8)
    p_s5_desc.paragraph_format.line_spacing = 1.25
    p_s5_desc.add_run(
        "The system architecture is engineered with a modular, pipeline-oriented design divided into six cohesive subsystems, "
        "as illustrated in Figure 1 and detailed below:"
    )
    
    # Embed Architecture Diagram
    if os.path.exists("report_assets/hand_gesture_architecture.png"):
        p_arch = doc.add_paragraph()
        p_arch.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_arch.paragraph_format.space_after = Pt(4)
        p_arch.add_run().add_picture("report_assets/hand_gesture_architecture.png", width=Inches(6.2))
        
        p_arch_cap = doc.add_paragraph()
        p_arch_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_arch_cap.paragraph_format.space_after = Pt(12)
        r_ac = p_arch_cap.add_run("Figure 1: Hand Gesture Controller System Architecture & Workflow Pipeline")
        r_ac.italic = True
        r_ac.font.size = Pt(9.5)
        r_ac.font.color.rgb = GRAY_RGB

    arch_components = [
        ("1. Video Input: ", "Captures live optical frames from the local webcam using OpenCV's VideoCapture interface, maintaining continuous 30 FPS video streaming."),
        ("2. Frame Processing: ", "Pre-processes incoming frames by applying horizontal reflection (mirror mode) for intuitive user interaction, resizing, and converting color matrices from BGR to RGB."),
        ("3. Hand Landmark Detection: ", "Passes pre-processed frames into Google MediaPipe Hand Landmarker, inferring the presence of a hand and computing 21 3D landmark coordinates (x, y, z) with sub-pixel precision."),
        ("4. Gesture Interpretation: ", "Evaluates fingertip positions relative to knuckle joints, calculates Euclidean distances between key landmarks, and applies palm-relative scaling to deduce the active gesture state."),
        ("5. Action Controller: ", "Dispatches synthesized OS commands corresponding to interpreted gestures, automating cursor movement, mouse clicks, drag operations, scrolling, and system volume regulation."),
        ("6. User Interface & Output: ", "Overlays visual feedback, status monitors, and gesture guides onto the display window, while rendering the Air Canvas virtual drawing layer.")
    ]
    for title, desc in arch_components:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.left_indent = Inches(0.25)
        r_c1 = p.add_run(title)
        r_c1.bold = True
        r_c1.font.color.rgb = NAVY_RGB
        p.add_run(desc).font.size = Pt(10.5)
        
    p_mod_intro = doc.add_paragraph()
    p_mod_intro.paragraph_format.space_before = Pt(8)
    p_mod_intro.paragraph_format.space_after = Pt(6)
    p_mod_intro.add_run("Table 2 outlines the primary Python modules comprising the software codebase:")
    
    # Table 2: Modules
    mod_table = doc.add_table(rows=1, cols=3)
    mod_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    mod_table.autofit = False
    
    m_widths = [Inches(1.8), Inches(2.3), Inches(2.2)]
    for idx, (cell, w, title) in enumerate(zip(mod_table.rows[0].cells, m_widths, ["Module Name", "Primary Class / Functions", "Architectural Responsibility"])):
        cell.width = w
        set_cell_background(cell, NAVY_HEX)
        set_cell_margins(cell, top=70, bottom=70, left=90, right=90)
        p = cell.paragraphs[0]
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(255, 255, 255)
        
    modules_data = [
        ("Main.py", "GestureControllerApp, main()", "Main application loop, frame dispatching, and system state orchestration."),
        ("HandTrackingModule.py", "HandDetector, find_landmarks()", "Encapsulates MediaPipe Hand Landmarker, returns normalized 21 coordinates."),
        ("canvas.py", "AirCanvas, draw_stroke(), erase()", "Manages the multi-layer virtual whiteboard, palette selection, and undo stack."),
        ("ui.py", "SurveillanceHUD, draw_status_bar()", "Renders graphical overlays, cursor indicators, and dynamic feedback banners.")
    ]
    for idx, (mname, mfuncs, mresp) in enumerate(modules_data):
        row_cells = mod_table.add_row().cells
        bg_col = "F8FAFC" if idx % 2 == 1 else "FFFFFF"
        for c_idx, (cell, w, val) in enumerate(zip(row_cells, m_widths, [mname, mfuncs, mresp])):
            cell.width = w
            set_cell_background(cell, bg_col)
            set_cell_margins(cell, top=50, bottom=50, left=90, right=90)
            p = cell.paragraphs[0]
            r = p.add_run(val)
            r.font.size = Pt(9.0)
            if c_idx == 0:
                r.bold = True
                r.font.color.rgb = NAVY_RGB
            else:
                r.font.color.rgb = BODY_RGB
                
    set_table_borders(mod_table, color="CBD5E1")
    
    p_t2_cap = doc.add_paragraph()
    p_t2_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t2_cap.paragraph_format.space_before = Pt(6)
    p_t2_cap.paragraph_format.space_after = Pt(14)
    r_t2c = p_t2_cap.add_run("Table 2: System Architecture Components and Source Code Modules")
    r_t2c.italic = True
    r_t2c.font.size = Pt(9.5)
    r_t2c.font.color.rgb = GRAY_RGB

    doc.add_page_break()

    # =========================================================================
    # SECTION 6: METHODOLOGY
    # =========================================================================
    p_s6 = doc.add_paragraph()
    p_s6.paragraph_format.space_before = Pt(10)
    p_s6.paragraph_format.space_after = Pt(8)
    r_s6 = p_s6.add_run("6. Methodology")
    r_s6.font.name = "Arial"
    r_s6.font.size = Pt(15)
    r_s6.bold = True
    r_s6.font.color.rgb = NAVY_RGB
    
    p_s6_desc = doc.add_paragraph()
    p_s6_desc.paragraph_format.space_after = Pt(10)
    p_s6_desc.paragraph_format.line_spacing = 1.25
    p_s6_desc.add_run(
        "The project follows a rigorous, multi-stage real-time computer vision pipeline combining a pre-trained deep convolutional "
        "hand landmark regressor with a deterministic geometric interpretation layer. The pipeline executes eight distinct operational steps:"
    )
    
    steps = [
        ("Step 1: Video Capture", 
         "The webcam hardware is initialized via cv2.VideoCapture(0). Video frames are polled continuously at native camera resolution "
         "(typically 640x480 or 1280x720) at approximately 30 frames per second. Frame capture errors are intercepted to trigger automatic retry mechanisms."),
        
        ("Step 2: Hand Landmark Detection", 
         "Captured frames are flipped horizontally (cv2.flip(frame, 1)) to provide an intuitive mirror interface. MediaPipe processes the frame, "
         "first executing a palm detector to localize the hand bounding box, followed by a hand landmark model that regresses 21 3D spatial points "
         "(wrist, carpals, metacarpals, and phalanges)."),
        
        ("Step 3: Landmark Analysis & Spatial Normalization", 
         "Landmarks are extracted into pixel coordinates (x, y) alongside depth coordinates (z). Finger extension states are evaluated by checking "
         "whether fingertip landmarks (e.g., landmark 8 for index, 12 for middle) reside higher along the y-axis than their respective PIP joints (6, 10). "
         "To maintain scale invariance regardless of hand-to-camera distance, distances are normalized by the palm width (distance between landmarks 5 and 17)."),
        
        ("Step 4: Gesture Recognition Rules", 
         "Geometric rules interpret the finger configuration into supported control modes. An open palm triggers cursor navigation; a thumb-to-palm "
         "or thumb-to-index pinch initiates a left click; holding the pinch while moving enables dragging; curling the pinky finger triggers a right click; "
         "raising both index and middle fingers activates vertical scrolling; and a closed fist returns active states to neutral."),
        
        ("Step 5: Stability and Interaction Handling", 
         "To eliminate erratic jitter, the pipeline enforces a 4-consecutive-frame confirmation threshold before transitioning operational modes. "
         "Cursor velocity is smoothed using dynamic exponential smoothing (lerp), adjusting interpolation factors based on hand velocity. "
         "If tracking is momentarily interrupted by rapid motion or occlusions, an 8-frame grace period prevents abrupt mode drops."),
        
        ("Step 6: Desktop Action Execution", 
         "Interpreted commands are dispatched via PyAutoGUI. Screen coordinates are mapped from camera space to native OS screen resolution "
         "(e.g., 1920x1080) with boundary margins. PyCAW manipulates the Windows Audio Endpoint Volume for touch-free sound adjustments. "
         "Optional global hotkeys are monitored via pynput."),
        
        ("Step 7: Air Canvas Operation", 
         "When entering Air Canvas mode, the index fingertip acts as a virtual pen, appending points to active stroke paths. Raising index and middle "
         "fingers transforms the pointer into a geometric eraser. The top toolbar hosts color and brush size buttons, activated when the index pointer "
         "hovers continuously for 0.8 seconds (dwell click). A closed fist held for 1.5 seconds clears the canvas, and finished art can be exported as PNG."),
        
        ("Step 8: Automated Logic Testing", 
         "The core decision logic is covered by 24 automated unit tests developed in pytest. Synthetic landmark arrays simulate static hands, pinches, "
         "curls, and gestures without requiring a physical camera, verifying state transitions, smoothing filters, and volume bounds.")
    ]
    
    for stitle, sbody in steps:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.2
        r_st = p.add_run(stitle + ": ")
        r_st.bold = True
        r_st.font.color.rgb = SLATE_RGB
        p.add_run(sbody).font.size = Pt(10.5)
        
    # Embed Landmarks Diagram
    if os.path.exists("report_assets/hand_landmarks_gestures.png"):
        p_lmg = doc.add_paragraph()
        p_lmg.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_lmg.paragraph_format.space_before = Pt(8)
        p_lmg.paragraph_format.space_after = Pt(4)
        p_lmg.add_run().add_picture("report_assets/hand_landmarks_gestures.png", width=Inches(6.2))
        
        p_lmg_cap = doc.add_paragraph()
        p_lmg_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_lmg_cap.paragraph_format.space_after = Pt(12)
        r_lc = p_lmg_cap.add_run("Figure 2: MediaPipe 21 Hand Landmarks & Gesture Interpretation Schematic")
        r_lc.italic = True
        r_lc.font.size = Pt(9.5)
        r_lc.font.color.rgb = GRAY_RGB
        
    # Table 3: Gesture Rules
    p_t3_title = doc.add_paragraph()
    p_t3_title.paragraph_format.space_before = Pt(6)
    p_t3_title.paragraph_format.space_after = Pt(6)
    r_t3t = p_t3_title.add_run("Hand Gesture Geometric Rules and Corresponding Desktop Actions:")
    r_t3t.bold = True
    r_t3t.font.size = Pt(11)
    
    g_table = doc.add_table(rows=1, cols=4)
    g_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    g_table.autofit = False
    
    g_widths = [Inches(1.5), Inches(1.8), Inches(1.8), Inches(1.2)]
    for idx, (cell, w, title) in enumerate(zip(g_table.rows[0].cells, g_widths, ["Gesture Name", "Geometric Landmark Criteria", "Triggered Desktop Action", "Module"])):
        cell.width = w
        set_cell_background(cell, NAVY_HEX)
        set_cell_margins(cell, top=70, bottom=70, left=90, right=90)
        p = cell.paragraphs[0]
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(255, 255, 255)
        
    gestures_data = [
        ("Open Palm", "All 5 fingertips extended above PIP joints", "Smooth Cursor Positioning (Tracks Tip 8)", "PyAutoGUI"),
        ("Thumb-Index Pinch", "dist(4, 8) < 0.25 * palm_width", "Left Mouse Click / Select Item", "PyAutoGUI"),
        ("Hold Pinch + Move", "dist(4, 8) held below threshold during motion", "Click and Drag File / Window", "PyAutoGUI"),
        ("Pinky Finger Curl", "Pinky tip 20 positioned below PIP joint 18", "Right Mouse Click / Context Menu", "PyAutoGUI"),
        ("Index + Middle Raised", "Tips 8 & 12 extended, thumb tucked", "Vertical Scroll Up / Down", "PyAutoGUI"),
        ("Thumb-Index Distance", "Relative dist(4, 8) mapped across [0.2, 1.2]", "Adjust Windows Master System Volume", "PyCAW"),
        ("Index Pointer Mode", "Only index tip 8 extended, others curled", "Air Canvas: Draw Colored Stroke", "canvas.py"),
        ("Two-Finger Eraser", "Tips 8 & 12 extended on canvas area", "Air Canvas: Erase Nearby Strokes", "canvas.py"),
        ("Closed Fist (Hold)", "All fingertips curled into palm for 1.5s", "Clear Entire Canvas / Reset State", "canvas.py")
    ]
    for idx, (gname, gcrit, gact, gmod) in enumerate(gestures_data):
        row_cells = g_table.add_row().cells
        bg_col = "F8FAFC" if idx % 2 == 1 else "FFFFFF"
        for c_idx, (cell, w, val) in enumerate(zip(row_cells, g_widths, [gname, gcrit, gact, gmod])):
            cell.width = w
            set_cell_background(cell, bg_col)
            set_cell_margins(cell, top=50, bottom=50, left=90, right=90)
            p = cell.paragraphs[0]
            r = p.add_run(val)
            r.font.size = Pt(9.0)
            if c_idx == 0:
                r.bold = True
                r.font.color.rgb = NAVY_RGB
            else:
                r.font.color.rgb = BODY_RGB
                
    set_table_borders(g_table, color="CBD5E1")
    
    p_t3_cap = doc.add_paragraph()
    p_t3_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t3_cap.paragraph_format.space_before = Pt(6)
    p_t3_cap.paragraph_format.space_after = Pt(14)
    r_t3c = p_t3_cap.add_run("Table 3: Hand Gesture Geometric Rules and Corresponding Desktop Actions")
    r_t3c.italic = True
    r_t3c.font.size = Pt(9.5)
    r_t3c.font.color.rgb = GRAY_RGB

    doc.add_page_break()

    # Code Snippets in Methodology
    p_cs_title = doc.add_paragraph()
    p_cs_title.paragraph_format.space_before = Pt(6)
    p_cs_title.paragraph_format.space_after = Pt(6)
    r_cst = p_cs_title.add_run("Core Implementation Source Snippets:")
    r_cst.bold = True
    r_cst.font.size = Pt(12)
    r_cst.font.color.rgb = NAVY_RGB
    
    # Code 1: Landmark Extraction
    p_c1_t = doc.add_paragraph()
    p_c1_t.paragraph_format.space_after = Pt(3)
    p_c1_t.add_run("1. MediaPipe Hand Tracking & Landmark Extraction (HandTrackingModule.py)").bold = True
    
    code_hand = """import cv2
import mediapipe as mp

class HandDetector:
    def __init__(self, mode=False, max_hands=1, detection_con=0.7, track_con=0.6):
        self.mp_hands = mp.solutions.hands
        self.hands = self.mp_hands.Hands(
            static_image_mode=mode,
            max_num_hands=max_hands,
            min_detection_confidence=detection_con,
            min_tracking_confidence=track_con
        )
        self.mp_draw = mp.solutions.drawing_utils

    def find_hand_landmarks(self, frame, draw=True):
        img_rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        self.results = self.hands.process(img_rgb)
        lm_list = []

        if self.results.multi_hand_landmarks:
            my_hand = self.results.multi_hand_landmarks[0]
            h, w, c = frame.shape
            for id, lm in enumerate(my_hand.landmark):
                cx, cy = int(lm.x * w), int(lm.y * h)
                lm_list.append((id, cx, cy, lm.z))
            if draw:
                self.mp_draw.draw_landmarks(frame, my_hand, self.mp_hands.HAND_CONNECTIONS)
        return lm_list"""
    add_code_block(doc, code_hand)
    
    # Code 2: Gesture Mouse Action
    p_c2_t = doc.add_paragraph()
    p_c2_t.paragraph_format.space_after = Pt(3)
    p_c2_t.add_run("2. Gesture-to-Mouse Translation with Exponential Smoothing (Main.py)").bold = True
    
    code_mouse = """import math
import pyautogui
import numpy as np

class MouseController:
    def __init__(self, screen_w, screen_h, smooth_factor=5):
        self.sw, self.sh = screen_w, screen_h
        self.smooth = smooth_factor
        self.prev_x, self.prev_y = 0, 0

    def move_cursor(self, tip_x, tip_y, frame_w, frame_h, margin=60):
        # Map frame coordinates to screen coordinates with margins
        screen_x = np.interp(tip_x, [margin, frame_w - margin], [0, self.sw])
        screen_y = np.interp(tip_y, [margin, frame_h - margin], [0, self.sh])

        # Exponential smoothing: cur = prev + (target - prev) / smooth
        curr_x = self.prev_x + (screen_x - self.prev_x) / self.smooth
        curr_y = self.prev_y + (screen_y - self.prev_y) / self.smooth

        pyautogui.moveTo(curr_x, curr_y)
        self.prev_x, self.prev_y = curr_x, curr_y

    def check_pinch_click(self, thumb_tip, index_tip, palm_width, threshold_ratio=0.25):
        dist = math.hypot(thumb_tip[0] - index_tip[0], thumb_tip[1] - index_tip[1])
        if dist < (threshold_ratio * palm_width):
            pyautogui.click()
            return True
        return False"""
    add_code_block(doc, code_mouse)

    doc.add_page_break()

    # =========================================================================
    # SECTION 7: FEATURES OF THE SYSTEM
    # =========================================================================
    p_s7 = doc.add_paragraph()
    p_s7.paragraph_format.space_before = Pt(10)
    p_s7.paragraph_format.space_after = Pt(8)
    r_s7 = p_s7.add_run("7. Features of the System")
    r_s7.font.name = "Arial"
    r_s7.font.size = Pt(15)
    r_s7.bold = True
    r_s7.font.color.rgb = NAVY_RGB
    
    features_grouped = [
        ("Core Desktop Control Features", [
            ("Real-time Hand Tracking: ", "Low-latency hand detection and 21 landmark extraction operating continuously over webcam video."),
            ("Cursor Movement: ", "Responsive pointer positioning mapped to the user's index fingertip with adaptive velocity smoothing."),
            ("Left Click: ", "Triggered by an intuitive thumb-to-palm or thumb-to-index pinch gesture."),
            ("Drag and Drop: ", "Continuous holding of a pinch while moving enables file selection, icon dragging, and window repositioning."),
            ("Right Click: ", "Independent pinky-curl gesture simulating secondary mouse clicks for context menus."),
            ("Vertical Scrolling: ", "Simultaneous raising of index and middle fingers enables smooth up and down document scrolling."),
            ("Windows System Volume: ", "Real-time volume scaling proportional to the Euclidean distance between thumb and index fingertips relative to palm width.")
        ]),
        ("Air Canvas Virtual Drawing Features", [
            ("Touch-Free Drawing: ", "Virtual ink stroke generation tracking the isolated index fingertip in 2D space."),
            ("Dual-Finger Erasing: ", "Automatic eraser activation when both index and middle fingers are extended over drawing strokes."),
            ("Palette & Brush Selection: ", "Interactive toolbar supporting color switching and brush-size toggling via 0.8-second hover dwell."),
            ("Stroke Undo: ", "History stack maintaining previous strokes, allowing quick reversal of erroneous drawing segments."),
            ("Canvas Clearing: ", "Safety-gated canvas clearing triggered by holding a closed fist steadily for 1.5 seconds."),
            ("Image Export: ", "One-click export rendering finished sketches to PNG image files with clean white background composition.")
        ]),
        ("Interface and System Reliability Features", [
            ("Real-Time Camera View & Status Panel: ", "Integrated HUD overlay showing tracking confidence, active mode, and coordinate feedback."),
            ("On-Screen Gesture Guide: ", "Visual reference card illustrating supported finger configurations directly on the camera viewport."),
            ("Pause and Resume Controls: ", "Convenient controls allowing users to suspend and resume gesture tracking without closing the app."),
            ("Camera Resilience & Retry: ", "Automatic recovery handling when webcams are disconnected, busy, or temporarily unavailable.")
        ])
    ]
    
    for category_title, items in features_grouped:
        p_c = doc.add_paragraph()
        p_c.paragraph_format.space_before = Pt(8)
        p_c.paragraph_format.space_after = Pt(4)
        r_c = p_c.add_run(category_title)
        r_c.font.size = Pt(12)
        r_c.bold = True
        r_c.font.color.rgb = SLATE_RGB
        
        for item_title, item_desc in items:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.2
            p.paragraph_format.left_indent = Inches(0.25)
            r_it = p.add_run("• " + item_title)
            r_it.bold = True
            r_it.font.color.rgb = NAVY_RGB
            p.add_run(item_desc).font.size = Pt(10.5)

    # =========================================================================
    # SECTION 8: RESULTS
    # =========================================================================
    p_s8 = doc.add_paragraph()
    p_s8.paragraph_format.space_before = Pt(16)
    p_s8.paragraph_format.space_after = Pt(8)
    r_s8 = p_s8.add_run("8. Results and Performance Evaluation")
    r_s8.font.name = "Arial"
    r_s8.font.size = Pt(15)
    r_s8.bold = True
    r_s8.font.color.rgb = NAVY_RGB
    
    p_s8_desc = doc.add_paragraph()
    p_s8_desc.paragraph_format.space_after = Pt(10)
    p_s8_desc.paragraph_format.line_spacing = 1.25
    p_s8_desc.add_run(
        "The implemented application successfully integrates live webcam acquisition, deep learning landmark detection, "
        "rule-based gesture interpretation, and OS-level desktop automation into a unified interactive tool. "
        "The system provides stable cursor control, mouse actions, scrolling, audio control, and virtual whiteboard functionality.\n\n"
        "To rigorously validate the software architecture, the project includes an automated test suite containing 24 unit and integration tests "
        "powered by pytest. The tests inject synthetic hand landmark matrices and evaluate logic with mocked mouse and audio endpoints, "
        "verifying edge cases without requiring live webcam presence, as summarized in Table 4:"
    )
    
    # Table 4: Automated Tests
    t_table = doc.add_table(rows=1, cols=4)
    t_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_table.autofit = False
    
    t_w = [Inches(1.8), Inches(1.1), Inches(2.2), Inches(1.2)]
    for idx, (cell, w, title) in enumerate(zip(t_table.rows[0].cells, t_w, ["Test Module / Target", "Test Count", "Validated Functional Logic", "Status"])):
        cell.width = w
        set_cell_background(cell, NAVY_HEX)
        set_cell_margins(cell, top=70, bottom=70, left=90, right=90)
        p = cell.paragraphs[0]
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(255, 255, 255)
        
    test_rows = [
        ("Gesture Classification", "6 tests", "Validates open palm, pinch, pinky curl, two-finger raise, and fist detection.", "PASSED"),
        ("Cursor Movement & Smoothing", "4 tests", "Tests screen coordinate interpolation and velocity-based smoothing convergence.", "PASSED"),
        ("Mouse Click & Drag Logic", "4 tests", "Verifies click generation, drag initiation, and release thresholds.", "PASSED"),
        ("Volume & Scroll Handlers", "3 tests", "Verifies distance-to-decibel mapping and vertical scroll event generation.", "PASSED"),
        ("Air Canvas Stroke Engine", "4 tests", "Tests point insertion, stroke undo stack, color selection, and image export.", "PASSED"),
        ("UI & Camera Error Recovery", "3 tests", "Validates 8-frame grace period and graceful camera reconnection handling.", "PASSED")
    ]
    for idx, (tmod, tcnt, tlog, tstat) in enumerate(test_rows):
        row_cells = t_table.add_row().cells
        bg_col = "F8FAFC" if idx % 2 == 1 else "FFFFFF"
        for c_idx, (cell, w, val) in enumerate(zip(row_cells, t_w, [tmod, tcnt, tlog, tstat])):
            cell.width = w
            set_cell_background(cell, bg_col)
            set_cell_margins(cell, top=50, bottom=50, left=90, right=90)
            p = cell.paragraphs[0]
            r = p.add_run(val)
            r.font.size = Pt(9.0)
            if c_idx == 0:
                r.bold = True
                r.font.color.rgb = NAVY_RGB
            elif c_idx == 3:
                r.bold = True
                r.font.color.rgb = RGBColor(46, 125, 50)
            else:
                r.font.color.rgb = BODY_RGB
                
    set_table_borders(t_table, color="CBD5E1")
    
    p_t4_cap = doc.add_paragraph()
    p_t4_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t4_cap.paragraph_format.space_before = Pt(6)
    p_t4_cap.paragraph_format.space_after = Pt(10)
    r_t4c = p_t4_cap.add_run("Table 4: Automated Test Suite Coverage (24 Unit and Integration Tests)")
    r_t4c.italic = True
    r_t4c.font.size = Pt(9.5)
    r_t4c.font.color.rgb = GRAY_RGB
    
    p_s8_disc = doc.add_paragraph()
    p_s8_disc.paragraph_format.space_after = Pt(12)
    p_s8_disc.paragraph_format.line_spacing = 1.25
    p_s8_disc.add_run(
        "Important Note on Empirical Benchmarks: The automated test suite rigorously exercises all algorithmic state transitions "
        "and numerical bounds. However, formal real-world recognition accuracy percentages, frame-rate latency under varied CPU loads, "
        "and human-subject usability trials have not been claimed in this project. Such measurements require dedicated multi-user trials "
        "conducted across varying camera models, background illuminations, and hardware specifications."
    )

    doc.add_page_break()

    # =========================================================================
    # SECTIONS 9 - 13: ADVANTAGES, LIMITATIONS, FUTURE WORK, CONCLUSION, REFS
    # =========================================================================
    # 9. Advantages
    p_s9 = doc.add_paragraph()
    p_s9.paragraph_format.space_before = Pt(10)
    p_s9.paragraph_format.space_after = Pt(6)
    r_s9 = p_s9.add_run("9. Advantages")
    r_s9.font.name = "Arial"
    r_s9.font.size = Pt(15)
    r_s9.bold = True
    r_s9.font.color.rgb = NAVY_RGB
    
    adv_pts = [
        "Enables touch-free, sanitary human-computer interaction for presentation, healthcare, and demonstration contexts.",
        "Leverages Google's lightweight, pre-trained MediaPipe solution, operating efficiently on standard CPU without dedicated GPUs.",
        "Unifies mouse control, vertical scrolling, Windows master volume adjustment, and whiteboard sketching in a single application.",
        "Includes a full-featured Air Canvas interface with real-time drawing, erasing, color palettes, and PNG image saving.",
        "Implements palm-relative distance metrics to achieve scale invariance across varying hand-to-camera distances.",
        "Employs dynamic exponential smoothing and 4-frame confirmation thresholds to eliminate cursor tremor and false mode changes.",
        "Maintains high software reliability through 24 automated unit tests covering core control algorithms."
    ]
    for pt in adv_pts:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.left_indent = Inches(0.25)
        p.add_run("• ").bold = True
        p.add_run(pt).font.size = Pt(10.5)

    # 10. Limitations
    p_s10 = doc.add_paragraph()
    p_s10.paragraph_format.space_before = Pt(14)
    p_s10.paragraph_format.space_after = Pt(6)
    r_s10 = p_s10.add_run("10. Limitations")
    r_s10.font.name = "Arial"
    r_s10.font.size = Pt(15)
    r_s10.bold = True
    r_s10.font.color.rgb = NAVY_RGB
    
    lim_pts = [
        "Strict dependence on a connected, functional optical webcam with adequate resolution and frame rate.",
        "Susceptibility to severe ambient lighting variations, backlighting, underexposure, and complex patterned backgrounds.",
        "Hand occlusions (such as fingers obscuring each other) or extreme non-frontal hand orientations can disrupt landmark detection.",
        "Gesture vocabulary is restricted to predefined rule-based heuristics rather than continuous vocabulary learning.",
        "Operating system integration is currently Windows-centric, particularly for the PyCAW Core Audio volume controller.",
        "Automated unit tests with synthetic coordinates do not completely substitute for extensive real-world user cohort evaluations.",
        "The built-in PyAutoGUI corner fail-safe mechanism is disabled in the current build to ensure uninterrupted corner navigation."
    ]
    for pt in lim_pts:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.left_indent = Inches(0.25)
        p.add_run("• ").bold = True
        p.add_run(pt).font.size = Pt(10.5)

    # 11. Future Enhancements
    p_s11 = doc.add_paragraph()
    p_s11.paragraph_format.space_before = Pt(14)
    p_s11.paragraph_format.space_after = Pt(6)
    r_s11 = p_s11.add_run("11. Future Enhancements")
    r_s11.font.name = "Arial"
    r_s11.font.size = Pt(15)
    r_s11.bold = True
    r_s11.font.color.rgb = NAVY_RGB
    
    fut_pts = [
        "Conduct formal human-computer interaction user studies to benchmark gesture-wise precision, recall, and interaction fatigue.",
        "Implement a dedicated emergency-stop mechanism or customizable fail-safe gesture to quickly abort automated inputs.",
        "Extend tracking capabilities to support dual-hand bimanual interaction (e.g., pinch-to-zoom, dual-handed window rotation).",
        "Introduce user-specific calibration wizards to adapt landmark distance thresholds to individual hand anatomies.",
        "Train an end-to-end recurrent neural network (LSTM/GRU) or Transformer classifier on spatial landmark sequences for complex temporal gestures.",
        "Integrate adaptive histogram equalization (CLAHE) to enhance landmark detection resilience in low-light environments.",
        "Refactor audio and mouse drivers into platform-agnostic abstraction layers to support Linux and macOS environments.",
        "Combine multi-modal interaction by coupling speech recognition voice commands with spatial hand gestures."
    ]
    for pt in fut_pts:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.left_indent = Inches(0.25)
        p.add_run("• ").bold = True
        p.add_run(pt).font.size = Pt(10.5)

    doc.add_page_break()

    # 12. Conclusion
    p_s12 = doc.add_paragraph()
    p_s12.paragraph_format.space_before = Pt(10)
    p_s12.paragraph_format.space_after = Pt(6)
    r_s12 = p_s12.add_run("12. Conclusion")
    r_s12.font.name = "Arial"
    r_s12.font.size = Pt(15)
    r_s12.bold = True
    r_s12.font.color.rgb = NAVY_RGB
    
    p_conc = doc.add_paragraph()
    p_conc.paragraph_format.space_after = Pt(14)
    p_conc.paragraph_format.line_spacing = 1.25
    p_conc.add_run(
        "The Hand Gesture Controller demonstrates how computer vision and spatial hand landmark tracking can be effectively "
        "leveraged to construct an intuitive, touch-free human-computer desktop interface on commodity consumer hardware. "
        "By fusing OpenCV video processing, Google MediaPipe's pre-trained deep hand landmark regressor, and custom rule-based geometric "
        "decision engines, the application successfully provides responsive cursor navigation, clicking, dragging, scrolling, "
        "Windows system volume regulation, and an interactive Air Canvas.\n\n"
        "The project exemplifies the seamless integration of computer vision, numerical linear algebra, desktop automation, "
        "and graphical user interface design into a clean, modular Python codebase. The automated test suite validates the integrity "
        "of critical control logic and state machines, laying a solid engineering foundation for future multi-modal accessibility systems."
    )

    # 13. References
    p_s13 = doc.add_paragraph()
    p_s13.paragraph_format.space_before = Pt(14)
    p_s13.paragraph_format.space_after = Pt(8)
    r_s13 = p_s13.add_run("13. References")
    r_s13.font.name = "Arial"
    r_s13.font.size = Pt(15)
    r_s13.bold = True
    r_s13.font.color.rgb = NAVY_RGB
    
    refs = [
        "OpenCV Documentation and Computer Vision Library. (2024). Open Source Computer Vision Library Reference Manual. Available: https://docs.opencv.org/",
        "Google MediaPipe Team. (2024). MediaPipe Hand Landmarker: On-Device Real-Time Hand Landmark Detection. Google AI for Developers. Available: https://ai.google.dev/edge/mediapipe/solutions/vision/hand_landmarker",
        "NumPy Developers. (2024). NumPy Reference Guide and Multidimensional Array Processing. Available: https://numpy.org/doc/",
        "Sweigart, A. (2024). PyAutoGUI: Cross-Platform GUI Automation for Python. ReadTheDocs. Available: https://pyautogui.readthedocs.io/",
        "Moses, P. (2024). pynput: Keyboard and Mouse Event Monitoring and Simulation in Python. Available: https://pynput.readthedocs.io/",
        "pytest Development Team. (2024). pytest: Simple, Powerful Testing with Python. Available: https://docs.pytest.org/",
        "Andre, J. (2024). PyCAW: Python Core Audio Windows Library for Endpoint Volume Control. GitHub Repository: https://github.com/AndreMiras/pycaw",
        "Bradski, G. (2000). The OpenCV Library. Dr. Dobb's Journal of Software Tools, 25(11), pp. 120-125.",
        "Lugaresi, C., et al. (2019). MediaPipe: A Framework for Building Perception Pipelines. arXiv preprint arXiv:1906.08172.",
        "Project Source Code, User Guide, and Architecture Documentation (Main.py, HandTrackingModule.py, canvas.py, ui.py, README.md, USER_GUIDE.md)."
    ]
    
    for idx, ref in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.left_indent = Inches(0.35)
        p.paragraph_format.first_line_indent = Inches(-0.35)
        
        r_num = p.add_run(f"[{idx}] ")
        r_num.bold = True
        r_num.font.color.rgb = NAVY_RGB
        p.add_run(ref).font.size = Pt(10.0)

    out_file = "Hand_Gesture_Controller_Project_Report.docx"
    doc.save(out_file)
    print(f"Report successfully saved to: {out_file}")

if __name__ == "__main__":
    build_report()
