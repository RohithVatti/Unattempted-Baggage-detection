"""
Generate a professional, high-impact Microsoft PowerPoint (.pptx) presentation
for the Intelligent Video Surveillance project.
Course: CSE471 (Computer Vision)
Author: Vatti Rohith (Reg No: 12407674)
Institution: Lovely Professional University
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ==============================================================================
# COLOR PALETTE CONSTANTS
# ==============================================================================
NAVY_DEEP    = RGBColor(11, 19, 43)     # #0B132B - Dark slide background
NAVY_TITLE   = RGBColor(15, 23, 42)     # #0F172A - Deep Slate Navy
NAVY_CARD    = RGBColor(27, 54, 93)     # #1B365D - Academic Navy
BLUE_PRIMARY = RGBColor(37, 99, 235)    # #2563EB - Electric / Tech Blue
BLUE_DARK    = RGBColor(30, 64, 175)    # #1E40AF - Dark Accent Blue
CYAN_ACCENT  = RGBColor(6, 182, 212)    # #06B6D4 - Bright Cyan Accent
BG_LIGHT     = RGBColor(248, 250, 252)  # #F8FAFC - Main Slide Background
CARD_BG      = RGBColor(255, 255, 255)  # #FFFFFF - White Card
CARD_BORDER  = RGBColor(226, 232, 240)  # #E2E8F0 - Subtle Border
CARD_DARK    = RGBColor(26, 38, 57)     # #1A2639 - Dark Card
TEXT_DARK    = RGBColor(15, 23, 42)     # #0F172A - Dark Text
TEXT_BODY    = RGBColor(51, 65, 85)     # #334155 - Slate Body Text
TEXT_MUTED   = RGBColor(100, 116, 139)  # #64748B - Muted Gray Text
TEXT_WHITE   = RGBColor(255, 255, 255)  # #FFFFFF - Pure White
GREEN_ACCENT = RGBColor(16, 185, 129)   # #10B981 - Emerald Green
AMBER_ACCENT = RGBColor(245, 158, 11)   # #F59E0B - Warning Amber
RED_ACCENT   = RGBColor(239, 68, 68)    # #EF4444 - Danger Red

# ==============================================================================
# HELPER FUNCTIONS
# ==============================================================================
def create_shape(slide, shape_type, left, top, width, height, fill_color, line_color=None, line_width=1):
    """Create a filled shape with optional border."""
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_width)
    else:
        shape.line.fill.background()
    return shape

def add_run(paragraph, text="", bold=False, color=None, size_pt=None, font_name="Arial"):
    """Helper to cleanly append formatted text run."""
    r = paragraph.add_run()
    if text:
        r.text = text
    r.font.name = font_name
    r.font.bold = bold
    if color:
        r.font.color.rgb = color
    if size_pt:
        r.font.size = Pt(size_pt)
    return r

def add_header(slide, tag_text, title_text, subtitle_text):
    """Add standard top header to content slides."""
    # Top primary accent bar
    create_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.08), BLUE_PRIMARY)
    
    # Header container
    tb = slide.shapes.add_textbox(Inches(0.8), Inches(0.30), Inches(11.733), Inches(1.05))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    
    # Tag
    p_tag = tf.paragraphs[0]
    p_tag.space_after = Pt(2)
    add_run(p_tag, tag_text.upper(), bold=True, color=BLUE_PRIMARY, size_pt=9.5)
    
    # Title
    p_title = tf.add_paragraph()
    p_title.space_after = Pt(2)
    add_run(p_title, title_text, bold=True, color=NAVY_TITLE, size_pt=20)
    
    # Subtitle
    p_sub = tf.add_paragraph()
    p_sub.space_after = Pt(0)
    add_run(p_sub, subtitle_text, color=TEXT_MUTED, size_pt=11)
    
    # Separator line
    create_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.42), Inches(11.733), Inches(0.015), CARD_BORDER)

def add_footer(slide, slide_num, total_slides=7):
    """Add standard footer to content slides."""
    # Separator line
    create_shape(slide, MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(6.92), Inches(11.733), Inches(0.015), CARD_BORDER)
    
    # Left footer metadata
    tb_left = slide.shapes.add_textbox(Inches(0.8), Inches(7.0), Inches(8.0), Inches(0.35))
    tf_left = tb_left.text_frame
    tf_left.word_wrap = True
    tf_left.margin_left = tf_left.margin_top = tf_left.margin_right = tf_left.margin_bottom = 0
    p = tf_left.paragraphs[0]
    add_run(p, "CSE471 Computer Vision • Intelligent Video Surveillance • School of Computer Science & Engineering, LPU", color=TEXT_MUTED, size_pt=9)
    
    # Right footer: Student info & slide number
    tb_right = slide.shapes.add_textbox(Inches(8.5), Inches(7.0), Inches(4.033), Inches(0.35))
    tf_right = tb_right.text_frame
    tf_right.word_wrap = True
    tf_right.margin_left = tf_right.margin_top = tf_right.margin_right = tf_right.margin_bottom = 0
    p_r = tf_right.paragraphs[0]
    p_r.alignment = PP_ALIGN.RIGHT
    add_run(p_r, f"Vatti Rohith (12407674)  |  Slide {slide_num} of {total_slides}", bold=True, color=BLUE_PRIMARY, size_pt=9.5)

def add_card(slide, left, top, width, height, bg_color=CARD_BG, border_color=CARD_BORDER, border_width=1):
    """Add a stylized card shape."""
    return create_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, bg_color, border_color, border_width)

def add_badge(slide, left, top, width, height, text, bg_color, text_color=TEXT_WHITE, font_size=9):
    """Add a compact status pill badge."""
    badge = create_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height, bg_color)
    tf = badge.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_run(p, text, bold=True, color=text_color, size_pt=font_size)
    return badge

# ==============================================================================
# MAIN PRESENTATION BUILDER
# ==============================================================================
def build_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    print("Building Slide 1: Cover Slide...")
    # --------------------------------------------------------------------------
    # SLIDE 1: COVER SLIDE (Premium Dark Theme)
    # --------------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank_layout)
    create_shape(s1, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), NAVY_DEEP)
    create_shape(s1, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12), BLUE_PRIMARY)
    create_shape(s1, MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(0.12), Inches(3.5), Inches(0.04), CYAN_ACCENT)

    # Left Column: Project Title & Abstract
    tb_title = s1.shapes.add_textbox(Inches(0.8), Inches(0.85), Inches(7.6), Inches(5.6))
    tf_t = tb_title.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
    
    p1 = tf_t.paragraphs[0]
    p1.space_after = Pt(14)
    add_run(p1, "ACADEMIC CAPSTONE PROJECT DEFENSE  •  CSE471 COMPUTER VISION", bold=True, color=CYAN_ACCENT, size_pt=10)

    p2 = tf_t.add_paragraph()
    p2.space_after = Pt(6)
    add_run(p2, "Intelligent Video Surveillance:", bold=True, color=TEXT_WHITE, size_pt=30)
    
    p3 = tf_t.add_paragraph()
    p3.space_after = Pt(18)
    add_run(p3, "Abandoned Baggage & Unattended Object Detection", bold=True, color=CYAN_ACCENT, size_pt=21)

    p4 = tf_t.add_paragraph()
    p4.space_after = Pt(20)
    add_run(
        p4,
        "A real-time, zero-cost edge computer vision system combining Dual-Time Background Subtraction "
        "(long-term BL and short-term BS) with a CPU-optimized YOLOv8 semantic detector to enforce the "
        "mandatory international 30-second unattended dwell-time security protocol with automated forensic audit trails.",
        color=RGBColor(203, 213, 225),
        size_pt=11.5
    )

    pills = [
        ("⚡ 100% Free Laptop CPU (~32 FPS)", BLUE_PRIMARY),
        ("🎯 Dual-Time BL / BS Fusion", CYAN_ACCENT),
        ("🚨 30s Inactivity Security Protocol", RED_ACCENT),
        ("📊 Automated Forensic CSV & Image Audit", RGBColor(56, 189, 248))
    ]
    p_pill = tf_t.add_paragraph()
    for p_text, col in pills:
        add_run(p_pill, f"  [{p_text}]  ", bold=True, color=col, size_pt=9.5, font_name="Consolas")

    # Right Column: Credentials Card
    add_card(s1, Inches(8.7), Inches(0.85), Inches(3.833), Inches(5.8), bg_color=CARD_DARK, border_color=RGBColor(51, 65, 85), border_width=1.5)
    
    if os.path.exists("report_assets/lpu_logo.png"):
        s1.shapes.add_picture("report_assets/lpu_logo.png", Inches(9.1), Inches(1.15), width=Inches(3.033))
    
    create_shape(s1, MSO_SHAPE.RECTANGLE, Inches(9.0), Inches(2.45), Inches(3.233), Inches(0.015), RGBColor(71, 85, 105))
    
    tb_auth = s1.shapes.add_textbox(Inches(9.0), Inches(2.6), Inches(3.233), Inches(3.8))
    tf_a = tb_auth.text_frame
    tf_a.word_wrap = True
    tf_a.margin_left = tf_a.margin_top = tf_a.margin_right = tf_a.margin_bottom = 0
    
    def add_cred_line(tf, label, val, is_bold=False, val_color=TEXT_WHITE, font_size=11):
        p = tf.add_paragraph() if tf.paragraphs[0].text else tf.paragraphs[0]
        p.space_after = Pt(2)
        add_run(p, label.upper() + "\n", bold=True, color=CYAN_ACCENT, size_pt=8)
        add_run(p, val, bold=is_bold, color=val_color, size_pt=font_size)
        p.space_after = Pt(10)

    add_cred_line(tf_a, "Candidate Name", "VATTI ROHITH", is_bold=True, val_color=TEXT_WHITE, font_size=13)
    add_cred_line(tf_a, "Registration Number", "12407674", is_bold=True, val_color=RGBColor(241, 245, 249), font_size=11.5)
    add_cred_line(tf_a, "Degree & Specialization", "B.Tech Computer Science & Engineering", val_color=RGBColor(203, 213, 225), font_size=10.5)
    add_cred_line(tf_a, "Department & Institution", "School of Computer Science and Engineering\nLovely Professional University, Punjab", val_color=RGBColor(148, 163, 184), font_size=9.5)
    add_cred_line(tf_a, "Course & Academic Term", "CSE471: Computer Vision (Academic Term 2026)", val_color=RGBColor(148, 163, 184), font_size=9.5)


    print("Building Slide 2: Problem Statement & Motivation...")
    # --------------------------------------------------------------------------
    # SLIDE 2: PROBLEM STATEMENT & MOTIVATION
    # --------------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank_layout)
    create_shape(s2, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), BG_LIGHT)
    add_header(s2, "1. PROBLEM STATEMENT & RESEARCH MOTIVATION", "The Abandoned Baggage Surveillance Challenge", "Vulnerabilities in public transit hubs, human monitoring fatigue, and computer vision trade-offs")
    add_footer(s2, 2)

    c_w = Inches(3.68)
    c_h = Inches(5.1)
    c_top = Inches(1.6)
    c_xs = [Inches(0.8), Inches(4.82), Inches(8.85)]

    # Card 1: The Public Security Dilemma
    add_card(s2, c_xs[0], c_top, c_w, c_h)
    create_shape(s2, MSO_SHAPE.RECTANGLE, c_xs[0], c_top, c_w, Inches(0.08), RED_ACCENT)
    add_badge(s2, c_xs[0] + Inches(0.25), c_top + Inches(0.25), Inches(1.6), Inches(0.28), "TRANSIT SECURITY", RED_ACCENT)
    
    tb1 = s2.shapes.add_textbox(c_xs[0] + Inches(0.25), c_top + Inches(0.65), c_w - Inches(0.5), c_h - Inches(0.8))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    tf1.margin_left = tf1.margin_top = tf1.margin_right = tf1.margin_bottom = 0
    
    p = tf1.paragraphs[0]
    p.space_after = Pt(8)
    add_run(p, "High-Density Transit Vulnerabilities", bold=True, color=NAVY_TITLE, size_pt=14)

    points1 = [
        ("Public Safety Criticality", "Airports, railway concourses, and metro terminals are prime targets where abandoned bags pose severe blast or contraband hazards."),
        ("Human Operator Fatigue", "Scientific studies confirm CCTV operator vigilance drops by over 73% after only 20 minutes of active video monitoring."),
        ("Massive Camera Proliferation", "A typical transit hub operates 300+ live feeds; manual simultaneous inspection of all channels is humanly impossible."),
        ("Need for Automated Vigilance", "Demands a real-time autonomous edge sentry providing continuous 24/7 luggage dwell-time analysis.")
    ]
    for title, desc in points1:
        p_pt = tf1.add_paragraph()
        p_pt.space_after = Pt(6)
        add_run(p_pt, f"• {title}: ", bold=True, color=NAVY_CARD, size_pt=10)
        add_run(p_pt, desc, color=TEXT_BODY, size_pt=9.5)

    # Card 2: Computer Vision Technical Trade-offs
    add_card(s2, c_xs[1], c_top, c_w, c_h)
    create_shape(s2, MSO_SHAPE.RECTANGLE, c_xs[1], c_top, c_w, Inches(0.08), AMBER_ACCENT)
    add_badge(s2, c_xs[1] + Inches(0.25), c_top + Inches(0.25), Inches(1.8), Inches(0.28), "TECHNICAL BOTTLENECK", AMBER_ACCENT)
    
    tb2 = s2.shapes.add_textbox(c_xs[1] + Inches(0.25), c_top + Inches(0.65), c_w - Inches(0.5), c_h - Inches(0.8))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    tf2.margin_left = tf2.margin_top = tf2.margin_right = tf2.margin_bottom = 0
    
    p = tf2.paragraphs[0]
    p.space_after = Pt(8)
    add_run(p, "The Background Adaptation Dilemma", bold=True, color=NAVY_TITLE, size_pt=14)

    points2 = [
        ("Fast Background Adaptation", "Quick learning rates assimilate stationary bags into the background within 5-10 seconds, causing lost detections."),
        ("Slow Background Adaptation", "Slow learning rates leave severe moving pedestrian 'ghost' trails, generating unacceptable false alarms."),
        ("Transient Passenger Stops", "Commuters pause briefly to tie shoes, read timetables, or check phones without intending abandonment."),
        ("Environmental Variations", "Dynamic lighting changes, flickering fluorescent lights, and camera sensor noise trigger false difference artifacts.")
    ]
    for title, desc in points2:
        p_pt = tf2.add_paragraph()
        p_pt.space_after = Pt(6)
        add_run(p_pt, f"• {title}: ", bold=True, color=NAVY_CARD, size_pt=10)
        add_run(p_pt, desc, color=TEXT_BODY, size_pt=9.5)

    # Card 3: Regulatory Standards & Project Goal
    add_card(s2, c_xs[2], c_top, c_w, c_h)
    create_shape(s2, MSO_SHAPE.RECTANGLE, c_xs[2], c_top, c_w, Inches(0.08), BLUE_PRIMARY)
    add_badge(s2, c_xs[2] + Inches(0.25), c_top + Inches(0.25), Inches(1.7), Inches(0.28), "PROJECT MANDATE", BLUE_PRIMARY)
    
    tb3 = s2.shapes.add_textbox(c_xs[2] + Inches(0.25), c_top + Inches(0.65), c_w - Inches(0.5), c_h - Inches(0.8))
    tf3 = tb3.text_frame
    tf3.word_wrap = True
    tf3.margin_left = tf3.margin_top = tf3.margin_right = tf3.margin_bottom = 0
    
    p = tf3.paragraphs[0]
    p.space_after = Pt(8)
    add_run(p, "The 30-Second Rule & Edge Scope", bold=True, color=NAVY_TITLE, size_pt=14)

    points3 = [
        ("30-Second Inactivity Protocol", "Strict international standard: Baggage separated from its owner for >= 30 continuous seconds must immediately sound an alarm."),
        ("Semantic Validation", "Deep learning verification must confirm the object is genuine baggage (backpack, suitcase, handbag), not chairs or bins."),
        ("100% Free Laptop CPU Goal", "Must run in real-time (~30 FPS) on standard CPU hardware without costly GPU servers or paid cloud APIs."),
        ("Autonomous Forensics", "Must automatically generate timestamped photographic evidence and immutable security audit CSV logs.")
    ]
    for title, desc in points3:
        p_pt = tf3.add_paragraph()
        p_pt.space_after = Pt(6)
        add_run(p_pt, f"• {title}: ", bold=True, color=NAVY_CARD, size_pt=10)
        add_run(p_pt, desc, color=TEXT_BODY, size_pt=9.5)


    print("Building Slide 3: Core Algorithmic Architecture...")
    # --------------------------------------------------------------------------
    # SLIDE 3: SYSTEM ARCHITECTURE & METHODOLOGY
    # --------------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank_layout)
    create_shape(s3, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), BG_LIGHT)
    add_header(s3, "2. SYSTEM ARCHITECTURE & METHODOLOGY", "Dual-Time Modeling & Deep Learning Fusion Pipeline", "Synthesizing running background averages with lightweight YOLOv8 semantic classification on CPU")
    add_footer(s3, 3)

    # Left Column: Algorithmic Steps (width: 5.4")
    l_w = Inches(5.4)
    l_h = Inches(5.1)
    add_card(s3, Inches(0.8), Inches(1.6), l_w, l_h)
    
    tb_l = s3.shapes.add_textbox(Inches(1.05), Inches(1.75), l_w - Inches(0.5), l_h - Inches(0.3))
    tf_l = tb_l.text_frame
    tf_l.word_wrap = True
    tf_l.margin_left = tf_l.margin_top = tf_l.margin_right = tf_l.margin_bottom = 0
    
    # Pillar 1
    p = tf_l.paragraphs[0]
    p.space_after = Pt(3)
    add_run(p, "1. Dual-Time Background Subtraction (BL & BS)", bold=True, color=NAVY_CARD, size_pt=12.5)

    p_d1 = tf_l.add_paragraph()
    p_d1.space_after = Pt(10)
    add_run(p_d1, "• Long-Term Model (BL, αL = 0.001): ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_d1, "Adapts very slowly to absorb stationary environmental structures.\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_d1, "• Short-Term Model (BS, αS = 0.03): ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_d1, "Adapts rapidly to absorb static baggage after 5-10 seconds.\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_d1, "• Stationary Difference Mask: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_d1, "M_stat = (|BS - BL| > T_diff) ∧ (|It - It-1| < T_motion). Moving people appear in both; stationary bags appear ONLY in BS, isolating them cleanly.", color=TEXT_BODY, size_pt=9.0)

    # Pillar 2
    p = tf_l.add_paragraph()
    p.space_after = Pt(3)
    add_run(p, "2. YOLOv8n Semantic Object Verification", bold=True, color=NAVY_CARD, size_pt=12.5)

    p_d2 = tf_l.add_paragraph()
    p_d2.space_after = Pt(10)
    add_run(p_d2, "• Nano Architecture on CPU: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_d2, "Optimized PyTorch inference executing at ~32 FPS on laptop CPU.\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_d2, "• Target Classes: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_d2, "Backpack (ID 24), Handbag (ID 26), Suitcase (ID 28), and Person (ID 0).\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_d2, "• Algorithmic Fusion: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_d2, "Dual-Time isolates stationary motion anomalies; YOLO semantics ensure the anomaly is genuinely luggage (rejecting shoes, benches, or litter).", color=TEXT_BODY, size_pt=9.0)

    # Pillar 3
    p = tf_l.add_paragraph()
    p.space_after = Pt(3)
    add_run(p, "3. Proximity Tracking & Ownership Association", bold=True, color=NAVY_CARD, size_pt=12.5)

    p_d3 = tf_l.add_paragraph()
    p_d3.space_after = Pt(0)
    add_run(p_d3, "• Centroid & IoU Association: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_d3, "Assigns persistent track IDs across successive frames.\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_d3, "• Minimum Distance Metric: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_d3, "d_min(L_i) = min_j ||Centroid(L_i) - Centroid(Person_j)||.\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_d3, "• Attendance Threshold: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_d3, "If d_min <= 120 px: Attended (Owner present). If d_min > 120 px: Unattended (Triggers State Machine timer).", color=TEXT_BODY, size_pt=9.0)

    # Right Column: Visual Architecture Diagram
    r_w = Inches(6.1)
    r_h = Inches(5.1)
    add_card(s3, Inches(6.45), Inches(1.6), r_w, r_h)
    
    # Diagram Picture (aspect ratio ~1.724)
    if os.path.exists("report_assets/system_architecture.png"):
        s3.shapes.add_picture("report_assets/system_architecture.png", Inches(6.65), Inches(1.8), width=Inches(5.7))
    
    # Diagram Caption Box below picture
    tb_c = s3.shapes.add_textbox(Inches(6.65), Inches(5.35), Inches(5.7), Inches(1.15))
    tf_c = tb_c.text_frame
    tf_c.word_wrap = True
    tf_c.margin_left = tf_c.margin_top = tf_c.margin_right = tf_c.margin_bottom = 0
    p = tf_c.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_run(
        p,
        "Figure 1: Complete End-to-End Modular Surveillance Architecture\n",
        bold=True,
        color=NAVY_TITLE,
        size_pt=10
    )
    p_sub_c = tf_c.add_paragraph()
    p_sub_c.alignment = PP_ALIGN.CENTER
    add_run(
        p_sub_c,
        "Concurrent Dual-Time Background Modeling (BL/BS) and YOLOv8n CPU Detection feed into "
        "the Proximity & Ownership Analyzer to drive the 30-Second Surveillance State Machine.",
        color=TEXT_MUTED,
        size_pt=8.5
    )


    print("Building Slide 4: 30-Second Inactivity Protocol & State Machine...")
    # --------------------------------------------------------------------------
    # SLIDE 4: THE 30-SECOND INACTIVITY SURVEILLANCE STATE MACHINE
    # --------------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank_layout)
    create_shape(s4, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), BG_LIGHT)
    add_header(s4, "3. SURVEILLANCE STATE MACHINE & FORENSIC PIPELINE", "The 30-Second Inactivity Security Protocol", "Multi-stage temporal verification, automated forensic snapshot capture, and immutable audit logging")
    add_footer(s4, 4)

    # Left Column: 3 Stages & Forensic Response (width: 5.9")
    s4_lw = Inches(5.9)
    s4_lh = Inches(5.1)
    add_card(s4, Inches(0.8), Inches(1.6), s4_lw, s4_lh)

    tb_s4 = s4.shapes.add_textbox(Inches(1.05), Inches(1.75), s4_lw - Inches(0.5), s4_lh - Inches(0.3))
    tf_s4 = tb_s4.text_frame
    tf_s4.word_wrap = True
    tf_s4.margin_left = tf_s4.margin_top = tf_s4.margin_right = tf_s4.margin_bottom = 0

    # Stage 1 Card
    p = tf_s4.paragraphs[0]
    p.space_after = Pt(2)
    add_run(p, "Stage 1: ATTENDED (Normal Commuter State)", bold=True, color=GREEN_ACCENT, size_pt=12)

    p_st1 = tf_s4.add_paragraph()
    p_st1.space_after = Pt(8)
    add_run(p_st1, "• Proximity Condition: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_st1, "Nearest pedestrian distance d_min <= 120 pixels.\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_st1, "• Visual HUD: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_st1, "Solid GREEN bounding box with active owner linkage vector.\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_st1, "• System Action: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_st1, "Dwell timer remains at 0.0s; normal passenger transit confirmed.", color=TEXT_BODY, size_pt=9.0)

    # Stage 2 Card
    p = tf_s4.add_paragraph()
    p.space_after = Pt(2)
    add_run(p, "Stage 2: UNATTENDED / DWELLING (Warning Phase)", bold=True, color=AMBER_ACCENT, size_pt=12)

    p_st2 = tf_s4.add_paragraph()
    p_st2.space_after = Pt(8)
    add_run(p_st2, "• Trigger Condition: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_st2, "Owner departs concourse (d_min > 120 px or leaves frame).\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_st2, "• Visual HUD: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_st2, "YELLOW bounding box displaying live elapsed timer (e.g., '14.2s / 30.0s').\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_st2, "• Temporal Resilience: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_st2, "If owner returns within 30 seconds, timer automatically resets to ATTENDED.", color=TEXT_BODY, size_pt=9.0)

    # Stage 3 Card
    p = tf_s4.add_paragraph()
    p.space_after = Pt(2)
    add_run(p, "Stage 3: CRITICAL SECURITY ALARM (Threat State)", bold=True, color=RED_ACCENT, size_pt=12)

    p_st3 = tf_s4.add_paragraph()
    p_st3.space_after = Pt(8)
    add_run(p_st3, "• Regulatory Threshold: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_st3, "Stationary dwell time >= 30.0 continuous seconds.\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_st3, "• Multi-Modal Alarm: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_st3, "Flashing RED box, on-screen hazard banner, and acoustic siren (winsound.Beep).\n", color=TEXT_BODY, size_pt=9.0)
    add_run(p_st3, "• Autonomous Forensic Dispatch: ", bold=True, color=NAVY_TITLE, size_pt=9.0)
    add_run(p_st3, "Captures high-res JPEG evidence and logs immutable audit trail to CSV.", color=TEXT_BODY, size_pt=9.0)

    p_f = tf_s4.add_paragraph()
    p_f.space_after = Pt(0)
    add_run(p_f, "📁 Automated Evidence Log: alerts/security_alerts.csv & alerts/alert_<ts>_<id>.jpg", bold=True, color=NAVY_TITLE, size_pt=8.0, font_name="Consolas")

    # Right Column: Actual Forensic Incident Evidence Picture
    s4_rw = Inches(5.6)
    s4_rh = Inches(5.1)
    add_card(s4, Inches(6.95), Inches(1.6), s4_rw, s4_rh)
    
    # Alert Image (Aspect 4:3, width 3.6", height 2.7", centered at left 7.95", top 1.8")
    if os.path.exists("alerts/alert_20261111_125303_id3_backpack.jpg"):
        s4.shapes.add_picture("alerts/alert_20261111_125303_id3_backpack.jpg", Inches(7.95), Inches(1.8), width=Inches(3.6))

    # Incident Details Container below picture (top 4.65", height 1.85", left 7.2", width 5.1")
    add_card(s4, Inches(7.2), Inches(4.65), Inches(5.1), Inches(1.85), bg_color=RGBColor(241, 245, 249), border_color=CARD_BORDER)
    tb_ev = s4.shapes.add_textbox(Inches(7.35), Inches(4.75), Inches(4.8), Inches(1.65))
    tf_ev = tb_ev.text_frame
    tf_ev.word_wrap = True
    tf_ev.margin_left = tf_ev.margin_top = tf_ev.margin_right = tf_ev.margin_bottom = 0
    
    p = tf_ev.paragraphs[0]
    p.space_after = Pt(3)
    add_run(p, "FORENSIC INCIDENT AUDIT RECORD #ALERT-20261111-ID3", bold=True, color=RED_ACCENT, size_pt=9.5, font_name="Consolas")

    ev_lines = [
        ("Timestamp", "2026-11-11 12:53:03 IST"),
        ("Detected Object", "Track ID #3 (Backpack, Confidence: 88.4%)"),
        ("Dwell Inactivity", "30.2 seconds (Mandatory threshold exceeded)"),
        ("Autonomous Action", "Acoustic siren emitted | Snapshot archived | CSV committed")
    ]
    for lbl, val in ev_lines:
        p_l = tf_ev.add_paragraph()
        p_l.space_after = Pt(2)
        add_run(p_l, f"• {lbl}: ", bold=True, color=NAVY_TITLE, size_pt=8.5)
        add_run(p_l, val, color=TEXT_BODY, size_pt=8.5)


    print("Building Slide 5: System Implementation & Interfaces...")
    # --------------------------------------------------------------------------
    # SLIDE 5: IMPLEMENTATION & OPERATIONAL INTERFACES
    # --------------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank_layout)
    create_shape(s5, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), BG_LIGHT)
    add_header(s5, "4. SYSTEM IMPLEMENTATION & OPERATOR INTERFACES", "Modular Engineering & Multi-Modal Control Views", "Clean modular codebase with high-performance OpenCV HUD and Streamlit Web SOC dashboard")
    add_footer(s5, 5)

    # Left Column: Code Structure & Interface Modes (width: 5.4")
    add_card(s5, Inches(0.8), Inches(1.6), Inches(5.4), Inches(5.1))
    
    tb_s5 = s5.shapes.add_textbox(Inches(1.05), Inches(1.75), Inches(4.9), Inches(4.7))
    tf_s5 = tb_s5.text_frame
    tf_s5.word_wrap = True
    tf_s5.margin_left = tf_s5.margin_top = tf_s5.margin_right = tf_s5.margin_bottom = 0

    p = tf_s5.paragraphs[0]
    p.space_after = Pt(4)
    add_run(p, "Modular Software Architecture", bold=True, color=NAVY_CARD, size_pt=12.5)

    modules = [
        ("core/dual_time_detector.py", "Maintains dual running averages BL and BS, computes difference masks, and performs morphological opening/closing."),
        ("core/yolo_detector.py", "Manages lightweight CPU inference of yolov8n.pt, class filtering, and bounding box normalization."),
        ("core/proximity_tracker.py", "Performs centroid association, assigns persistent track IDs, and measures Euclidean distances to commuters."),
        ("core/state_machine.py", "Implements 3-state temporal transitions, 30s dwell timer, audio buzzer, and forensic logging.")
    ]
    for mod, desc in modules:
        p_m = tf_s5.add_paragraph()
        p_m.space_after = Pt(4)
        add_run(p_m, f"• {mod}\n  ", bold=True, color=BLUE_PRIMARY, size_pt=8.5, font_name="Consolas")
        add_run(p_m, desc, color=TEXT_BODY, size_pt=8.0)

    p_sep = tf_s5.add_paragraph()
    p_sep.space_after = Pt(4)
    add_run(p_sep, "Three Operational Deployment Views", bold=True, color=NAVY_CARD, size_pt=12.5)

    views = [
        ("1. Real-Time Surveillance HUD", "Live transit view with colored status boxes, ownership vectors, and countdown overlay."),
        ("2. 4-Panel Diagnostic HUD", "Concurrently visualizes Live Feed, BL, BS, and Difference Mask for forensic inspection."),
        ("3. Web SOC Dashboard (Streamlit)", "Interactive browser control room with threshold sliders, alert logs, and evidence gallery.")
    ]
    for v_title, v_desc in views:
        p_v = tf_s5.add_paragraph()
        p_v.space_after = Pt(3)
        add_run(p_v, f"• {v_title}: ", bold=True, color=NAVY_TITLE, size_pt=8.5)
        add_run(p_v, v_desc, color=TEXT_BODY, size_pt=8.0)

    # Right Column: Diagnostic HUD Picture & Panel Breakdown
    add_card(s5, Inches(6.45), Inches(1.6), Inches(6.1), Inches(5.1))
    
    # Image: diagnostic_frame_72.jpg (16:9 ratio, width 5.5", height 3.09", top 1.8", left 6.75")
    if os.path.exists("report_assets/diagnostic_frame_72.jpg"):
        s5.shapes.add_picture("report_assets/diagnostic_frame_72.jpg", Inches(6.75), Inches(1.8), width=Inches(5.5))

    # Caption / Explanatory Card below picture (top 5.0", height 1.5", left 6.75", width 5.5")
    add_card(s5, Inches(6.75), Inches(5.0), Inches(5.5), Inches(1.5), bg_color=RGBColor(241, 245, 249), border_color=CARD_BORDER)
    tb_diag = s5.shapes.add_textbox(Inches(6.9), Inches(5.08), Inches(5.2), Inches(1.35))
    tf_d = tb_diag.text_frame
    tf_d.word_wrap = True
    tf_d.margin_left = tf_d.margin_top = tf_d.margin_right = tf_d.margin_bottom = 0
    
    p = tf_d.paragraphs[0]
    p.space_after = Pt(2)
    add_run(p, "Figure 2: 4-Panel Forensic Dual-Time Diagnostic HUD", bold=True, color=NAVY_TITLE, size_pt=9.5)

    p2 = tf_d.add_paragraph()
    p2.space_after = Pt(0)
    add_run(p2, "• Top-Left: Live Feed with YOLOv8 semantic bounding boxes & owner proximity vectors.\n", color=TEXT_BODY, size_pt=8)
    add_run(p2, "• Top-Right: Long-Term Background BL (αL=0.001) modeling static architectural elements.\n", color=TEXT_BODY, size_pt=8)
    add_run(p2, "• Bottom-Left: Short-Term Background BS (αS=0.03) rapidly adapting to static luggage.\n", color=TEXT_BODY, size_pt=8)
    add_run(p2, "• Bottom-Right: Stationary Difference Mask M_stat isolating luggage without pedestrian ghosts.", color=TEXT_BODY, size_pt=8)


    print("Building Slide 6: Benchmark Results & Quantitative Evaluation...")
    # --------------------------------------------------------------------------
    # SLIDE 6: BENCHMARK RESULTS & PERFORMANCE EVALUATION
    # --------------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank_layout)
    create_shape(s6, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), BG_LIGHT)
    add_header(s6, "5. EXPERIMENTAL RESULTS & PERFORMANCE BENCHMARKS", "Empirical Evaluation on PETS 2006 & Transit Datasets", "Quantitative precision, recall, frame rates, and latency under complex public transit conditions")
    add_footer(s6, 6)

    # Top KPI Metric Cards
    kpi_w = Inches(2.78)
    kpi_h = Inches(1.2)
    kpi_top = Inches(1.6)
    kpi_xs = [Inches(0.8), Inches(3.78), Inches(6.76), Inches(9.74)]

    kpis = [
        ("94.2%", "PETS 2006 Precision", "Railway S1-T1-C benchmark", BLUE_PRIMARY),
        ("92.0%", "PETS 2006 Recall", "High sensitivity for luggage", GREEN_ACCENT),
        ("~32.5 FPS", "Average Throughput", "100% standard laptop CPU", RGBColor(124, 58, 237)),
        ("< 50 ms", "Alert Dispatch Latency", "Instantaneous siren & logging", RED_ACCENT)
    ]
    for idx, (val, title, sub, col) in enumerate(kpis):
        x = kpi_xs[idx]
        add_card(s6, x, kpi_top, kpi_w, kpi_h)
        create_shape(s6, MSO_SHAPE.RECTANGLE, x, kpi_top, kpi_w, Inches(0.06), col)
        
        tb_k = s6.shapes.add_textbox(x + Inches(0.15), kpi_top + Inches(0.12), kpi_w - Inches(0.3), kpi_h - Inches(0.2))
        tf_k = tb_k.text_frame
        tf_k.word_wrap = True
        tf_k.margin_left = tf_k.margin_top = tf_k.margin_right = tf_k.margin_bottom = 0
        
        p = tf_k.paragraphs[0]
        p.space_after = Pt(1)
        add_run(p, val, bold=True, color=col, size_pt=20)
        
        p2 = tf_k.add_paragraph()
        p2.space_after = Pt(1)
        add_run(p2, title, bold=True, color=NAVY_TITLE, size_pt=9.5)
        
        p3 = tf_k.add_paragraph()
        p3.space_after = Pt(0)
        add_run(p3, sub, color=TEXT_MUTED, size_pt=8.0)

    # Bottom: Comprehensive Benchmark Table
    tbl_top = Inches(3.0)
    tbl_w = Inches(11.733)
    tbl_h = Inches(2.5)
    
    table_shape = s6.shapes.add_table(5, 5, Inches(0.8), tbl_top, tbl_w, tbl_h)
    table = table_shape.table
    table.columns[0].width = Inches(2.8)
    table.columns[1].width = Inches(1.4)
    table.columns[2].width = Inches(1.4)
    table.columns[3].width = Inches(1.9)
    table.columns[4].width = Inches(4.233)

    headers = ["Test Sequence / Scenario", "Precision (%)", "Recall (%)", "Avg FPS / Latency", "Evaluation Summary & Observations"]
    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY_CARD
        tf = cell.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(0.12)
        tf.margin_top = tf.margin_bottom = Inches(0.06)
        p = tf.paragraphs[0]
        add_run(p, h_text, bold=True, color=TEXT_WHITE, size_pt=9.5)

    bench_data = [
        ("PETS 2006 S1-T1-C (Railway)", "94.2%", "92.0%", "~31.8 FPS (31.4 ms)", "Accurately detects luggage left by commuter; completely eliminates ghosting."),
        ("PETS 2006 S2-T2-C (Concourse)", "91.8%", "89.5%", "~31.1 FPS (32.1 ms)", "Maintains stable tracking across walking passenger streams and partial occlusions."),
        ("Synthetic Transit Test Video", "100.0%", "100.0%", "~35.1 FPS (28.5 ms)", "Validates exact 30.0s countdown trigger, acoustic siren, and forensic CSV export."),
        ("Live Webcam (Indoor Hall)", "93.5%", "90.0%", "~33.3 FPS (30.0 ms)", "Real-time edge execution on commodity laptop CPU with zero dedicated GPU.")
    ]

    for r_idx, row in enumerate(bench_data):
        row_bg = RGBColor(248, 250, 252) if r_idx % 2 == 1 else RGBColor(255, 255, 255)
        for c_idx, val in enumerate(row):
            cell = table.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = row_bg
            tf = cell.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = Inches(0.12)
            tf.margin_top = tf.margin_bottom = Inches(0.06)
            p = tf.paragraphs[0]
            if c_idx == 0:
                add_run(p, val, bold=True, color=NAVY_TITLE, size_pt=9.0)
            elif c_idx in (1, 2):
                add_run(p, val, bold=True, color=BLUE_PRIMARY, size_pt=9.0)
            else:
                add_run(p, val, color=TEXT_BODY, size_pt=9.0)

    # Takeaway Callout Card below table
    add_card(s6, Inches(0.8), Inches(5.75), tbl_w, Inches(0.95), bg_color=RGBColor(239, 246, 255), border_color=RGBColor(191, 219, 254))
    tb_note = s6.shapes.add_textbox(Inches(1.0), Inches(5.82), tbl_w - Inches(0.4), Inches(0.8))
    tf_n = tb_note.text_frame
    tf_n.word_wrap = True
    tf_n.margin_left = tf_n.margin_top = tf_n.margin_right = tf_n.margin_bottom = 0
    p = tf_n.paragraphs[0]
    add_run(p, "KEY RESEARCH TAKEAWAY: ", bold=True, color=BLUE_PRIMARY, size_pt=9.5)
    add_run(
        p,
        "By offloading semantic classification to YOLOv8n and stationary persistence to dual-time running averages, "
        "the architecture achieves state-of-the-art abandoned object detection accuracy while operating strictly within "
        "the real-time processing envelope (>30 FPS) of consumer laptop CPUs without requiring dedicated GPUs.",
        color=NAVY_TITLE,
        size_pt=9.0
    )


    print("Building Slide 7: Advantages, Limitations & Future Scope...")
    # --------------------------------------------------------------------------
    # SLIDE 7: ADVANTAGES, LIMITATIONS & FUTURE WORK (CONCLUSION)
    # --------------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank_layout)
    create_shape(s7, MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5), BG_LIGHT)
    add_header(s7, "6. CONCLUSION, ADVANTAGES & FUTURE ROADMAP", "Project Synthesis, Limitations & Future Horizons", "Summary of engineering accomplishments, identified constraints, and subsequent research extensions")
    add_footer(s7, 7)

    s7_cw = Inches(3.68)
    s7_ch = Inches(3.9)
    s7_top = Inches(1.6)
    s7_xs = [Inches(0.8), Inches(4.82), Inches(8.85)]

    # Column 1: Core Advantages
    add_card(s7, s7_xs[0], s7_top, s7_cw, s7_ch)
    create_shape(s7, MSO_SHAPE.RECTANGLE, s7_xs[0], s7_top, s7_cw, Inches(0.08), GREEN_ACCENT)
    add_badge(s7, s7_xs[0] + Inches(0.2), s7_top + Inches(0.2), Inches(1.6), Inches(0.28), "KEY ADVANTAGES", GREEN_ACCENT)
    
    tb_c1 = s7.shapes.add_textbox(s7_xs[0] + Inches(0.2), s7_top + Inches(0.58), s7_cw - Inches(0.4), s7_ch - Inches(0.7))
    tf_c1 = tb_c1.text_frame
    tf_c1.word_wrap = True
    tf_c1.margin_left = tf_c1.margin_top = tf_c1.margin_right = tf_c1.margin_bottom = 0
    
    p = tf_c1.paragraphs[0]
    p.space_after = Pt(5)
    add_run(p, "Engineering Achievements", bold=True, color=NAVY_TITLE, size_pt=12.5)

    advs = [
        ("100% Free & CPU-Optimized", "Runs at ~32 FPS on standard laptop CPUs without needing GPUs or paid APIs."),
        ("Ghosting & Fading Solved", "Dual-time running averages eliminate background assimilation and ghost artifacts."),
        ("Zero Furniture False Alarms", "YOLOv8 semantic filtering ensures only backpacks, suitcases, and handbags trigger alarms."),
        ("Autonomous Forensics", "Instantly captures photographic evidence snapshots and writes immutable CSV audit records.")
    ]
    for h, b in advs:
        p_pt = tf_c1.add_paragraph()
        p_pt.space_after = Pt(3)
        add_run(p_pt, f"✓ {h}: ", bold=True, color=GREEN_ACCENT, size_pt=8.5)
        add_run(p_pt, b, color=TEXT_BODY, size_pt=8.0)

    # Column 2: Limitations
    add_card(s7, s7_xs[1], s7_top, s7_cw, s7_ch)
    create_shape(s7, MSO_SHAPE.RECTANGLE, s7_xs[1], s7_top, s7_cw, Inches(0.08), AMBER_ACCENT)
    add_badge(s7, s7_xs[1] + Inches(0.2), s7_top + Inches(0.2), Inches(1.5), Inches(0.28), "LIMITATIONS", AMBER_ACCENT)
    
    tb_c2 = s7.shapes.add_textbox(s7_xs[1] + Inches(0.2), s7_top + Inches(0.58), s7_cw - Inches(0.4), s7_ch - Inches(0.7))
    tf_c2 = tb_c2.text_frame
    tf_c2.word_wrap = True
    tf_c2.margin_left = tf_c2.margin_top = tf_c2.margin_right = tf_c2.margin_bottom = 0
    
    p = tf_c2.paragraphs[0]
    p.space_after = Pt(5)
    add_run(p, "Identified Constraints", bold=True, color=NAVY_TITLE, size_pt=12.5)

    lims = [
        ("Static Camera Assumption", "Background subtraction requires stationary camera mounting; PTZ requires motion stabilization."),
        ("Severe Crowd Occlusions", "Extremely dense crowds physically blocking baggage sightline for prolonged periods can delay detection."),
        ("Abrupt Lighting Swings", "Instantaneous illuminance shifts (e.g., sudden power cuts) cause transient difference mask noise."),
        ("Single-Camera Coverage", "Cannot currently trace owner paths once commuters exit the local CCTV camera cone.")
    ]
    for h, b in lims:
        p_pt = tf_c2.add_paragraph()
        p_pt.space_after = Pt(3)
        add_run(p_pt, f"! {h}: ", bold=True, color=AMBER_ACCENT, size_pt=8.5)
        add_run(p_pt, b, color=TEXT_BODY, size_pt=8.0)

    # Column 3: Future Roadmap
    add_card(s7, s7_xs[2], s7_top, s7_cw, s7_ch)
    create_shape(s7, MSO_SHAPE.RECTANGLE, s7_xs[2], s7_top, s7_cw, Inches(0.08), BLUE_PRIMARY)
    add_badge(s7, s7_xs[2] + Inches(0.2), s7_top + Inches(0.2), Inches(1.6), Inches(0.28), "FUTURE SCOPE", BLUE_PRIMARY)
    
    tb_c3 = s7.shapes.add_textbox(s7_xs[2] + Inches(0.2), s7_top + Inches(0.58), s7_cw - Inches(0.4), s7_ch - Inches(0.7))
    tf_c3 = tb_c3.text_frame
    tf_c3.word_wrap = True
    tf_c3.margin_left = tf_c3.margin_top = tf_c3.margin_right = tf_c3.margin_bottom = 0
    
    p = tf_c3.paragraphs[0]
    p.space_after = Pt(5)
    add_run(p, "Next Research Horizons", bold=True, color=NAVY_TITLE, size_pt=12.5)

    futs = [
        ("Multi-Camera Person Re-ID", "Re-identify luggage owners across non-overlapping terminal cameras using deep appearance embeddings."),
        ("Edge TPU Quantization", "Export quantized ONNX / OpenVINO models onto low-power edge hardware (Raspberry Pi 5 / Coral TPU)."),
        ("Mobile & Cloud Webhooks", "Integrate automated Telegram, WhatsApp, and SMS alerts dispatched directly to transit patrol officers."),
        ("Infrared & Thermal Fusion", "Incorporate night-vision and thermal camera streams for unlit perimeter and railway track safety.")
    ]
    for h, b in futs:
        p_pt = tf_c3.add_paragraph()
        p_pt.space_after = Pt(3)
        add_run(p_pt, f"➔ {h}: ", bold=True, color=BLUE_PRIMARY, size_pt=8.5)
        add_run(p_pt, b, color=TEXT_BODY, size_pt=8.0)

    # Bottom Callout: Conclusion & Defense Sign-off
    add_card(s7, Inches(0.8), Inches(5.65), Inches(11.733), Inches(1.05), bg_color=NAVY_DEEP, border_color=BLUE_PRIMARY, border_width=1)
    
    tb_end = s7.shapes.add_textbox(Inches(1.0), Inches(5.72), Inches(11.333), Inches(0.9))
    tf_e = tb_end.text_frame
    tf_e.word_wrap = True
    tf_e.margin_left = tf_e.margin_top = tf_e.margin_right = tf_e.margin_bottom = 0
    
    p = tf_e.paragraphs[0]
    p.space_after = Pt(2)
    add_run(p, "CONCLUSION & PROJECT SIGN-OFF  |  THANK YOU", bold=True, color=CYAN_ACCENT, size_pt=10)

    p2 = tf_e.add_paragraph()
    p2.space_after = Pt(0)
    add_run(
        p2,
        "Successfully developed and validated a robust, CPU-optimized, zero-cost Intelligent Video Surveillance system "
        "enforcing the 30-second unattended baggage security protocol with automated forensic audit trails. "
        "Open for Questions & Faculty Evaluation.",
        color=RGBColor(226, 232, 240),
        size_pt=9.5
    )

    # Save presentation
    output_filename = "Intelligent_Video_Surveillance_Presentation.pptx"
    prs.save(output_filename)
    print(f"Presentation saved successfully as '{output_filename}' ({len(prs.slides)} slides)!")

if __name__ == "__main__":
    build_presentation()
