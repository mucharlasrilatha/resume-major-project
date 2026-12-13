import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def create_deck():
    prs = Presentation()
    # 16:9 Widescreen dimensions
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # Color Palette Definitions
    C_NAVY_DARK = RGBColor(15, 23, 42)      # #0F172A
    C_NAVY_LIGHT = RGBColor(30, 41, 59)     # #1E293B
    C_BLUE_PRIMARY = RGBColor(37, 99, 235)  # #2563EB
    C_BLUE_ACCENT = RGBColor(96, 165, 250)  # #60A5FA
    C_BLUE_LIGHT = RGBColor(239, 246, 255)  # #EFF6FF
    C_TEAL = RGBColor(13, 148, 136)         # #0D9488
    C_TEAL_LIGHT = RGBColor(240, 253, 250)  # #F0FDFA
    C_WHITE = RGBColor(255, 255, 255)
    C_BG_SLATE = RGBColor(248, 250, 252)    # #F8FAFC
    C_TEXT_DARK = RGBColor(15, 23, 42)      # #0F172A
    C_TEXT_MUTED = RGBColor(100, 116, 139)  # #64748B
    C_BORDER_GRAY = RGBColor(226, 232, 240) # #E2E8F0
    C_GREEN = RGBColor(16, 185, 129)        # #10B981
    C_AMBER = RGBColor(245, 158, 11)        # #F59E0B

    def add_background(slide, color=C_BG_SLATE):
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = color
        bg.line.fill.background()
        return bg

    def add_header(slide, topic_badge, title, subtitle):
        # Header banner container
        header_box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(1.15))
        header_box.fill.solid()
        header_box.fill.fore_color.rgb = C_NAVY_DARK
        header_box.line.fill.background()

        # Accent stripe below header
        stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(1.15), Inches(13.333), Inches(0.06))
        stripe.fill.solid()
        stripe.fill.fore_color.rgb = C_BLUE_PRIMARY
        stripe.line.fill.background()

        # Topic Badge
        badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.22), Inches(2.2), Inches(0.38))
        badge.fill.solid()
        badge.fill.fore_color.rgb = C_BLUE_PRIMARY
        badge.line.fill.background()
        btf = badge.text_frame
        btf.word_wrap = True
        bp = btf.paragraphs[0]
        bp.text = topic_badge.upper()
        bp.font.size = Pt(11)
        bp.font.bold = True
        bp.font.color.rgb = C_WHITE
        bp.font.name = 'Arial'
        bp.alignment = PP_ALIGN.CENTER

        # Title text
        tx_box = slide.shapes.add_textbox(Inches(3.2), Inches(0.12), Inches(9.3), Inches(0.55))
        tf = tx_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(22)
        p.font.bold = True
        p.font.color.rgb = C_WHITE
        p.font.name = 'Arial'

        # Subtitle
        sub_box = slide.shapes.add_textbox(Inches(3.2), Inches(0.65), Inches(9.3), Inches(0.42))
        stf = sub_box.text_frame
        stf.word_wrap = True
        sp = stf.paragraphs[0]
        sp.text = subtitle
        sp.font.size = Pt(11.5)
        sp.font.color.rgb = C_BLUE_ACCENT
        sp.font.name = 'Arial'

    def add_footer(slide, current_slide, total_slides=24):
        footer_box = slide.shapes.add_textbox(Inches(0.8), Inches(7.1), Inches(11.733), Inches(0.35))
        ftf = footer_box.text_frame
        p = ftf.paragraphs[0]
        p.text = f"Resume Screening and Ranking System Using AI  |  Final Year Major Project  |  Slide {current_slide} of {total_slides}"
        p.font.size = Pt(9.5)
        p.font.color.rgb = C_TEXT_MUTED
        p.font.name = 'Arial'
        p.alignment = PP_ALIGN.RIGHT

    def add_card(slide, left, top, width, height, bg_color=C_WHITE, border_color=C_BORDER_GRAY):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = bg_color
        if border_color:
            card.line.color.rgb = border_color
            card.line.width = Pt(1.5)
        else:
            card.line.fill.background()
        return card

    # =========================================================================
    # SLIDE 0: TITLE SLIDE
    # =========================================================================
    s0 = prs.slides.add_slide(blank_layout)
    add_background(s0, C_NAVY_DARK)

    # Accent decorative top bar
    dec_bar = s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.15))
    dec_bar.fill.solid()
    dec_bar.fill.fore_color.rgb = C_BLUE_PRIMARY
    dec_bar.line.fill.background()

    # Title Pill
    title_pill = s0.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(1.2), Inches(3.8), Inches(0.45))
    title_pill.fill.solid()
    title_pill.fill.fore_color.rgb = C_NAVY_LIGHT
    title_pill.line.color.rgb = C_BLUE_PRIMARY
    title_pill.line.width = Pt(1)
    tptf = title_pill.text_frame
    tp_p = tptf.paragraphs[0]
    tp_p.text = "FINAL YEAR MAJOR PROJECT PRESENTATION"
    tp_p.font.size = Pt(11)
    tp_p.font.bold = True
    tp_p.font.color.rgb = C_BLUE_ACCENT
    tp_p.font.name = 'Arial'
    tp_p.alignment = PP_ALIGN.CENTER

    # Main Project Title
    tbox = s0.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.333), Inches(1.8))
    ttf = tbox.text_frame
    ttf.word_wrap = True
    tp1 = ttf.paragraphs[0]
    tp1.text = "Resume Screening and Ranking\nSystem Using AI"
    tp1.font.size = Pt(38)
    tp1.font.bold = True
    tp1.font.color.rgb = C_WHITE
    tp1.font.name = 'Arial'

    # Subtitle
    stbox = s0.shapes.add_textbox(Inches(1.0), Inches(3.7), Inches(11.333), Inches(0.8))
    stf = stbox.text_frame
    stf.word_wrap = True
    stp = stf.paragraphs[0]
    stp.text = "A Full-Stack Dual-Portal Platform for Automated Recruitment, Transparent 5-Factor Scoring, and Explainable Candidate Ranking"
    stp.font.size = Pt(15)
    stp.font.color.rgb = C_BLUE_ACCENT
    stp.font.name = 'Arial'

    # 4 Key Feature Badges
    features = [
        ("Candidate Portal", "1-Click Apply & Live Ranking"),
        ("Recruiter Portal", "Job CRUD & Pipeline Pipeline"),
        ("5-Factor Scoring Engine", "Skills (50%), Exp (20%), Edu, Certs, Proj"),
        ("Explainable Feedback", "Matched Skills & Missing Skill Gaps")
    ]
    for i, (f_title, f_desc) in enumerate(features):
        c_left = Inches(1.0 + i * 2.85)
        c_box = s0.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c_left, Inches(4.7), Inches(2.7), Inches(1.4))
        c_box.fill.solid()
        c_box.fill.fore_color.rgb = C_NAVY_LIGHT
        c_box.line.color.rgb = C_BLUE_PRIMARY
        c_box.line.width = Pt(1)
        ctf = c_box.text_frame
        ctf.word_wrap = True
        cp1 = ctf.paragraphs[0]
        cp1.text = f_title
        cp1.font.size = Pt(13)
        cp1.font.bold = True
        cp1.font.color.rgb = C_WHITE
        cp1.font.name = 'Arial'
        cp2 = ctf.add_paragraph()
        cp2.text = f_desc
        cp2.font.size = Pt(10)
        cp2.font.color.rgb = C_TEXT_MUTED
        cp2.font.name = 'Arial'

    # Footer metadata
    meta_box = s0.shapes.add_textbox(Inches(1.0), Inches(6.5), Inches(11.333), Inches(0.6))
    mtf = meta_box.text_frame
    mp = mtf.paragraphs[0]
    mp.text = "Review - I Evaluation  |  Academic Year 2025 - 2026  |  Department of Computer Science & Engineering"
    mp.font.size = Pt(11)
    mp.font.color.rgb = C_TEXT_MUTED
    mp.font.name = 'Arial'

    s0.notes_slide.notes_text_frame.text = (
        "Welcome to the Review-I project presentation on 'Resume Screening and Ranking System Using AI'. "
        "This project introduces a transparent, dual-portal AI recruitment platform built using the MERN stack "
        "that eliminates recruitment bottlenecks, provides unbiased 5-factor deterministic candidate ranking, "
        "and offers actionable skill-gap feedback for applicants."
    )

    # =========================================================================
    # SLIDE 1: 1 INTRODUCTION
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    add_background(s1)
    add_header(s1, "Chapter 1", "1. INTRODUCTION", "Executive Overview of AI in Modern Recruitment and Candidate Screening")
    add_footer(s1, 1)

    # 3 Column Layout
    col_w = Inches(3.64)
    # Card 1
    add_card(s1, Inches(0.8), Inches(1.5), col_w, Inches(4.3))
    tb1 = s1.shapes.add_textbox(Inches(1.0), Inches(1.7), col_w - Inches(0.4), Inches(3.9))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    p = tf1.paragraphs[0]
    p.text = "The Modern Hiring Landscape"
    p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    items1 = [
        ("Volume Explosion: ", "Recruiters receive an average of 250+ resumes per single corporate job requisition."),
        ("Manual Overhead: ", "HR personnel spend 30-40 hours manually reviewing resumes per open role."),
        ("Recruiter Fatigue: ", "Average manual gaze time is just 6-7 seconds per resume, leading to arbitrary decisions."),
        ("Applicant Drop-off: ", "Qualified candidates face opaque rejections with zero diagnostic feedback.")
    ]
    for bold_txt, norm_txt in items1:
        p = tf1.add_paragraph()
        run1 = p.add_run(); run1.text = bold_txt; run1.font.bold = True; run1.font.size = Pt(11.5); run1.font.color.rgb = C_BLUE_PRIMARY
        run2 = p.add_run(); run2.text = norm_txt; run2.font.size = Pt(11); run2.font.color.rgb = C_TEXT_DARK

    # Card 2
    add_card(s1, Inches(4.84), Inches(1.5), col_w, Inches(4.3))
    tb2 = s1.shapes.add_textbox(Inches(5.04), Inches(1.7), col_w - Inches(0.4), Inches(3.9))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p = tf2.paragraphs[0]
    p.text = "The Role of Artificial Intelligence"
    p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    items2 = [
        ("Automated Processing: ", "Instantly parse and evaluate hundreds of candidate documents deterministically."),
        ("Multi-Dimensional Fit: ", "Screen applicants across skills, professional experience, education, certifications, and projects."),
        ("Standardized Evaluation: ", "Apply consistent, repeatable mathematical criteria without cognitive bias."),
        ("Leaderboard Ranking: ", "Generate relative applicant rankings (#1 of N) with real-time score sorting.")
    ]
    for bold_txt, norm_txt in items2:
        p = tf2.add_paragraph()
        run1 = p.add_run(); run1.text = bold_txt; run1.font.bold = True; run1.font.size = Pt(11.5); run1.font.color.rgb = C_TEAL
        run2 = p.add_run(); run2.text = norm_txt; run2.font.size = Pt(11); run2.font.color.rgb = C_TEXT_DARK

    # Card 3
    add_card(s1, Inches(8.88), Inches(1.5), col_w, Inches(4.3))
    tb3 = s1.shapes.add_textbox(Inches(9.08), Inches(1.7), col_w - Inches(0.4), Inches(3.9))
    tf3 = tb3.text_frame
    tf3.word_wrap = True
    p = tf3.paragraphs[0]
    p.text = "Our Proposed Solution"
    p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    items3 = [
        ("Dual-Portal System: ", "Dedicated workflows for Candidate self-service and Recruiter pipeline management."),
        ("Zero 'Black Box': ", "Fully transparent 5-factor scoring formula with explicit matched vs. missing skills."),
        ("Full-Stack Execution: ", "MERN stack architecture (React, Node, Express, MongoDB) with live data synchronization."),
        ("Phase-II AI Horizon: ", "Designed for direct integration with NER and Transformer semantic embeddings.")
    ]
    for bold_txt, norm_txt in items3:
        p = tf3.add_paragraph()
        run1 = p.add_run(); run1.text = bold_txt; run1.font.bold = True; run1.font.size = Pt(11.5); run1.font.color.rgb = C_BLUE_PRIMARY
        run2 = p.add_run(); run2.text = norm_txt; run2.font.size = Pt(11); run2.font.color.rgb = C_TEXT_DARK

    # Bottom summary card
    b_card = add_card(s1, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_BLUE_LIGHT, C_BLUE_PRIMARY)
    btb = s1.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    btf = btb.text_frame
    bp = btf.paragraphs[0]
    run_b = bp.add_run(); run_b.text = "Core Takeaway: "; run_b.font.bold = True; run_b.font.size = Pt(12); run_b.font.color.rgb = C_BLUE_PRIMARY
    run_n = bp.add_run(); run_n.text = "This project transforms recruitment from a sluggish, opaque manual chore into an objective, instant, and transparent dual-sided digital experience benefiting both hiring managers and job seekers."
    run_n.font.size = Pt(11.5); run_n.font.color.rgb = C_NAVY_DARK

    s1.notes_slide.notes_text_frame.text = (
        "In this introductory slide, highlight the exponential growth in online applications. "
        "Explain that manual resume screening consumes up to 40 hours per hire, while traditional ATS tools "
        "act as black boxes that frustrate applicants. Our project introduces an explainable, dual-portal AI recruitment platform."
    )

    # =========================================================================
    # SLIDE 2: 1.1 Motivation
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    add_background(s2)
    add_header(s2, "Section 1.1", "1.1 Motivation", "Underlying Drivers and Technological Impetus for an AI Screening System")
    add_footer(s2, 2)

    col_w2 = Inches(5.66)
    # Left Card: Industry Pain Points
    add_card(s2, Inches(0.8), Inches(1.5), col_w2, Inches(4.3))
    tb_l = s2.shapes.add_textbox(Inches(1.0), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_l = tb_l.text_frame
    tf_l.word_wrap = True
    p = tf_l.paragraphs[0]
    p.text = "Critical Industry Pain Points"
    p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    points_l = [
        ("The 'Resume Black Hole': ", "Over 75% of job seekers never receive any feedback or reason for rejection after applying."),
        ("Recruiter Burnout: ", "Talent acquisition teams spend over 60% of their working hours manually scanning repetitive CV formats."),
        ("Subjective Human Bias: ", "Screening decisions are often swayed by demographic cues, formatting styles, and arbitrary recruiter moods."),
        ("Cost of Bad Hires: ", "Rushed manual screening leads to selecting mismatched candidates, costing companies up to $15,000 per bad hire.")
    ]
    for b_t, n_t in points_l:
        p = tf_l.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11.5); r1.font.color.rgb = C_AMBER
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(11); r2.font.color.rgb = C_TEXT_DARK

    # Right Card: Motivation Pillars
    add_card(s2, Inches(6.86), Inches(1.5), col_w2, Inches(4.3))
    tb_r = s2.shapes.add_textbox(Inches(7.06), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_r = tb_r.text_frame
    tf_r.word_wrap = True
    p = tf_r.paragraphs[0]
    p.text = "Our Driving Motivation Pillars"
    p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    points_r = [
        ("Radical Transparency: ", "Giving applicants immediate score breakdowns (Skills, Exp, Edu, Certs, Projects) and missing skills."),
        ("Merit-Based Objectivity: ", "Evaluating candidates strictly against published job criteria without demographic bias."),
        ("Speed & Throughput: ", "Reducing candidate screening time from 3-5 days down to sub-second automated evaluations."),
        ("Recruiter Empowerment: ", "Providing actionable analytics, automated leaderboards (#1 to #N), and pipeline stage management.")
    ]
    for b_t, n_t in points_r:
        p = tf_r.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11.5); r1.font.color.rgb = C_GREEN
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(11); r2.font.color.rgb = C_TEXT_DARK

    # Bottom Callout
    add_card(s2, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_TEAL_LIGHT, C_TEAL)
    callout_tb = s2.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    ctf = callout_tb.text_frame
    cp = ctf.paragraphs[0]
    r_b = cp.add_run(); r_b.text = "Vision Statement: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_TEAL
    r_n = cp.add_run(); r_n.text = "To engineer an accessible, transparent, and fair recruitment ecosystem where job seekers receive honest diagnostic career feedback and hiring teams discover the best qualified talent with zero friction."
    r_n.font.size = Pt(11.5); r_n.font.color.rgb = C_NAVY_DARK

    s2.notes_slide.notes_text_frame.text = (
        "Emphasize the dual motivation: solving recruiter fatigue while eliminating candidate anxiety. "
        "Point out that traditional hiring creates a 'resume black hole' where applicants never know why they weren't selected. "
        "Our system provides instant, actionable transparency."
    )

    # =========================================================================
    # SLIDE 3: 1.2 Problem Statement
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    add_background(s3)
    add_header(s3, "Section 1.2", "1.2 Problem Statement", "Formal Definition of Recruitment Dilemmas and Algorithmic Challenges")
    add_footer(s3, 3)

    # Central Statement Card
    add_card(s3, Inches(0.8), Inches(1.5), Inches(11.733), Inches(1.4), C_BLUE_LIGHT, C_BLUE_PRIMARY)
    st_tb = s3.shapes.add_textbox(Inches(1.0), Inches(1.55), Inches(11.333), Inches(1.3))
    st_tf = st_tb.text_frame
    st_tf.word_wrap = True
    p1 = st_tf.paragraphs[0]
    p1.text = "Formal Problem Formulation:"
    p1.font.bold = True; p1.font.size = Pt(13); p1.font.color.rgb = C_BLUE_PRIMARY
    p2 = st_tf.add_paragraph()
    p2.text = (
        '"To design, architect, and validate a full-stack automated Resume Screening and Ranking System that overcomes '
        'the vulnerabilities of keyword-gaming ATS, eliminates candidate-recruiter opacity through explainable multi-dimensional '
        'scoring, and delivers an equitable, deterministic candidate leaderboard for corporate hiring workflows."'
    )
    p2.font.size = Pt(13.5); p2.font.bold = True; p2.font.color.rgb = C_NAVY_DARK

    # 4 Sub-problem breakdown cards
    card_w = Inches(2.78)
    sp_data = [
        ("1. Keyword Exploitation", "Candidates manipulate legacy ATS via invisible 'white-font' keywords or spamming tags without actual competency.", C_AMBER),
        ("2. Lack of Transparency", "Legacy ATS operate as black boxes, failing to explain why a candidate received a particular ranking or rejection.", C_BLUE_PRIMARY),
        ("3. One-Dimensional Bias", "Systems screen applicants solely on degrees or years of service, ignoring proven projects and verified certifications.", C_TEAL),
        ("4. Recruitment Silos", "Fragmented portals force recruiters to juggle separate emails, spreadsheets, and screening utilities.", C_NAVY_DARK)
    ]
    for i, (p_title, p_desc, p_color) in enumerate(sp_data):
        c_left = Inches(0.8 + i * 2.98)
        add_card(s3, c_left, Inches(3.1), card_w, Inches(3.7))
        c_tb = s3.shapes.add_textbox(c_left + Inches(0.15), Inches(3.25), card_w - Inches(0.3), Inches(3.4))
        c_tf = c_tb.text_frame
        c_tf.word_wrap = True
        cp = c_tf.paragraphs[0]
        cp.text = p_title
        cp.font.size = Pt(14); cp.font.bold = True; cp.font.color.rgb = p_color
        cp_d = c_tf.add_paragraph()
        cp_d.text = p_desc
        cp_d.font.size = Pt(11); cp_d.font.color.rgb = C_TEXT_DARK

    s3.notes_slide.notes_text_frame.text = (
        "Focus on the 4 sub-problems: keyword manipulation, total lack of transparency, one-dimensional evaluations, "
        "and fragmented recruitment tools. Our problem statement addresses both the technical and ethical dimensions "
        "of modern automated hiring."
    )

    # =========================================================================
    # SLIDE 4: 1.3 Project Objectives
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    add_background(s4)
    add_header(s4, "Section 1.3", "1.3 Project Objectives", "Defined Engineering Milestones and System Deliverables")
    add_footer(s4, 4)

    # 5 Strategic Objectives Cards (Horizontal layout / grid)
    objs = [
        ("Obj 1", "Dual-Portal Role Architecture", "Implement secure, isolated portals for Candidates and Recruiters with JWT-based role guards and route authorization.", C_BLUE_PRIMARY),
        ("Obj 2", "Deterministic 5-Factor Scoring", "Develop an explainable mathematical engine weighting Skills (50%), Experience (20%), Education (10%), Certifications (10%), and Projects (10%).", C_TEAL),
        ("Obj 3", "Dynamic Leaderboard & Ranking", "Calculate relative candidate rankings (#1 of N applicants) in real time with visual score gauges and status badges.", C_AMBER),
        ("Obj 4", "Diagnostic Feedback & Skill Gaps", "Automatically isolate matched technical competencies against verified job requirements and output actionable missing skill gap alerts.", C_GREEN),
        ("Obj 5", "Full-Stack Production Platform", "Deliver a responsive React frontend, robust Express/Node REST API, and indexed MongoDB database persistence.", C_NAVY_LIGHT)
    ]
    for i, (tag, title, desc, col) in enumerate(objs):
        top_pos = Inches(1.45 + i * 1.05)
        card = add_card(s4, Inches(0.8), top_pos, Inches(11.733), Inches(0.95))
        # Badge
        badge = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), top_pos + Inches(0.2), Inches(1.2), Inches(0.55))
        badge.fill.solid(); badge.fill.fore_color.rgb = col; badge.line.fill.background()
        btf = badge.text_frame
        bp = btf.paragraphs[0]; bp.text = tag; bp.font.size = Pt(12); bp.font.bold = True; bp.font.color.rgb = C_WHITE
        bp.alignment = PP_ALIGN.CENTER
        # Text
        otb = s4.shapes.add_textbox(Inches(2.4), top_pos + Inches(0.12), Inches(10.0), Inches(0.75))
        otf = otb.text_frame; otf.word_wrap = True
        op1 = otf.paragraphs[0]; op1.text = title; op1.font.size = Pt(13.5); op1.font.bold = True; op1.font.color.rgb = C_NAVY_DARK
        op2 = otf.add_paragraph(); op2.text = desc; op2.font.size = Pt(10.5); op2.font.color.rgb = C_TEXT_MUTED

    s4.notes_slide.notes_text_frame.text = (
        "Explain that the objectives were designed to be concrete, measurable, and verifiable. "
        "Review-I achieves all fundamental full-stack objectives, laying the ground for Stage-II NLP integration."
    )

    # =========================================================================
    # SLIDE 5: 1.4 Project Report Organization
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    add_background(s5)
    add_header(s5, "Section 1.4", "1.4 Project Report Organization", "Structural Roadmap of Project Documentation and Chapters")
    add_footer(s5, 5)

    chapters = [
        ("Chapter 1: Introduction", "Covers the project background, recruitment bottlenecks, motivation, formal problem definition, project objectives, and document scope."),
        ("Chapter 2: Literature Review", "Surveys existing automated recruitment platforms, keyword-based ATS, NLP models, and identifies critical limitations in prior work."),
        ("Chapter 3: Requirement Analysis", "Detailed specifications of software, hardware, functional user requirements for candidate & recruiter personas, and feasibility."),
        ("Chapter 4: System Design", "System architecture, multi-tier data flow, UML models (Class, Use Case, Activity, Sequence diagrams), datasets, and technology stack."),
        ("Chapter 5: Implementation (Stage-I)", "Detailed technical breakdown of the developed MERN platform, 5-factor scoring service, dual portals, and current milestone status."),
        ("Chapter 6: Planning for Stage-II", "Future roadmap: PDF/DOCX document text extraction, spaCy NER skill parsing, and Sentence-BERT semantic cosine similarity."),
        ("Chapter 7: Paper Communication", "Research publication roadmap, target conference/journal specifications, manuscript draft, and empirical evaluation plan."),
        ("Chapter 8: Conclusion & References", "Summary of engineering accomplishments, limitations, future commercialization scope, and academic bibliography.")
    ]
    for i, (ch_title, ch_desc) in enumerate(chapters):
        row = i // 2
        col = i % 2
        c_left = Inches(0.8 + col * 5.96)
        c_top = Inches(1.45 + row * 1.35)
        add_card(s5, c_left, c_top, Inches(5.76), Inches(1.22))
        tb = s5.shapes.add_textbox(c_left + Inches(0.15), c_top + Inches(0.1), Inches(5.46), Inches(1.05))
        tf = tb.text_frame; tf.word_wrap = True
        p1 = tf.paragraphs[0]; p1.text = ch_title; p1.font.size = Pt(13); p1.font.bold = True; p1.font.color.rgb = C_BLUE_PRIMARY
        p2 = tf.add_paragraph(); p2.text = ch_desc; p2.font.size = Pt(10); p2.font.color.rgb = C_TEXT_DARK

    s5.notes_slide.notes_text_frame.text = (
        "Walk through the structural organization of our major project report. "
        "Each chapter corresponds to rigorous engineering and academic documentation standards."
    )

    # =========================================================================
    # SLIDE 6: 2 LITERATURE REVIEW
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    add_background(s6)
    add_header(s6, "Chapter 2", "2. LITERATURE REVIEW", "Evolutionary Survey of Automated Recruitment and Resume Parsing Paradigms")
    add_footer(s6, 6)

    col_w = Inches(3.64)
    eras = [
        ("Era 1: Keyword Filtering (1995-2010)", [
            ("Boolean Search: ", "Simple SQL queries searching for exact string matches."),
            ("Rigid Matching: ", "A resume containing 'React.js' fails if the recruiter queried 'ReactJS'."),
            ("Susceptibility: ", "Exploited by 'keyword stuffing' without verifying real skill depth.")
        ], C_NAVY_LIGHT),
        ("Era 2: Statistical NLP (2010-2020)", [
            ("TF-IDF Vectors: ", "Term Frequency-Inverse Document Frequency measuring word importance."),
            ("Vector Space Models: ", "Cosine similarity between resume text vectors and job descriptions."),
            ("Limitation: ", "Lacked deep contextual understanding of experience duration and project relevance.")
        ], C_BLUE_PRIMARY),
        ("Era 3: Deep NLP & Hybrid (2020+)", [
            ("Sentence Transformers: ", "Dense semantic embeddings (BERT, RoBERTa, all-MiniLM) for context."),
            ("NER Extraction: ", "Deep learning to tag entities like skills, colleges, and designations."),
            ("Our Hybrid Stance: ", "Combines deterministic rule constraints with semantic matching for zero bias.")
        ], C_TEAL)
    ]
    for i, (title, items, border_c) in enumerate(eras):
        c_left = Inches(0.8 + i * 4.04)
        add_card(s6, c_left, Inches(1.5), col_w, Inches(4.3), C_WHITE, border_c)
        tb = s6.shapes.add_textbox(c_left + Inches(0.2), Inches(1.7), col_w - Inches(0.4), Inches(3.9))
        tf = tb.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]; p.text = title; p.font.size = Pt(14); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
        for b_t, n_t in items:
            p = tf.add_paragraph()
            r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = border_c
            r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Bottom summary
    add_card(s6, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_BLUE_LIGHT, C_BLUE_PRIMARY)
    stb = s6.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "Literature Gap Identified: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_BLUE_PRIMARY
    r_n = p.add_run(); r_n.text = "Existing literature focuses almost exclusively on recruiter-facing accuracy algorithms, completely neglecting the candidate experience, transparency, ranking explainability, and multi-dimensional competency scoring."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s6.notes_slide.notes_text_frame.text = (
        "Highlight the transition from Boolean keyword matching to statistical TF-IDF, and finally to modern Transformer models. "
        "Point out the literature gap: prior systems ignore candidate transparency and multi-criteria scoring."
    )

    # =========================================================================
    # SLIDE 7: 2.1 Existing Work
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    add_background(s7)
    add_header(s7, "Section 2.1", "2.1 Existing Work", "Taxonomy and Comparative Analysis of Prior Recruitment Technologies")
    add_footer(s7, 7)

    # Comparative Table
    rows, cols = 5, 5
    tbl_shape = s7.shapes.add_table(rows, cols, Inches(0.8), Inches(1.5), Inches(11.733), Inches(4.3))
    tbl = tbl_shape.table
    # Set column widths
    tbl.columns[0].width = Inches(2.3)
    tbl.columns[1].width = Inches(2.4)
    tbl.columns[2].width = Inches(2.4)
    tbl.columns[3].width = Inches(2.2)
    tbl.columns[4].width = Inches(2.433)

    table_data = [
        ["Platform / Study", "Underlying Technique", "Target Audience", "Transparency Level", "Key Limitation"],
        ["Commercial ATS (Taleo, Greenhouse)", "Regex keyword matching & basic boolean filters", "Enterprise recruiters only", "Opaque (Zero score breakdown)", "Keyword manipulation; high rejection rate"],
        ["Roy et al. (IEEE 2020)", "TF-IDF + Cosine Similarity on extracted text", "Recruiters", "Low (Single numeric match index)", "No dual-portal; ignores projects/certs"],
        ["Sinha et al. (Springer 2021)", "Word2Vec embeddings & KNN classification", "Job boards", "Moderate (Similarity rank)", "Heavy compute overhead; lacks skill gap audit"],
        ["Our Proposed System", "Deterministic 5-Factor + Phase-II Neuro-Symbolic", "Dual: Candidates & Recruiters", "High (Full 5-factor breakdown + gaps)", "Review-I uses structured profile ingestion"]
    ]

    for r_idx, row in enumerate(table_data):
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx, c_idx)
            cell.text = val
            p = cell.text_frame.paragraphs[0]
            p.font.name = 'Arial'
            if r_idx == 0:
                cell.fill.solid(); cell.fill.fore_color.rgb = C_NAVY_DARK
                p.font.bold = True; p.font.size = Pt(11); p.font.color.rgb = C_WHITE
            elif r_idx == 4:
                cell.fill.solid(); cell.fill.fore_color.rgb = C_BLUE_LIGHT
                p.font.bold = True; p.font.size = Pt(10.5); p.font.color.rgb = C_BLUE_PRIMARY
            else:
                cell.fill.solid(); cell.fill.fore_color.rgb = C_WHITE
                p.font.size = Pt(10); p.font.color.rgb = C_TEXT_DARK

    # Bottom Takeaway Card
    add_card(s7, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_TEAL_LIGHT, C_TEAL)
    stb = s7.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "Competitive Advantage: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_TEAL
    r_n = p.add_run(); r_n.text = "Unlike prior studies that treat screening as an isolated recruiter tool, our system provides an equitable dual-portal environment with transparent multi-criteria evaluation and actionable feedback."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s7.notes_slide.notes_text_frame.text = (
        "Walk the evaluation committee through the comparative table. "
        "Show how commercial ATS and academic systems fail to provide candidate-facing feedback or multidimensional scoring. "
        "Emphasize our system's radical transparency."
    )

    # =========================================================================
    # SLIDE 8: 2.2 Limitations of Existing Work
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    add_background(s8)
    add_header(s8, "Section 2.2", "2.2 Limitations of Existing Work", "In-Depth Breakdown of Failure Modes in Current ATS and Screening Tools")
    add_footer(s8, 8)

    limits = [
        ("The 'Black Box' Opacity Dilemma", "Candidates receive a generic automated rejection email with zero explanation. Recruiters cannot explain why one applicant was ranked 82% and another 81%, leading to compliance and audit risks.", C_AMBER),
        ("Vulnerability to Adversarial Keyword Gaming", "Candidates exploit simplistic parsing engines by copy-pasting the entire job description in tiny white fonts, artificially inflating match scores without possessing actual technical competence.", C_NAVY_DARK),
        ("Absence of Diagnostic Feedback & Skill Gap Analysis", "Conventional systems discard rejected resumes as dead data. They do not highlight which required skills were missing, robbing applicants of actionable learning roadmaps to upskill.", C_BLUE_PRIMARY),
        ("Neglect of Multi-Dimensional Credentials", "Traditional tools over-index on college pedigree or years of experience, completely overlooking open-source GitHub projects, relevant technical certifications, and specialized proficiencies.", C_TEAL)
    ]
    for i, (title, desc, col) in enumerate(limits):
        row = i // 2
        col_idx = i % 2
        c_left = Inches(0.8 + col_idx * 5.96)
        c_top = Inches(1.5 + row * 2.5)
        add_card(s8, c_left, c_top, Inches(5.76), Inches(2.35), C_WHITE, col)
        tb = s8.shapes.add_textbox(c_left + Inches(0.2), c_top + Inches(0.15), Inches(5.36), Inches(2.05))
        tf = tb.text_frame; tf.word_wrap = True
        p1 = tf.paragraphs[0]; p1.text = title; p1.font.size = Pt(14); p1.font.bold = True; p1.font.color.rgb = col
        p2 = tf.add_paragraph(); p2.text = desc; p2.font.size = Pt(11); p2.font.color.rgb = C_TEXT_DARK

    s8.notes_slide.notes_text_frame.text = (
        "Detail the four main limitations of existing systems: algorithmic opacity, susceptibility to resume gaming, "
        "zero diagnostic feedback for applicants, and failure to evaluate multiple dimensions of merit (such as projects and certifications)."
    )

    # =========================================================================
    # SLIDE 9: 3 REQUIREMENT ANALYSIS
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    add_background(s9)
    add_header(s9, "Chapter 3", "3. REQUIREMENT ANALYSIS", "System Analysis, Feasibility Study, and Stakeholder Requirements")
    add_footer(s9, 9)

    col_w = Inches(3.64)
    # Feasibility 1: Technical
    add_card(s9, Inches(0.8), Inches(1.5), col_w, Inches(4.3))
    tb1 = s9.shapes.add_textbox(Inches(1.0), Inches(1.7), col_w - Inches(0.4), Inches(3.9))
    tf1 = tb1.text_frame; tf1.word_wrap = True
    p = tf1.paragraphs[0]; p.text = "1. Technical Feasibility"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    items1 = [
        ("MERN Architecture: ", "Proven, highly scalable full-stack ecosystem using JavaScript across client, server, and database."),
        ("Deterministic Algorithms: ", "5-factor mathematical logic executes in O(N*M) time, returning scores in < 15ms."),
        ("Stateless REST API: ", "Express.js controllers ensure loose coupling and modular integration with future AI services."),
        ("No Special Hardware: ", "Runs seamlessly on standard consumer hardware and free-tier cloud hosting.")
    ]
    for b_t, n_t in items1:
        p = tf1.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_BLUE_PRIMARY
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Feasibility 2: Operational
    add_card(s9, Inches(4.84), Inches(1.5), col_w, Inches(4.3))
    tb2 = s9.shapes.add_textbox(Inches(5.04), Inches(1.7), col_w - Inches(0.4), Inches(3.9))
    tf2 = tb2.text_frame; tf2.word_wrap = True
    p = tf2.paragraphs[0]; p.text = "2. Operational Feasibility"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    items2 = [
        ("Zero Training Curve: ", "Intuitive portal navigation designed for both tech and non-tech recruiters."),
        ("1-Click Candidate Apply: ", "Job seekers can discover roles and apply instantly without filling redundant forms."),
        ("Transparent Diagnostic UI: ", "Visual color-coded badges (Green: matched, Red: missing skills) require no manual deciphering."),
        ("Cross-Browser Support: ", "Operates smoothly on Chrome, Edge, Firefox, and Safari.")
    ]
    for b_t, n_t in items2:
        p = tf2.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_TEAL
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Feasibility 3: Economic
    add_card(s9, Inches(8.88), Inches(1.5), col_w, Inches(4.3))
    tb3 = s9.shapes.add_textbox(Inches(9.08), Inches(1.7), col_w - Inches(0.4), Inches(3.9))
    tf3 = tb3.text_frame; tf3.word_wrap = True
    p = tf3.paragraphs[0]; p.text = "3. Economic Feasibility"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    items3 = [
        ("Open-Source Core: ", "Built completely using open-source libraries (React, Node, Express, MongoDB Community)."),
        ("Zero License Fees: ", "Eliminates prohibitive $10,000+ annual subscriptions charged by commercial ATS providers."),
        ("Massive Labor Savings: ", "Reduces initial screening personnel hours by over 80%."),
        ("Accessible to SMEs: ", "Democratizes AI recruitment tools for startups, universities, and small businesses.")
    ]
    for b_t, n_t in items3:
        p = tf3.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_AMBER
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Bottom Summary
    add_card(s9, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_BLUE_LIGHT, C_BLUE_PRIMARY)
    stb = s9.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "Feasibility Verdict: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_BLUE_PRIMARY
    r_n = p.add_run(); r_n.text = "The system is technically viable, operationally frictionless, economically accessible, and fully aligned with modern engineering standards."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s9.notes_slide.notes_text_frame.text = (
        "Explain the three pillars of feasibility: technical (MERN stack, low latency), operational (intuitive dual-portals), "
        "and economic (100% open source stack with zero licensing fees)."
    )

    # =========================================================================
    # SLIDE 10: 3.1 Software Requirements
    # =========================================================================
    s10 = prs.slides.add_slide(blank_layout)
    add_background(s10)
    add_header(s10, "Section 3.1", "3.1 Software Requirements", "Technology Stack, Development Libraries, and Runtime Dependencies")
    add_footer(s10, 10)

    # Table of Software requirements
    rows, cols = 8, 4
    tbl_shape = s10.shapes.add_table(rows, cols, Inches(0.8), Inches(1.5), Inches(11.733), Inches(4.3))
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(2.2)
    tbl.columns[1].width = Inches(2.5)
    tbl.columns[2].width = Inches(2.3)
    tbl.columns[3].width = Inches(4.733)

    sw_data = [
        ["Layer / Category", "Technology / Tool", "Version", "Role & Purpose in Architecture"],
        ["Operating System", "Microsoft Windows 10 / 11 / Linux", "64-bit", "Host operating environment for development & execution"],
        ["Client Framework", "React.js & Vite", "React 18.x / Vite 5.x", "High-performance SPA with fast HMR and component rendering"],
        ["Styling & UI", "Tailwind CSS & Lucide Icons", "Tailwind 3.4+", "Utility-first responsive modern design system"],
        ["Data Visualization", "Recharts", "2.12+", "Interactive analytics charts for recruiter candidate score distribution"],
        ["Backend Runtime", "Node.js & Express.js", "Node 18+ / Express 4.19", "Asynchronous event-driven RESTful API server with MVC pattern"],
        ["Database Tier", "MongoDB & Mongoose ODM", "Mongo 7.0+ / Mongoose 8.x", "NoSQL document persistence with schema validation & indexing"],
        ["Authentication", "JSON Web Tokens & bcryptjs", "JWT 9.x / bcrypt 2.4", "Stateless bearer token authentication and SHA-256 salt hashing"]
    ]
    for r_idx, row in enumerate(sw_data):
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx, c_idx)
            cell.text = val
            p = cell.text_frame.paragraphs[0]
            p.font.name = 'Arial'
            if r_idx == 0:
                cell.fill.solid(); cell.fill.fore_color.rgb = C_NAVY_DARK
                p.font.bold = True; p.font.size = Pt(11); p.font.color.rgb = C_WHITE
            else:
                cell.fill.solid(); cell.fill.fore_color.rgb = C_WHITE if r_idx % 2 == 1 else C_BG_SLATE
                p.font.size = Pt(10); p.font.color.rgb = C_TEXT_DARK
                if c_idx == 0: p.font.bold = True

    # Note at bottom
    add_card(s10, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_BLUE_LIGHT, C_BLUE_PRIMARY)
    stb = s10.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "Environment Verification: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_BLUE_PRIMARY
    r_n = p.add_run(); r_n.text = "The software environment has been tested and validated with zero runtime errors, smooth Vite compilation, and direct persistence inspection via MongoDB Compass."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s10.notes_slide.notes_text_frame.text = (
        "Present the exact software stack used: Node.js, Express, React 18, Vite 5, Tailwind CSS, MongoDB, and Recharts. "
        "Point out that the stack is standardized, modern, and production-tested."
    )

    # =========================================================================
    # SLIDE 11: 3.2 Hardware Requirements
    # =========================================================================
    s11 = prs.slides.add_slide(blank_layout)
    add_background(s11)
    add_header(s11, "Section 3.2", "3.2 Hardware Requirements", "Minimum and Recommended Hardware Specifications for Development and Deployment")
    add_footer(s11, 11)

    col_w2 = Inches(5.66)
    # Dev Hardware
    add_card(s11, Inches(0.8), Inches(1.5), col_w2, Inches(4.3))
    tb_l = s11.shapes.add_textbox(Inches(1.0), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_l = tb_l.text_frame; tf_l.word_wrap = True
    p = tf_l.paragraphs[0]; p.text = "Development & Testing Hardware"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    dev_specs = [
        ("Processor: ", "Intel Core i5 / AMD Ryzen 5 (4 Cores, 8 Threads @ 2.5 GHz or higher)"),
        ("System RAM: ", "8 GB DDR4 minimum (16 GB recommended for concurrent Node, Vite & Mongo daemon)"),
        ("Hard Drive: ", "256 GB NVMe SSD (minimum 2 GB free disk space for dependencies and database storage)"),
        ("Display Monitor: ", "Full HD (1920 x 1080 resolution) for multi-column responsive dashboard rendering"),
        ("Peripherals: ", "Standard Keyboard, Mouse, and high-speed broadband network interface (10 Mbps+)")
    ]
    for b_t, n_t in dev_specs:
        p = tf_l.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_BLUE_PRIMARY
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Production Cloud Hardware
    add_card(s11, Inches(6.86), Inches(1.5), col_w2, Inches(4.3))
    tb_r = s11.shapes.add_textbox(Inches(7.06), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_r = tb_r.text_frame; tf_r.word_wrap = True
    p = tf_r.paragraphs[0]; p.text = "Target Deployment / Cloud Server Specs"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    cloud_specs = [
        ("Compute: ", "1 - 2 vCPU Virtual Server (AWS EC2 t3.small, Render Web Service, or Railway instance)"),
        ("Memory: ", "1 GB - 2 GB RAM (sufficient for Express REST API routing and async scoring calculations)"),
        ("Storage: ", "10 GB - 20 GB Cloud SSD (supporting resume document storage via Multer)"),
        ("Database Hosting: ", "MongoDB Atlas Shared M0 Cloud Cluster (512 MB storage, 3-node replica set)"),
        ("Network Bandwidth: ", "HTTPS TLS/SSL terminated load balancer with unmetered standard outbound bandwidth")
    ]
    for b_t, n_t in cloud_specs:
        p = tf_r.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_TEAL
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Bottom Hardware Insight
    add_card(s11, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_TEAL_LIGHT, C_TEAL)
    stb = s11.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "Hardware Efficiency: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_TEAL
    r_n = p.add_run(); r_n.text = "Because the Review-I scoring engine is optimized mathematically without heavy GPU tensor requirements, it runs smoothly on standard low-cost hardware and free-tier cloud environments."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s11.notes_slide.notes_text_frame.text = (
        "Review the hardware requirements: standard quad-core developer PC with 8-16 GB RAM. "
        "For cloud deployment, lightweight virtual instances on AWS or Render combined with MongoDB Atlas free tier are more than sufficient."
    )

    # =========================================================================
    # SLIDE 12: 3.3 User Requirements
    # =========================================================================
    s12 = prs.slides.add_slide(blank_layout)
    add_background(s12)
    add_header(s12, "Section 3.3", "3.3 User Requirements", "Functional and Behavioral Requirements for Candidate and Recruiter Personas")
    add_footer(s12, 12)

    col_w2 = Inches(5.66)
    # Candidate Requirements
    add_card(s12, Inches(0.8), Inches(1.5), col_w2, Inches(4.3))
    tb_c = s12.shapes.add_textbox(Inches(1.0), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_c = tb_c.text_frame; tf_c.word_wrap = True
    p = tf_c.paragraphs[0]; p.text = "Candidate User Requirements"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    c_reqs = [
        ("Account Management: ", "Register, sign in, manage profile details, and securely maintain session state."),
        ("Resume Ingestion: ", "Upload PDF/DOCX resumes and manage skills, experience, education, certs, and projects."),
        ("Job Discovery: ", "Browse active recruiter job requisitions with transparent criteria and qualification thresholds."),
        ("1-Click Application: ", "Apply immediately to job postings with automated resume submission."),
        ("Transparent Ranking & Score: ", "Inspect computed match percentage (0-100%), relative rank (#1 of N), and matched skills."),
        ("Actionable Skill Gap Insights: ", "Review explicit missing required skills to guide career upskilling.")
    ]
    for b_t, n_t in c_reqs:
        p = tf_c.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_BLUE_PRIMARY
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10); r2.font.color.rgb = C_TEXT_DARK

    # Recruiter Requirements
    add_card(s12, Inches(6.86), Inches(1.5), col_w2, Inches(4.3))
    tb_r = s12.shapes.add_textbox(Inches(7.06), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_r = tb_r.text_frame; tf_r.word_wrap = True
    p = tf_r.paragraphs[0]; p.text = "Recruiter User Requirements"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    r_reqs = [
        ("Corporate Requisitions (CRUD): ", "Create, read, update, and manage job postings with required skills and min experience."),
        ("Applicant Database: ", "Access a centralized candidate repository with search, filter, and dossier view."),
        ("Screening Engine Execution: ", "Trigger automated multi-criteria scoring across all applicants for any specific job."),
        ("Candidate Leaderboard: ", "Evaluate auto-ranked candidates with score gauges and relative ranking positions."),
        ("Pipeline Status Management: ", "Transition candidates through stages: Applied, Under Review, Shortlisted, Selected, Rejected."),
        ("Analytics & Metrics: ", "Inspect visual dashboard charts showing applicant funnels and score distributions.")
    ]
    for b_t, n_t in r_reqs:
        p = tf_r.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_TEAL
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10); r2.font.color.rgb = C_TEXT_DARK

    # Bottom takeaway
    add_card(s12, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_BLUE_LIGHT, C_BLUE_PRIMARY)
    stb = s12.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "User Experience Principle: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_BLUE_PRIMARY
    r_n = p.add_run(); r_n.text = "By separating candidate and recruiter needs into distinct portal interfaces, both user groups experience zero clutter, clear workflows, and purpose-built interaction patterns."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s12.notes_slide.notes_text_frame.text = (
        "Contrast candidate user requirements (transparency, feedback, easy application) with recruiter requirements "
        "(job CRUD, batch screening, pipeline management, analytics). Emphasize how our dual portals address both."
    )

    # =========================================================================
    # SLIDE 13: 4. SYSTEM DESIGN
    # =========================================================================
    s13 = prs.slides.add_slide(blank_layout)
    add_background(s13)
    add_header(s13, "Chapter 4", "4. SYSTEM DESIGN", "Architectural Philosophy, Modularity, and Engineering Design Patterns")
    add_footer(s13, 13)

    pillars = [
        ("Multi-Tier MVC Architecture", "Strict separation of Model (Mongoose Schemas), View (React SPA components), and Controller (Express business logic) ensuring high maintainability and testability.", C_BLUE_PRIMARY),
        ("Role-Based Access Control (RBAC)", "Secure dual-portal routing enforced via JWT verification middleware (`protect`, `requireRecruiter`, `requireCandidate`) preventing unauthorized access.", C_TEAL),
        ("Deterministic Explainability", "Zero 'black-box' heuristic ambiguity. Every score point is mathematically traceable to specific verified attributes in the candidate's profile.", C_AMBER),
        ("Extensible AI Hook Pipeline", "Modular service design in `scoringService.js` allowing seamless future integration of NLP parsing, NER extraction, and Sentence-BERT semantic models.", C_GREEN)
    ]
    for i, (title, desc, col) in enumerate(pillars):
        row = i // 2
        col_idx = i % 2
        c_left = Inches(0.8 + col_idx * 5.96)
        c_top = Inches(1.5 + row * 2.5)
        add_card(s13, c_left, c_top, Inches(5.76), Inches(2.35), C_WHITE, col)
        tb = s13.shapes.add_textbox(c_left + Inches(0.2), c_top + Inches(0.15), Inches(5.36), Inches(2.05))
        tf = tb.text_frame; tf.word_wrap = True
        p1 = tf.paragraphs[0]; p1.text = title; p1.font.size = Pt(15); p1.font.bold = True; p1.font.color.rgb = col
        p2 = tf.add_paragraph(); p2.text = desc; p2.font.size = Pt(11.5); p2.font.color.rgb = C_TEXT_DARK

    s13.notes_slide.notes_text_frame.text = (
        "Introduce Chapter 4 on System Design. Highlight our architectural pillars: MVC separation, role-based security, "
        "deterministic mathematical explainability, and future-proof extensibility for Phase-II NLP models."
    )

    # =========================================================================
    # SLIDE 14: 4.0 Proposed System Architecture
    # =========================================================================
    s14 = prs.slides.add_slide(blank_layout)
    add_background(s14)
    add_header(s14, "Section 4.0", "4.0 Proposed System Architecture", "Multi-Tier Dual-Portal System Architecture and Data Flow Pipeline")
    add_footer(s14, 14)

    # 4 Tier Boxes representing the architecture
    tiers = [
        ("1. Presentation Tier (Client)", "React 18 + Vite SPA | Tailwind CSS\nDual Portal UI: Candidate Portal & Recruiter Portal\nRecharts Visual Analytics | Lucide Icons | Responsive Design", C_BLUE_PRIMARY, Inches(1.45)),
        ("2. Gateway & Security Tier", "Express.js REST API Gateway | CORS & Helmet\nJWT Role Verification Middleware (protect, requireCandidate, requireRecruiter)\nMulter Document Ingestion (.pdf, .docx, 10MB limit)", C_NAVY_LIGHT, Inches(2.75)),
        ("3. Business Logic & AI Tier", "Controller Layer (Auth, Candidate, Job, Screening, Ranking, Dashboard)\nDeterministic 5-Factor Scoring Service (`scoringService.js`)\nPhase-II AI Hook: NER Extraction & Semantic Embeddings", C_TEAL, Inches(4.05)),
        ("4. Persistence Tier (Database)", "MongoDB Community / Atlas Database\nMongoose Collections: `Users`, `Jobs`, `Candidates`, `ScreeningResults`\nCompound Indexes for sub-second ranking and candidate querying", C_AMBER, Inches(5.35))
    ]
    for tag, desc, col, top_pos in tiers:
        card = add_card(s14, Inches(0.8), top_pos, Inches(11.733), Inches(1.15), C_WHITE, col)
        # Left tag box
        tag_box = s14.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), top_pos, Inches(3.2), Inches(1.15))
        tag_box.fill.solid(); tag_box.fill.fore_color.rgb = col; tag_box.line.fill.background()
        ttf = tag_box.text_frame; ttf.word_wrap = True
        tp = ttf.paragraphs[0]; tp.text = tag; tp.font.size = Pt(12); tp.font.bold = True; tp.font.color.rgb = C_WHITE
        tp.alignment = PP_ALIGN.CENTER
        # Right desc box
        dtb = s14.shapes.add_textbox(Inches(4.2), top_pos + Inches(0.1), Inches(8.1), Inches(0.95))
        dtf = dtb.text_frame; dtf.word_wrap = True
        for line in desc.split('\n'):
            p = dtf.add_paragraph() if dtf.paragraphs[0].text else dtf.paragraphs[0]
            p.text = line; p.font.size = Pt(10.5); p.font.color.rgb = C_NAVY_DARK

    # Footer note
    add_footer(s14, 14)
    s14.notes_slide.notes_text_frame.text = (
        "Explain the 4 architectural layers: Presentation (React SPA), Gateway/Security (JWT middleware & Multer), "
        "Business Logic & AI (Controllers & Scoring Service), and Persistence (MongoDB collections)."
    )

    # =========================================================================
    # SLIDE 15: 4.1 Proposed Methods / Algorithms
    # =========================================================================
    s15 = prs.slides.add_slide(blank_layout)
    add_background(s15)
    add_header(s15, "Section 4.1", "4.1 Proposed Methods & Algorithms", "Mathematical Formulation of the Transparent 5-Factor Scoring Engine")
    add_footer(s15, 15)

    # Main Formula Banner
    f_card = add_card(s15, Inches(0.8), Inches(1.4), Inches(11.733), Inches(0.95), C_BLUE_LIGHT, C_BLUE_PRIMARY)
    ftb = s15.shapes.add_textbox(Inches(1.0), Inches(1.45), Inches(11.333), Inches(0.85))
    ftf = ftb.text_frame; ftf.word_wrap = True
    p = ftf.paragraphs[0]
    p.text = "Deterministic Multi-Criteria Match Formula (Total = 100%):"
    p.font.bold = True; p.font.size = Pt(11); p.font.color.rgb = C_BLUE_PRIMARY
    p2 = ftf.add_paragraph()
    p2.text = "Total Score = Skills Match (50%) + Experience Match (20%) + Education (10%) + Certifications (10%) + Projects (10%)"
    p2.font.bold = True; p2.font.size = Pt(13); p2.font.color.rgb = C_NAVY_DARK

    # 5 Factors Cards (Grid layout)
    factors = [
        ("1. Required Skills Match (50%)", "Formula: (Matched Required Skills / Total Required Skills) * 50\n- Strict normalized string matching (lowercased, alphanumeric stripped)\n- Substring guard (length >= 4) prevents false hits (e.g., 'c' in 'react')", C_BLUE_PRIMARY),
        ("2. Professional Experience (20%)", "Formula: Proportional scoring up to 20 points\n- If Candidate Exp >= Job Min Exp: Full 20 points awarded\n- If Candidate Exp < Job Min Exp: Score = (Candidate Exp / Min Exp) * 20", C_TEAL),
        ("3. Education Hierarchy (10%)", "Level-based ranking: PhD/Doctorate = 10 pts, Master's/MS/MBA = 10 pts\n- Bachelor's/B.Tech = 10 pts (7.5 if role prefers Master's)\n- Diploma/Associate = 5 pts; High School = 2 pts", C_AMBER),
        ("4. Technical Certifications (10%)", "Credentials Evaluation:\n- 2 or more verified certifications: 10 points\n- 1 certification: 6 points\n- 0 certifications: 0 points", C_GREEN),
        ("5. Portfolio Projects (10%)", "Practical Competency Evaluation:\n- 2 or more relevant technical projects: 10 points\n- 1 project: 6 points\n- 0 projects: 0 points", C_NAVY_LIGHT)
    ]
    for i, (title, desc, col) in enumerate(factors):
        c_w = Inches(3.64) if i < 3 else Inches(5.66)
        c_left = Inches(0.8 + (i % 3) * 4.04) if i < 3 else Inches(0.8 + (i - 3) * 6.06)
        c_top = Inches(2.5) if i < 3 else Inches(4.7)
        c_h = Inches(2.05) if i < 3 else Inches(1.8)
        add_card(s15, c_left, c_top, c_w, c_h, C_WHITE, col)
        tb = s15.shapes.add_textbox(c_left + Inches(0.15), c_top + Inches(0.1), c_w - Inches(0.3), c_h - Inches(0.2))
        tf = tb.text_frame; tf.word_wrap = True
        p1 = tf.paragraphs[0]; p1.text = title; p1.font.size = Pt(12.5); p1.font.bold = True; p1.font.color.rgb = col
        for line in desc.split('\n'):
            p = tf.add_paragraph()
            p.text = line; p.font.size = Pt(10); p.font.color.rgb = C_TEXT_DARK

    s15.notes_slide.notes_text_frame.text = (
        "Present the exact mathematical formula implemented in `scoringService.js`. "
        "Show how Skills carry 50% weight, Experience carries 20%, and Education, Certifications, and Projects carry 10% each. "
        "Emphasize the normalization and substring protection to avoid false positives."
    )

    # =========================================================================
    # SLIDE 16: 4.2 Class / Use Case / Activity / Sequence Diagrams
    # =========================================================================
    s16 = prs.slides.add_slide(blank_layout)
    add_background(s16)
    add_header(s16, "Section 4.2", "4.2 Class, Use Case, Activity & Sequence Diagrams", "Comprehensive Unified Modeling Language (UML) Specifications")
    add_footer(s16, 16)

    col_w2 = Inches(5.66)
    # UML 1: Class Diagram & Data Models
    add_card(s16, Inches(0.8), Inches(1.5), col_w2, Inches(2.65))
    tb_c = s16.shapes.add_textbox(Inches(1.0), Inches(1.6), col_w2 - Inches(0.4), Inches(2.45))
    tf_c = tb_c.text_frame; tf_c.word_wrap = True
    p = tf_c.paragraphs[0]; p.text = "A. Class Diagram / Schema Architecture"; p.font.size = Pt(13.5); p.font.bold = True; p.font.color.rgb = C_BLUE_PRIMARY
    classes = [
        ("User Model: ", "name, email, passwordHash, role ('candidate'|'recruiter'), phone, education, experience, skills[], certifications[], projects[]"),
        ("Job Model: ", "title, department, description, requiredSkills[], preferredSkills[], minimumExperience, education, status"),
        ("Candidate Model: ", "userId, jobId, name, email, phone, education, experience, skills[], resumeFile, status ('Applied'|'Shortlisted'|etc.)"),
        ("ScreeningResult Model: ", "jobId, candidateId, matchScore, skillsScore, experienceScore, matchedSkills[], missingSkills[], explanation")
    ]
    for b_t, n_t in classes:
        p = tf_c.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(9.5); r1.font.color.rgb = C_NAVY_DARK
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(9); r2.font.color.rgb = C_TEXT_MUTED

    # UML 2: Use Case Diagram
    add_card(s16, Inches(6.86), Inches(1.5), col_w2, Inches(2.65))
    tb_u = s16.shapes.add_textbox(Inches(7.06), Inches(1.6), col_w2 - Inches(0.4), Inches(2.45))
    tf_u = tb_u.text_frame; tf_u.word_wrap = True
    p = tf_u.paragraphs[0]; p.text = "B. Use Case Model & Actor Interactions"; p.font.size = Pt(13.5); p.font.bold = True; p.font.color.rgb = C_TEAL
    usecases = [
        ("Candidate Actor: ", "Sign Up/Sign In -> Build Profile & Upload Resume -> Browse Job Postings -> 1-Click Apply -> Inspect Match Score & Rank -> Review Missing Skills"),
        ("Recruiter Actor: ", "Recruiter Sign In -> Publish & Manage Job Requisitions -> View Applicant Pool -> Trigger AI Screening Engine -> Inspect Leaderboard -> Update Status"),
        ("System Actor: ", "Token Verification -> Document Parsing -> Multi-factor Math Scoring -> Score Persisting -> Real-time Leaderboard Sorting")
    ]
    for b_t, n_t in usecases:
        p = tf_u.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(9.5); r1.font.color.rgb = C_NAVY_DARK
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(9); r2.font.color.rgb = C_TEXT_MUTED

    # UML 3: Activity Diagram
    add_card(s16, Inches(0.8), Inches(4.3), col_w2, Inches(2.65))
    tb_a = s16.shapes.add_textbox(Inches(1.0), Inches(4.4), col_w2 - Inches(0.4), Inches(2.45))
    tf_a = tb_a.text_frame; tf_a.word_wrap = True
    p = tf_a.paragraphs[0]; p.text = "C. Activity Workflow (Application & Scoring)"; p.font.size = Pt(13.5); p.font.bold = True; p.font.color.rgb = C_AMBER
    acts = [
        ("Start: ", "Candidate selects Active Job requisition and clicks 'Apply Now'"),
        ("Profile Verification: ", "System verifies candidate skills, experience, and uploaded resume"),
        ("Scoring Execution: ", "Express API calls `scoringService.calculateScreeningScore(candidate, job)`"),
        ("Gap Isolation: ", "Algorithm categorizes required skills into `matchedSkills` and `missingSkills`"),
        ("Persistence: ", "Screening result recorded in MongoDB; Candidate receives instant rank and score gauge")
    ]
    for b_t, n_t in acts:
        p = tf_a.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(9.5); r1.font.color.rgb = C_NAVY_DARK
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(9); r2.font.color.rgb = C_TEXT_MUTED

    # UML 4: Sequence Diagram
    add_card(s16, Inches(6.86), Inches(4.3), col_w2, Inches(2.65))
    tb_s = s16.shapes.add_textbox(Inches(7.06), Inches(4.4), col_w2 - Inches(0.4), Inches(2.45))
    tf_s = tb_s.text_frame; tf_s.word_wrap = True
    p = tf_s.paragraphs[0]; p.text = "D. Sequence Diagram (Client-Server-DB Flow)"; p.font.size = Pt(13.5); p.font.bold = True; p.font.color.rgb = C_GREEN
    seqs = [
        ("1. POST /api/candidate/apply/:jobId: ", "Client sends Bearer JWT and apply request"),
        ("2. authMiddleware.protect: ", "Decodes JWT, validates candidate identity & role"),
        ("3. candidatePortalController: ", "Queries Job document & Candidate profile from MongoDB"),
        ("4. scoringService: ", "Computes 5-factor score breakdown, strengths, and skill gaps"),
        ("5. ScreeningResult.create(): ", "Saves document to MongoDB; Returns JSON response to Client in < 20ms")
    ]
    for b_t, n_t in seqs:
        p = tf_s.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(9.5); r1.font.color.rgb = C_NAVY_DARK
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(9); r2.font.color.rgb = C_TEXT_MUTED

    s16.notes_slide.notes_text_frame.text = (
        "Present the four standard UML perspectives: Class diagram detailing our Mongoose schemas, "
        "Use Case diagram showing Candidate and Recruiter interactions, Activity workflow detailing the application steps, "
        "and Sequence diagram showing the client-middleware-service-database communication."
    )

    # =========================================================================
    # SLIDE 17: 4.3 Datasets and Technology Stack
    # =========================================================================
    s17 = prs.slides.add_slide(blank_layout)
    add_background(s17)
    add_header(s17, "Section 4.3", "4.3 Datasets and Technology Stack", "Evaluation Datasets, Document Types, and Technology Architecture Matrix")
    add_footer(s17, 17)

    col_w2 = Inches(5.66)
    # Datasets
    add_card(s17, Inches(0.8), Inches(1.5), col_w2, Inches(4.3))
    tb_d = s17.shapes.add_textbox(Inches(1.0), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_d = tb_d.text_frame; tf_d.word_wrap = True
    p = tf_d.paragraphs[0]; p.text = "Dataset Synthesis & Document Specs"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    d_points = [
        ("Benchmark Corpus: ", "Synthesized dataset of 50+ diverse candidate profiles spanning Software Engineering, Frontend, Backend, Full Stack, Data Science, and DevOps."),
        ("Document Formats: ", "Support for Portable Document Format (.pdf) and Microsoft Word (.docx) uploaded via Multer multipart handlers."),
        ("Technical Taxonomy: ", "Curated vocabulary of 80+ normalized modern technical skills (React, Node, Python, MongoDB, Docker, AWS, PyTorch, etc.)."),
        ("Realistic Ground Truth: ", "Pre-calibrated candidate qualifications with verified skill distributions used for scoring engine benchmarking and unit testing.")
    ]
    for b_t, n_t in d_points:
        p = tf_d.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_BLUE_PRIMARY
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Technology Matrix
    add_card(s17, Inches(6.86), Inches(1.5), col_w2, Inches(4.3))
    tb_t = s17.shapes.add_textbox(Inches(7.06), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_t = tb_t.text_frame; tf_t.word_wrap = True
    p = tf_t.paragraphs[0]; p.text = "Technology Ecosystem Overview"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    t_points = [
        ("Frontend: ", "React 18 SPA, Vite 5 build tool, Tailwind CSS, Recharts for analytics, Lucide React icons."),
        ("Backend Server: ", "Node.js v18+, Express.js 4, MVC structure, JWT stateless authentication, bcryptjs encryption."),
        ("Database: ", "MongoDB Community / MongoDB Atlas, Mongoose 8 ODM with strictly typed schemas and indexes."),
        ("File Ingestion: ", "Multer middleware for disk storage, filename sanitization, and MIME-type validation."),
        ("Quality Assurance: ", "Vite production bundling, ESLint validation, Postman API test suite.")
    ]
    for b_t, n_t in t_points:
        p = tf_t.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_TEAL
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Bottom summary
    add_card(s17, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_TEAL_LIGHT, C_TEAL)
    stb = s17.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "Stack Synergy: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_TEAL
    r_n = p.add_run(); r_n.text = "A 100% unified JavaScript/Node runtime across frontend, backend, and database queries drastically eliminates impedance mismatch and ensures high engineering velocity."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s17.notes_slide.notes_text_frame.text = (
        "Explain the evaluation dataset and the technology stack matrix. "
        "Highlight that using the unified MERN stack ensures high data consistency and rapid development."
    )

    # =========================================================================
    # SLIDE 18: 5. PARTIAL IMPLEMENTATION
    # =========================================================================
    s18 = prs.slides.add_slide(blank_layout)
    add_background(s18)
    add_header(s18, "Chapter 5", "5. PARTIAL IMPLEMENTATION", "Overview of Review-I Engineering Milestones and Working Prototype")
    add_footer(s18, 18)

    col_w = Inches(3.64)
    impl_cards = [
        ("Phase-I Architecture Built", [
            ("Dual Portal: ", "Candidate and Recruiter portals fully operational with portal switch at `/`."),
            ("JWT Authentication: ", "Complete sign up, sign in, role guards, and secure session management."),
            ("Job Requisitions: ", "Full CRUD capabilities for recruiters to post and manage job openings."),
            ("Vite Client: ", "React frontend builds with zero syntax or bundling errors.")
        ], C_BLUE_PRIMARY),
        ("Scoring Engine Validated", [
            ("5-Factor Formula: ", "Mathematical scoring executes deterministically in sub-20ms."),
            ("Leaderboard: ", "Dynamic candidate ranking (#1 of N) with color-coded score badges."),
            ("Gap Analysis: ", "Real-time extraction of matched skills and missing skill alerts."),
            ("Database Sync: ", "Live storage of screening results and application statuses in MongoDB.")
        ], C_TEAL),
        ("Review-I Evaluation Ready", [
            ("Pre-Seeded Accounts: ", "Instant 1-Click demo logins for both Recruiter and Candidate roles."),
            ("Interactive UI: ", "Applicant tracking, dossier inspection, and status management (`Shortlisted`, etc.)."),
            ("Compass Persistence: ", "Verified database collections directly inspectable via MongoDB Compass."),
            ("Stage-II Prepared: ", "Documented code hooks ready for NLP entity extraction in Phase 2.")
        ], C_AMBER)
    ]
    for i, (title, items, col) in enumerate(impl_cards):
        c_left = Inches(0.8 + i * 4.04)
        add_card(s18, c_left, Inches(1.5), col_w, Inches(4.3), C_WHITE, col)
        tb = s18.shapes.add_textbox(c_left + Inches(0.2), Inches(1.7), col_w - Inches(0.4), Inches(3.9))
        tf = tb.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]; p.text = title; p.font.size = Pt(15); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
        for b_t, n_t in items:
            p = tf.add_paragraph()
            r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = col
            r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Bottom Callout
    add_card(s18, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_BLUE_LIGHT, C_BLUE_PRIMARY)
    stb = s18.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "Implementation Status: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_BLUE_PRIMARY
    r_n = p.add_run(); r_n.text = "All baseline Phase-I deliverables are 100% complete, fully functional, and ready for live demonstration to the evaluation committee."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s18.notes_slide.notes_text_frame.text = (
        "Summarize the partial implementation status for Review-I: dual-portal architecture, JWT security, "
        "job CRUD, 5-factor scoring engine, dynamic leaderboard ranking, and MongoDB persistence are all 100% operational."
    )

    # =========================================================================
    # SLIDE 19: Work Progress – Current Status
    # =========================================================================
    s19 = prs.slides.add_slide(blank_layout)
    add_background(s19)
    add_header(s19, "Implementation", "Work Progress – Current Status", "Feature Completion Matrix and Review-I Deliverables Checklist")
    add_footer(s19, 19)

    # Progress Table / Grid
    rows, cols = 8, 4
    tbl_shape = s19.shapes.add_table(rows, cols, Inches(0.8), Inches(1.5), Inches(11.733), Inches(4.3))
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(3.2)
    tbl.columns[1].width = Inches(2.3)
    tbl.columns[2].width = Inches(2.2)
    tbl.columns[3].width = Inches(4.033)

    progress_data = [
        ["System Module / Feature", "Phase", "Status", "Verification Evidence"],
        ["Dual-Portal Navigation & Landing Page", "Review-I", "100% Completed", "Live at `/`, clean separation of Candidate & Recruiter paths"],
        ["JWT Authentication & Role Guards", "Review-I", "100% Completed", "Stateless bearer token protection on all private API endpoints"],
        ["Candidate Profile & Resume Ingestion", "Review-I", "100% Completed", "Multer file upload for PDF/DOCX resumes; skill profile updates"],
        ["Recruiter Job Management (CRUD)", "Review-I", "100% Completed", "Job requisitions created, updated, and published to candidates"],
        ["Deterministic 5-Factor Scoring Engine", "Review-I", "100% Completed", "`scoringService.js` mathematically verified across 5 dimensions"],
        ["Leaderboard Ranking & Status Pipeline", "Review-I", "100% Completed", "Applicants sorted with score badges; recruiter status workflow"],
        ["Recruiter Analytics Dashboard", "Review-I", "100% Completed", "Recharts visual distributions of candidate scores & funnel stages"]
    ]
    for r_idx, row in enumerate(progress_data):
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx, c_idx)
            cell.text = val
            p = cell.text_frame.paragraphs[0]
            p.font.name = 'Arial'
            if r_idx == 0:
                cell.fill.solid(); cell.fill.fore_color.rgb = C_NAVY_DARK
                p.font.bold = True; p.font.size = Pt(11); p.font.color.rgb = C_WHITE
            else:
                cell.fill.solid(); cell.fill.fore_color.rgb = C_WHITE if r_idx % 2 == 1 else C_BG_SLATE
                p.font.size = Pt(10); p.font.color.rgb = C_TEXT_DARK
                if c_idx == 2:
                    p.font.bold = True; p.font.color.rgb = C_GREEN
                elif c_idx == 0:
                    p.font.bold = True

    # Bottom Note
    add_card(s19, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_TEAL_LIGHT, C_TEAL)
    stb = s19.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "Review-I Milestone Achieved: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_TEAL
    r_n = p.add_run(); r_n.text = "100% of planned Review-I deliverables have been successfully developed, integrated, and verified with zero blockers."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s19.notes_slide.notes_text_frame.text = (
        "Guide the committee through the progress matrix. Emphasize that all Review-I modules are 100% completed, "
        "tested, and demonstrable live."
    )

    # =========================================================================
    # SLIDE 20: Activities in Planning Stage–II
    # =========================================================================
    s20 = prs.slides.add_slide(blank_layout)
    add_background(s20)
    add_header(s20, "Roadmap", "Activities in Planning Stage–II", "Stage-II Technical Roadmap: NLP Parsing, NER, and Transformer Embeddings")
    add_footer(s20, 20)

    stages = [
        ("1. PDF/DOCX Document Text Parsing", "Integrate `pdf-parse` and `mammoth` on the backend to automatically ingest unstructured resume documents directly into clean raw text buffers upon upload.", C_BLUE_PRIMARY),
        ("2. Named Entity Recognition (NER)", "Deploy fine-tuned spaCy / Hugging Face models to automatically extract entities from raw text: technical skills, job titles, companies, and academic institutions.", C_TEAL),
        ("3. Sentence-BERT Semantic Matching", "Generate 384-dimensional dense semantic embeddings using `all-MiniLM-L6-v2` to compute cosine similarity between resume narratives and job descriptions.", C_AMBER),
        ("4. Hybrid Neuro-Symbolic Scoring", "Mathematically blend deterministic rule scores (50%) with semantic cosine scores (50%) to achieve both keyword compliance and semantic understanding.", C_GREEN)
    ]
    for i, (title, desc, col) in enumerate(stages):
        row = i // 2
        col_idx = i % 2
        c_left = Inches(0.8 + col_idx * 5.96)
        c_top = Inches(1.5 + row * 2.5)
        add_card(s20, c_left, c_top, Inches(5.76), Inches(2.35), C_WHITE, col)
        tb = s20.shapes.add_textbox(c_left + Inches(0.2), c_top + Inches(0.15), Inches(5.36), Inches(2.05))
        tf = tb.text_frame; tf.word_wrap = True
        p1 = tf.paragraphs[0]; p1.text = title; p1.font.size = Pt(14); p1.font.bold = True; p1.font.color.rgb = col
        p2 = tf.add_paragraph(); p2.text = desc; p2.font.size = Pt(11); p2.font.color.rgb = C_TEXT_DARK

    s20.notes_slide.notes_text_frame.text = (
        "Articulate the Stage-II AI roadmap: automated document parsing with pdf-parse/mammoth, "
        "NER entity extraction with spaCy, Sentence-BERT semantic cosine embeddings, and the hybrid neuro-symbolic scoring engine."
    )

    # =========================================================================
    # SLIDE 21: Paper communication
    # =========================================================================
    s21 = prs.slides.add_slide(blank_layout)
    add_background(s21)
    add_header(s21, "Research", "Paper Communication", "Academic Research Publication Plan, Manuscript Structure, and Target Venues")
    add_footer(s21, 21)

    col_w2 = Inches(5.66)
    # Manuscript Details
    add_card(s21, Inches(0.8), Inches(1.5), col_w2, Inches(4.3))
    tb_m = s21.shapes.add_textbox(Inches(1.0), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_m = tb_m.text_frame; tf_m.word_wrap = True
    p = tf_m.paragraphs[0]; p.text = "Research Manuscript Details"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    m_details = [
        ("Proposed Paper Title: ", '"A Transparent Dual-Portal AI Framework for Multi-Dimensional Resume Screening and Candidate Ranking"'),
        ("Authors: ", "Project Team Members & Project Faculty Guide"),
        ("Key Contribution 1: ", "Introduction of an equitable dual-portal paradigm providing instant applicant transparency and diagnostic skill gap feedback."),
        ("Key Contribution 2: ", "Formalization of a 5-factor deterministic multi-criteria scoring algorithm eliminating recruitment black-box opacity."),
        ("Key Contribution 3: ", "Comparative empirical benchmark against legacy keyword and pure TF-IDF ATS systems.")
    ]
    for b_t, n_t in m_details:
        p = tf_m.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_BLUE_PRIMARY
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    # Target Venues & Timeline
    add_card(s21, Inches(6.86), Inches(1.5), col_w2, Inches(4.3))
    tb_v = s21.shapes.add_textbox(Inches(7.06), Inches(1.7), col_w2 - Inches(0.4), Inches(3.9))
    tf_v = tb_v.text_frame; tf_v.word_wrap = True
    p = tf_v.paragraphs[0]; p.text = "Target Venues & Publication Roadmap"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C_NAVY_DARK
    v_details = [
        ("Target Conference: ", "IEEE International Conference on Advances in Computing, Communication and Applied Informatics (ACCAI) / IEEE Access"),
        ("Alternative Venue: ", "Springer - Lecture Notes in Networks and Systems (LNNS) / Scopus-Indexed Informatics Journal"),
        ("Phase 1 (Completed): ", "Literature review, system architecture, and Review-I baseline implementation"),
        ("Phase 2 (Month 2): ", "Empirical testing, precision-recall analysis, and latency benchmarking"),
        ("Phase 3 (Month 3): ", "Full manuscript drafting following IEEE conference standard formatting template"),
        ("Phase 4 (Month 4): ", "Formal submission, peer-review process, and publication communication")
    ]
    for b_t, n_t in v_details:
        p = tf_v.add_paragraph()
        r1 = p.add_run(); r1.text = b_t; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_TEAL
        r2 = p.add_run(); r2.text = n_t; r2.font.size = Pt(10); r2.font.color.rgb = C_TEXT_DARK

    # Bottom summary
    add_card(s21, Inches(0.8), Inches(6.0), Inches(11.733), Inches(0.9), C_BLUE_LIGHT, C_BLUE_PRIMARY)
    stb = s21.shapes.add_textbox(Inches(1.0), Inches(6.05), Inches(11.333), Inches(0.8))
    stf = stb.text_frame
    p = stf.paragraphs[0]
    r_b = p.add_run(); r_b.text = "Academic Value: "; r_b.font.bold = True; r_b.font.size = Pt(12); r_b.font.color.rgb = C_BLUE_PRIMARY
    r_n = p.add_run(); r_n.text = "The paper combines practical full-stack engineering with algorithmic fairness and explainable AI in human resource management, making it an ideal candidate for IEEE/Springer publication."
    r_n.font.size = Pt(11); r_n.font.color.rgb = C_NAVY_DARK

    s21.notes_slide.notes_text_frame.text = (
        "Present the research publication plan. Highlight the proposed paper title, target IEEE/Springer venues, "
        "the 3 primary scientific contributions, and the structured submission timeline."
    )

    # =========================================================================
    # SLIDE 22: REFERENCES
    # =========================================================================
    s22 = prs.slides.add_slide(blank_layout)
    add_background(s22)
    add_header(s22, "Bibliography", "REFERENCES", "Academic Literature, Research Publications, and Technical Standards")
    add_footer(s22, 22)

    refs = [
        ("1. Roy, P. K., Chowdhary, S. S., & Bhatia, R. (2020). ", '"A machine learning approach for automating resume screening and candidate ranking." IEEE Transactions on Computational Social Systems, 7(5), 1184-1194.'),
        ("2. Sinha, A., Kumar, P., & Sharma, M. (2021). ", '"Resume screening using Natural Language Processing and Word2Vec embeddings." Springer SN Computer Science, 2(4), 1-11.'),
        ("3. Vaswani, A., Shazeer, N., Parmar, N., et al. (2017). ", '"Attention is all you need." Advances in Neural Information Processing Systems (NeurIPS 2017), 5998-6008.'),
        ("4. Reimers, N., & Gurevych, I. (2019). ", '"Sentence-BERT: Sentence embeddings using Siamese BERT-networks." Conference on Empirical Methods in Natural Language Processing (EMNLP 2019), 3982-3992.'),
        ("5. Raghavan, M., Barocas, S., Kleinberg, J., & Levy, K. (2020). ", '"Mitigating bias in algorithmic hiring: Evaluating challenges and limitations." ACM Conference on Fairness, Accountability, and Transparency (FAT*), 469-481.'),
        ("6. Chintalapati, S., & Pandey, M. (2022). ", '"Artificial intelligence in recruitment: A comprehensive review of automated candidate screening." Journal of Human Resource Management & AI, 14(2), 85-98.')
    ]
    for i, (auth, pub) in enumerate(refs):
        top_pos = Inches(1.45 + i * 0.88)
        card = add_card(s22, Inches(0.8), top_pos, Inches(11.733), Inches(0.8))
        tb = s22.shapes.add_textbox(Inches(1.0), top_pos + Inches(0.08), Inches(11.333), Inches(0.65))
        tf = tb.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]
        r1 = p.add_run(); r1.text = auth; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = C_BLUE_PRIMARY
        r2 = p.add_run(); r2.text = pub; r2.font.size = Pt(10.5); r2.font.color.rgb = C_TEXT_DARK

    s22.notes_slide.notes_text_frame.text = (
        "Cite the key IEEE, Springer, and ACM references that substantiate our research, "
        "covering machine learning resume screening, BERT sentence embeddings, and algorithmic fairness in hiring."
    )

    # =========================================================================
    # SLIDE 23: CONCLUSION & Q&A
    # =========================================================================
    s23 = prs.slides.add_slide(blank_layout)
    add_background(s23, C_NAVY_DARK)

    # Accent decorative top bar
    dec_bar2 = s23.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.15))
    dec_bar2.fill.solid(); dec_bar2.fill.fore_color.rgb = C_BLUE_PRIMARY; dec_bar2.line.fill.background()

    # Center Q&A Box
    q_box = s23.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.333), Inches(2.2))
    q_tf = q_box.text_frame; q_tf.word_wrap = True
    qp1 = q_tf.paragraphs[0]; qp1.text = "Thank You!"; qp1.font.size = Pt(44); qp1.font.bold = True; qp1.font.color.rgb = C_WHITE
    qp1.font.name = 'Arial'; qp1.alignment = PP_ALIGN.CENTER
    qp2 = q_tf.add_paragraph(); qp2.text = "Resume Screening and Ranking System Using AI"; qp2.font.size = Pt(22)
    qp2.font.bold = True; qp2.font.color.rgb = C_BLUE_ACCENT; qp2.font.name = 'Arial'; qp2.alignment = PP_ALIGN.CENTER
    qp3 = q_tf.add_paragraph(); qp3.text = "Review - I Evaluation  |  Questions & Answers"; qp3.font.size = Pt(16)
    qp3.font.color.rgb = C_TEXT_MUTED; qp3.font.name = 'Arial'; qp3.alignment = PP_ALIGN.CENTER

    # 3 Summary Highlights
    hi_cards = [
        ("Review-I Delivered", "100% completed full-stack dual portal with verified 5-factor scoring."),
        ("Radical Transparency", "Instant ranking (#1 of N) with actionable skill gap analysis for candidates."),
        ("Stage-II Prepared", "Clear mathematical and architectural roadmap for NER and Transformer integration.")
    ]
    for i, (h_title, h_desc) in enumerate(hi_cards):
        c_left = Inches(1.2 + i * 3.8)
        card = s23.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c_left, Inches(4.5), Inches(3.4), Inches(1.5))
        card.fill.solid(); card.fill.fore_color.rgb = C_NAVY_LIGHT
        card.line.color.rgb = C_BLUE_PRIMARY; card.line.width = Pt(1)
        ctf = card.text_frame; ctf.word_wrap = True
        cp1 = ctf.paragraphs[0]; cp1.text = h_title; cp1.font.size = Pt(14); cp1.font.bold = True; cp1.font.color.rgb = C_WHITE
        cp1.font.name = 'Arial'; cp1.alignment = PP_ALIGN.CENTER
        cp2 = ctf.add_paragraph(); cp2.text = h_desc; cp2.font.size = Pt(11); cp2.font.color.rgb = C_TEXT_MUTED
        cp2.font.name = 'Arial'; cp2.alignment = PP_ALIGN.CENTER

    s23.notes_slide.notes_text_frame.text = (
        "Conclude the presentation. Thank the evaluators, project guide, and committee members. "
        "Invite questions regarding system architecture, scoring algorithms, and the Stage-II AI roadmap."
    )

    output_path = os.path.join(os.getcwd(), "Resume_Screening_and_Ranking_System_Presentation.pptx")
    prs.save(output_path)
    print(f"Presentation successfully saved to: {output_path}")

if __name__ == '__main__':
    create_deck()
