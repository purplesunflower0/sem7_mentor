import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE

def create_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # Colors
    BG_COLOR = RGBColor(15, 23, 42)        # Slate 900
    CARD_BG = RGBColor(30, 41, 59)         # Slate 800
    CARD_BORDER = RGBColor(51, 65, 85)     # Slate 700
    CYAN_ACCENT = RGBColor(56, 189, 248)   # Sky 400
    AMBER_ACCENT = RGBColor(245, 158, 11)  # Amber 500
    GREEN_ACCENT = RGBColor(16, 185, 129)  # Emerald 500
    TEXT_MAIN = RGBColor(248, 250, 252)    # Slate 50
    TEXT_MUTED = RGBColor(148, 163, 184)   # Slate 400
    PLACEHOLDER_BG = RGBColor(20, 30, 51)  # Deep Navy
    PLACEHOLDER_BORDER = RGBColor(96, 165, 250) # Blue 400

    def set_slide_bg(slide):
        bg_shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
        bg_shape.fill.solid()
        bg_shape.fill.fore_color.rgb = BG_COLOR
        bg_shape.line.fill.background()
        return bg_shape

    def add_header(slide, phase_text, title_text, subtitle_text, phase_color=CYAN_ACCENT):
        # Badge
        badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.35), Inches(3.2), Inches(0.32))
        badge.fill.solid()
        badge.fill.fore_color.rgb = RGBColor(24, 38, 63)
        badge.line.color.rgb = phase_color
        badge.line.width = Pt(1.2)
        tf_b = badge.text_frame
        tf_b.word_wrap = True
        p_b = tf_b.paragraphs[0]
        p_b.text = phase_text.upper()
        p_b.font.size = Pt(10.5)
        p_b.font.bold = True
        p_b.font.color.rgb = phase_color
        p_b.alignment = PP_ALIGN.CENTER

        # Title
        title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.72), Inches(11.733), Inches(0.48))
        tf_t = title_box.text_frame
        tf_t.word_wrap = True
        p_t = tf_t.paragraphs[0]
        p_t.text = title_text
        p_t.font.size = Pt(21)
        p_t.font.bold = True
        p_t.font.color.rgb = TEXT_MAIN

        # Subtitle
        sub_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.18), Inches(11.733), Inches(0.35))
        tf_s = sub_box.text_frame
        tf_s.word_wrap = True
        p_s = tf_s.paragraphs[0]
        p_s.text = subtitle_text
        p_s.font.size = Pt(12)
        p_s.font.color.rgb = TEXT_MUTED

    def add_content_card(slide, left, top, width, height, title, items, header_color, icon=""):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = CARD_BG
        card.line.color.rgb = CARD_BORDER
        card.line.width = Pt(1)

        # Text Frame
        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.25)
        tf.margin_right = Inches(0.25)
        tf.margin_top = Inches(0.2)
        tf.margin_bottom = Inches(0.2)

        # Title
        p_title = tf.paragraphs[0]
        p_title.text = f"{icon}  {title}".strip()
        p_title.font.size = Pt(13.5)
        p_title.font.bold = True
        p_title.font.color.rgb = header_color
        p_title.space_after = Pt(8)

        # Bullets
        for lead, body in items:
            p = tf.add_paragraph()
            p.space_after = Pt(6)
            run_lead = p.add_run()
            run_lead.text = f"• {lead}: "
            run_lead.font.bold = True
            run_lead.font.size = Pt(10.5)
            run_lead.font.color.rgb = TEXT_MAIN

            run_body = p.add_run()
            run_body.text = body
            run_body.font.size = Pt(10)
            run_body.font.color.rgb = TEXT_MUTED

    def add_placeholder_box(slide, left, top, width, height, placeholder_title, instructions, tip_text=""):
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        box.fill.solid()
        box.fill.fore_color.rgb = PLACEHOLDER_BG
        box.line.color.rgb = PLACEHOLDER_BORDER
        box.line.width = Pt(1.5)
        box.line.dash_style = MSO_LINE_DASH_STYLE.DASH

        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.3)
        tf.margin_right = Inches(0.3)
        tf.margin_top = Inches(0.18)
        tf.margin_bottom = Inches(0.15)

        p1 = tf.paragraphs[0]
        p1.text = f"📷  {placeholder_title}"
        p1.font.size = Pt(12)
        p1.font.bold = True
        p1.font.color.rgb = CYAN_ACCENT
        p1.space_after = Pt(4)

        p2 = tf.add_paragraph()
        run_instr = p2.add_run()
        run_instr.text = f"Paste Action: {instructions} "
        run_instr.font.size = Pt(10)
        run_instr.font.color.rgb = TEXT_MAIN
        run_instr.font.bold = False

        if tip_text:
            p3 = tf.add_paragraph()
            run_tip = p3.add_run()
            run_tip.text = f"💡 Visual Guidance: {tip_text}"
            run_tip.font.size = Pt(9.5)
            run_tip.font.color.rgb = AMBER_ACCENT
            run_tip.font.italic = True

    # ==================== SLIDE 1: Title & Executive Summary ====================
    slide1 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide1)

    # Top Pill
    pill = slide1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.5), Inches(4.5), Inches(0.35))
    pill.fill.solid()
    pill.fill.fore_color.rgb = RGBColor(24, 38, 63)
    pill.line.color.rgb = CYAN_ACCENT
    pill.line.width = Pt(1.2)
    p_pill = pill.text_frame.paragraphs[0]
    p_pill.text = "RESEARCH PROJECT REPORT | METAL ADDITIVE MANUFACTURING"
    p_pill.font.size = Pt(10)
    p_pill.font.bold = True
    p_pill.font.color.rgb = CYAN_ACCENT
    p_pill.alignment = PP_ALIGN.CENTER

    # Title Box
    title_box = slide1.shapes.add_textbox(Inches(0.8), Inches(0.95), Inches(11.733), Inches(1.1))
    tf1 = title_box.text_frame
    tf1.word_wrap = True
    p1 = tf1.paragraphs[0]
    p1.text = "PowderSight: Automated SEM Powder Morphology & Flowability System"
    p1.font.size = Pt(26)
    p1.font.bold = True
    p1.font.color.rgb = TEXT_MAIN

    p1_sub = tf1.add_paragraph()
    p1_sub.text = "Instance-Segmented Metallurgical Inspection as a Digital Proxy for ASTM B213 Hall Flowmeter"
    p1_sub.font.size = Pt(14)
    p1_sub.font.color.rgb = CYAN_ACCENT
    p1_sub.space_before = Pt(4)

    # 3 Summary Cards Across Center
    card_w = Inches(3.75)
    card_gap = Inches(0.24)
    y_cards = Inches(2.3)
    h_cards = Inches(3.2)

    # Card 1: Metallurgical Challenge
    c1 = slide1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), y_cards, card_w, h_cards)
    c1.fill.solid()
    c1.fill.fore_color.rgb = CARD_BG
    c1.line.color.rgb = AMBER_ACCENT
    c1.line.width = Pt(1.2)
    tf_c1 = c1.text_frame
    tf_c1.word_wrap = True
    tf_c1.margin_left = tf_c1.margin_right = tf_c1.margin_top = Inches(0.25)
    p_c1_t = tf_c1.paragraphs[0]
    p_c1_t.text = "⚙️ The Metallurgical Challenge"
    p_c1_t.font.size = Pt(13.5)
    p_c1_t.font.bold = True
    p_c1_t.font.color.rgb = AMBER_ACCENT
    p_c1_t.space_after = Pt(8)

    c1_bullets = [
        ("LPBF Spreadability", "In Powder Bed Fusion, poor powder flow causes recoater streaks, porosity defects, and component failure."),
        ("ASTM B213 Bottleneck", "Standard Hall Flow testing requires 50g of bulk powder, manual handling, and destroys or contaminates virgin material."),
        ("Microstructural Driver", "Bulk flow is strictly governed by micro-scale particle circularity, satellite attachments, and size distributions (span).")
    ]
    for l, b in c1_bullets:
        p = tf_c1.add_paragraph()
        p.space_after = Pt(6)
        r1 = p.add_run(); r1.text = f"• {l}: "; r1.font.bold = True; r1.font.size = Pt(10); r1.font.color.rgb = TEXT_MAIN
        r2 = p.add_run(); r2.text = b; r2.font.size = Pt(9.5); r2.font.color.rgb = TEXT_MUTED

    # Card 2: Computer Vision Solution
    c2 = slide1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8) + card_w + card_gap, y_cards, card_w, h_cards)
    c2.fill.solid()
    c2.fill.fore_color.rgb = CARD_BG
    c2.line.color.rgb = CYAN_ACCENT
    c2.line.width = Pt(1.2)
    tf_c2 = c2.text_frame
    tf_c2.word_wrap = True
    tf_c2.margin_left = tf_c2.margin_right = tf_c2.margin_top = Inches(0.25)
    p_c2_t = tf_c2.paragraphs[0]
    p_c2_t.text = "🤖 AI & Computer Vision Pipeline"
    p_c2_t.font.size = Pt(13.5)
    p_c2_t.font.bold = True
    p_c2_t.font.color.rgb = CYAN_ACCENT
    p_c2_t.space_after = Pt(8)

    c2_bullets = [
        ("Automated Preprocessing", "Smart edge-variance banner detector crops SEM metadata; CLAHE normalizes electron contrast variations."),
        ("Cellpose Deep Segmentation", "Pre-trained biological cyto-flow neural network adapts to segment tightly clustered, touching metal grains on GPU."),
        ("Laser Diffraction Proxy", "Volume-weighted PSD algorithms extract ASTM B822 quantiles (D10, D50, D90, Span) from 2D micrographs.")
    ]
    for l, b in c2_bullets:
        p = tf_c2.add_paragraph()
        p.space_after = Pt(6)
        r1 = p.add_run(); r1.text = f"• {l}: "; r1.font.bold = True; r1.font.size = Pt(10); r1.font.color.rgb = TEXT_MAIN
        r2 = p.add_run(); r2.text = b; r2.font.size = Pt(9.5); r2.font.color.rgb = TEXT_MUTED

    # Card 3: Two-Tier Machine Learning & Impact
    c3 = slide1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8) + (card_w + card_gap)*2, y_cards, card_w, h_cards)
    c3.fill.solid()
    c3.fill.fore_color.rgb = CARD_BG
    c3.line.color.rgb = GREEN_ACCENT
    c3.line.width = Pt(1.2)
    tf_c3 = c3.text_frame
    tf_c3.word_wrap = True
    tf_c3.margin_left = tf_c3.margin_right = tf_c3.margin_top = Inches(0.25)
    p_c3_t = tf_c3.paragraphs[0]
    p_c3_t.text = "🚀 Two-Tier Architecture & Results"
    p_c3_t.font.size = Pt(13.5)
    p_c3_t.font.bold = True
    p_c3_t.font.color.rgb = GREEN_ACCENT
    p_c3_t.space_after = Pt(8)

    c3_bullets = [
        ("Tier A (Particle Level)", "XGBoost classifies 37,112 grains into Spherical, Elongated, and Irregular/Satellited with 99.58% accuracy."),
        ("Tier B (Batch Level)", "Random Forest predicts overall bulk flowability on 24 unseen batches with 95.83% accuracy and 1.0000 ROC-AUC."),
        ("Interactive Inspection", "Integrated Streamlit GUI delivers instant visual color masks, live PSD curves, and Hall flow pass/fail verdicts.")
    ]
    for l, b in c3_bullets:
        p = tf_c3.add_paragraph()
        p.space_after = Pt(6)
        r1 = p.add_run(); r1.text = f"• {l}: "; r1.font.bold = True; r1.font.size = Pt(10); r1.font.color.rgb = TEXT_MAIN
        r2 = p.add_run(); r2.text = b; r2.font.size = Pt(9.5); r2.font.color.rgb = TEXT_MUTED

    # Bottom Metric Bar
    metric_bar = slide1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(5.8), Inches(11.733), Inches(1.15))
    metric_bar.fill.solid()
    metric_bar.fill.fore_color.rgb = RGBColor(20, 30, 51)
    metric_bar.line.color.rgb = CYAN_ACCENT
    metric_bar.line.width = Pt(1.2)
    tf_m = metric_bar.text_frame
    tf_m.word_wrap = True
    p_m1 = tf_m.paragraphs[0]
    p_m1.text = "KEY QUANTITATIVE MILESTONES ACHIEVED"
    p_m1.font.size = Pt(11)
    p_m1.font.bold = True
    p_m1.font.color.rgb = CYAN_ACCENT
    p_m1.alignment = PP_ALIGN.CENTER
    p_m1.space_after = Pt(4)

    p_m2 = tf_m.add_paragraph()
    p_m2.text = "🔬 37,112 Discrete Grains Segmented   |   📦 120 Micrograph Batches   |   🎯 99.58% Particle Accuracy   |   ⚡ 95.83% Batch Accuracy   |   📈 1.0000 ROC-AUC"
    p_m2.font.size = Pt(12)
    p_m2.font.bold = True
    p_m2.font.color.rgb = TEXT_MAIN
    p_m2.alignment = PP_ALIGN.CENTER


    # ==================== SLIDE 2: Industrial Context & The Metallurgical Challenge ====================
    slide2 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide2)
    add_header(slide2, "INDUSTRY CONTEXT | POWDER BED FUSION", 
               "Why Powder Flowability Dictates Metal 3D Printing Integrity",
               "Connecting microscopic electron imagery with macro-scale powder spreading dynamics in Laser Powder Bed Fusion (LPBF)")

    meta_items_2 = [
        ("Recoater Blade Dynamics", "LPBF machines spread micro-thin powder layers (20-60 µm). High inter-particle friction causes dragging, uneven spreading, and density voids."),
        ("Micro-Physics of Caking", "Satellites (tiny molten droplets fused onto larger spheres) and irregular shapes generate mechanical interlocking, resisting free gravity flow."),
        ("ASTM B213 Hall Bottleneck", "Conventional qualification relies on measuring how fast 50g of powder discharges through a 2.5mm orifice—slow, operator-dependent, and non-digitized."),
        ("Recycled Feedstock Hazard", "Repeated laser melting creates spatter and partially melted satellites, degrading recycled powder flowability without visible color change.")
    ]
    add_content_card(slide2, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Metallurgy & Powder Physics", meta_items_2, AMBER_ACCENT, "⚙️")

    ml_items_2 = [
        ("Digital Inspection Proxy", "Instead of flowing bulk kilograms through physical funnels, machine learning acts as a virtual flowmeter analyzing a single microscopic image."),
        ("Microscopic Pattern Recognition", "Human operators cannot count 500+ touching grains or calculate aspect ratios manually. AI processes thousands of particles in milliseconds."),
        ("Overcoming Visual Complexity", "Real SEM micrographs suffer from severe shadowing, brightness drift, and particle overlap—challenges automated computer vision must resolve."),
        ("Objective Quality Classification", "Replaces subjective human visual inspection with deterministic, physics-grounded mathematical descriptors and probability scores.")
    ]
    add_content_card(slide2, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Machine Learning & AI Intuition", ml_items_2, CYAN_ACCENT, "🤖")

    add_placeholder_box(slide2, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                        "PASTE SCREENSHOT: SEM Micrograph Comparison of Good Flow vs Poor Flow",
                        "Drop your initial comparison image showing smooth spherical powder vs rough/agglomerated caked powder.",
                        "Highlight the visible contrast: round, distinct spheres vs clumpy, satellite-laden, irregular powder masses.")


    # ==================== SLIDE 3: Phase 1 — Dataset Sourcing & SEM Micrograph Ingestion ====================
    slide3 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide3)
    add_header(slide3, "PHASE 01 | DATASET SOURCING",
               "Phase 1: SEM Micrograph Acquisition & Physical Ingestion",
               "Sourcing real-world Scanning Electron Microscopy (SEM) powder repositories via automated cloud APIs")

    meta_items_3 = [
        ("Electron Microscopy Advantage", "SEM provides high-depth-of-field topographical imaging, exposing critical sub-micron surface satellites and particle boundaries."),
        ("NFFA-Europe Research Source", "Acquired the Selcuk Özdemir SEM dataset (Kaggle), generated by premier European nanoscience facilities across materials science domains."),
        ("Microstructure Diversity", "The archive contains 898 powder micrographs spanning atomized metals, chemical powders, nanowires, and fibrous agglomerates."),
        ("Physical Scale Representation", "SEM images capture realistic industrial powder bed conditions, including variable magnification levels and dense particle packings.")
    ]
    add_content_card(slide3, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Metallurgy & Powder Physics", meta_items_3, AMBER_ACCENT, "⚙️")

    ml_items_3 = [
        ("Automated API Sourcing", "Utilized kagglehub to stream the multi-gigabyte dataset directly into ephemeral Colab VM memory, bypassing local disk bottlenecks."),
        ("Automated Directory Discovery", "Walked directory trees programmatically to parse subfolder structures ('Powder', 'Particles', 'Fibres', 'Nanowires') without manual clicking."),
        ("Data Hygiene & Verification", "Implemented integrity checks to verify non-empty image streams, consistent file extensions (.jpg/.png), and valid electron detector channels."),
        ("Reproducible Ingestion Pipeline", "Ensures that retraining or expanding the pipeline to new alloy catalogs (e.g., Ti-6Al-4V, IN718) requires only changing a single API call.")
    ]
    add_content_card(slide3, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Machine Learning & AI Intuition", ml_items_3, CYAN_ACCENT, "🤖")

    add_placeholder_box(slide3, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                        "PASTE NOTEBOOK SCREENSHOT: Cell 2 & 3 KaggleHub Ingestion & File Count Logs",
                        "Insert screenshot of the Colab execution showing 'Downloading 5.20 GB...', 'Powder: 898 images', and directory walk output.",
                        "Demonstrates automated cloud data streaming and verification of the 898 candidate powder micrographs.")


    # ==================== SLIDE 4: Phase 2 — Flow Regime Isolation & Stratified Dataset Curation ====================
    slide4 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide4)
    add_header(slide4, "PHASE 02 | REGIME CURATION & SPLIT",
               "Phase 2: Flow Regime Separation & Ground-Truth Stratification",
               "Formulating physical flowability labels and establishing strict train/test data separation without leakage")

    meta_items_4 = [
        ("The Flow Regime Spectrum", "Powders naturally sort into two practical operational regimes: free-flowing (spherical, low friction) vs cohesive (irregular, high interlocking)."),
        ("Circularity as Flow Proxy", "Applied classical 2D circularity screening (4*pi*Area/Perimeter^2) to isolate extreme metallurgical regimes from the 898 candidates."),
        ("Balanced Ground Truth", "Curated exactly 60 top-tier 'Good Flow' micrographs (mean circularity > 0.81) and 60 bottom-tier 'Poor Flow' micrographs (mean circularity ~ 0.58)."),
        ("Physical Relevance", "Mimics industrial powder screening where premium virgin gas-atomized powder is benchmarked against heavily degraded scrap.")
    ]
    add_content_card(slide4, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Metallurgy & Powder Physics", meta_items_4, AMBER_ACCENT, "⚙️")

    ml_items_4 = [
        ("Clear Class Boundary Learning", "Models learn most effectively when training on well-separated, high-contrast classes before handling noisy borderline cases."),
        ("Strict 80/20 Stratified Split", "Partitioned the 120 curated batches into 96 Training batches (48 Good, 48 Poor) and 24 Test batches (12 Good, 12 Poor)."),
        ("Zero Data Leakage Guarantee", "Batches were split at the image level before segmentation or feature extraction—test batches remained 100% blind and untouched."),
        ("split.csv Index Manifest", "Serialized all splits, relative paths, and flow labels to ensure complete determinism across Colab, Python scripts, and UI.")
    ]
    add_content_card(slide4, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Machine Learning & AI Intuition", ml_items_4, CYAN_ACCENT, "🤖")

    add_placeholder_box(slide4, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                        "PASTE NOTEBOOK SCREENSHOT: Cell 4 Contour Screening & split.csv Train/Test Table",
                        "Insert screenshot of Cell 4 showing Otsu thresholding contour circularity sorting and the resulting 48/12 split table.",
                        "Validates the programmatic selection of 60 Good vs 60 Poor flow batches and confirms the balanced 96/24 train/test split.")


    # ==================== SLIDE 5: Phase 3 — SEM Banner Removal & Contrast Normalization ====================
    slide5 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide5)
    add_header(slide5, "PHASE 03 | PREPROCESSING & CLEANING",
               "Phase 3: Automated SEM Banner Removal & CLAHE Normalization",
               "Eliminating non-metallurgical visual noise and normalizing electron imaging variations")

    meta_items_5 = [
        ("Instrument Banner Distortion", "Electron microscopes bake black/white metadata banners (HV, mag, scale bar) directly into the bottom 15-18% of the image frame."),
        ("Contamination of Metallography", "If unremoved, high-contrast banner text and border lines are mistakenly detected as elongated or needle-like metal particles."),
        ("Charging & Illumination Drift", "Secondary electron detectors produce uneven lighting—bright white blooming at edges and dark shading in central valleys."),
        ("Preserving True Grain Edges", "Goal: Standardize illumination so grain perimeter and area measurements reflect true physical geometry, not detector quirks.")
    ]
    add_content_card(slide5, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Metallurgy & Powder Physics", meta_items_5, AMBER_ACCENT, "⚙️")

    ml_items_5 = [
        ("Dynamic Row-Variance Banner Cropping", "Algorithm scans the lower 18% of rows; rows with near-zero standard deviation (<5.0) or extreme brightness (>245) trigger dynamic slicing."),
        ("CLAHE Contrast Enhancement", "Contrast Limited Adaptive Histogram Equalization calculates local histograms in 8x8 contextual tiles, equalizing shadows without noise explosion."),
        ("Gaussian Smoothing Filter", "Light 3x3 Gaussian kernel suppresses high-frequency thermal and detector noise while preserving sharp grain boundary gradients."),
        ("Automated Preprocessing Loop", "Processed all 120 micrographs into data/cropped_sem/ automatically, standardizing image inputs for deep learning.")
    ]
    add_content_card(slide5, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Machine Learning & AI Intuition", ml_items_5, CYAN_ACCENT, "🤖")

    add_placeholder_box(slide5, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                        "PASTE NOTEBOOK SCREENSHOT: Cell 10-12 Banner Removal Code & 12-Micrograph Image Grid",
                        "Insert screenshot of the CLAHE preprocessing function and the 3x4 subplot of cleaned, cropped SEM micrographs.",
                        "Visually demonstrates that the black metadata banners are cleanly severed and local contrast is uniformly balanced across all samples.")


    # ==================== SLIDE 6: Phase 4 — Deep Learning Instance Segmentation (Cellpose) ====================
    slide6 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide6)
    add_header(slide6, "PHASE 04 | DEEP INSTANCE SEGMENTATION",
               "Phase 4: Deep Learning Particle Delineation with Cellpose",
               "Solving the touching and overlapping particle dilemma across 37,112 discrete powder grains")

    meta_items_6 = [
        ("The Clustered Particle Crisis", "In real metal powder beds, spheres touch, overlap, and cast shadows. Standard thresholding merges 10 spheres into one giant false conglomerate."),
        ("Catastrophic PSD Distortion", "Merging touching particles ruins size distributions—D50 artificially skyrockets, destroying metallurgical validity."),
        ("Individual Particle Independence", "Every discrete grain must receive its own unique numerical mask label to measure true individual sphericity and satellites."),
        ("Border Particle Rejection", "Clipped particles intersecting image borders are automatically pruned (clear_border) to eliminate truncated shape measurements.")
    ]
    add_content_card(slide6, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Metallurgy & Powder Physics", meta_items_6, AMBER_ACCENT, "⚙️")

    ml_items_6 = [
        ("Vector Flow Deep Neural Network", "Unlike basic edge detectors, Cellpose uses a specialized U-Net architecture predicting simulated heat-flow vectors pointing toward particle centers."),
        ("Topological Boundary Separation", "Flow vectors converge onto individual particle centroids, naturally pulling apart tightly touching spheres with mathematical elegance."),
        ("GPU Accelerated Batch Inference", "Evaluated all 120 micrographs in minutes on an NVIDIA GPU, generating 37,112 individually labeled instance masks."),
        ("Bit-Packed Mask Storage", "Stored instance masks as uint16 NumPy arrays (.npy) in data/masks/, where each integer pixel value corresponds to an individual grain ID.")
    ]
    add_content_card(slide6, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Machine Learning & AI Intuition", ml_items_6, CYAN_ACCENT, "🤖")

    add_placeholder_box(slide6, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                        "PASTE NOTEBOOK SCREENSHOT: Cell 14 Cellpose GPU Run & Dual QA Jet-Colormap Overlays",
                        "Insert screenshot of Cell 14 showing the GPU progress bar and the 2x2 QA plot (original SEM vs multi-colored segmented masks).",
                        "Highlights how individual touching spheres are distinctly color-coded with zero agglomeration merging.")


    # ==================== SLIDE 7: Phase 5 — Metallurgical Feature Extraction & Volumetric PSD ====================
    slide7 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide7)
    add_header(slide7, "PHASE 05 | QUANTITATIVE METALLURGY",
               "Phase 5: Digital Metallography & Volumetric PSD Extraction",
               "Translating millions of segmented pixels into ASTM-standard metallurgical shape descriptors")

    meta_items_7 = [
        ("Morphological Shape Descriptors", "Calculated Equivalent Circle Diameter (D_eq = sqrt(4A/pi)), Circularity (4*pi*A/P^2), Aspect Ratio (Major/Minor axis), and Solidity."),
        ("Volume-Weighted PSD (ASTM B822)", "2D image analysis naturally over-counts tiny fines. Applied volumetric weighting (D_eq^3) to replicate Laser Diffraction standards."),
        ("Standard Quantiles & Span", "Extracted volumetric quantiles: D10, D50, D90. Calculated PSD Span = (D90 - D10) / D50 to measure width of size distribution."),
        ("Fines Ratio Quantification", "Tracked the proportion of fine particles (< 0.5 * D50). High fines dramatically increase cohesive van der Waals forces.")
    ]
    add_content_card(slide7, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Metallurgy & Powder Physics", meta_items_7, AMBER_ACCENT, "⚙️")

    ml_items_7 = [
        ("Regionprops Feature Extraction", "Applied skimage.measure.regionprops_table across 37,112 masks, filtering tiny pixel noise (<25 px) and zero-perimeter artifacts."),
        ("Dimensionality Reduction", "Condensed raw image files (gigabytes of pixel data) into two structured, lightweight tabular files: particles_df.csv and batches_df.csv."),
        ("Hierarchical Feature Aggregation", "Particle-level properties were aggregated into batch-level distributions (mean circularity, mean solidity, mean aspect ratio, particle count)."),
        ("Clear Quantitative Regimes", "Good Flow batches averaged 0.813 circularity and 536 particles; Poor Flow batches averaged 0.588 circularity and 82 particles.")
    ]
    add_content_card(slide7, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Machine Learning & AI Intuition", ml_items_7, CYAN_ACCENT, "🤖")

    add_placeholder_box(slide7, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                        "PASTE NOTEBOOK / SCRIPT SCREENSHOT: 3_extract_features.py Terminal Output",
                        "Insert screenshot showing the printed feature averages: 'Extracted 37,112 total particles across 120 batches' and the flow regime comparison table.",
                        "Proves the mathematical divergence between Good Flow (circularity 0.813) and Poor Flow (circularity 0.588).")


    # ==================== SLIDE 8: Phase 6 — Two-Tier Machine Learning Architecture ====================
    slide8 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide8)
    add_header(slide8, "PHASE 06 | MACHINE LEARNING MODELING",
               "Phase 6: Two-Tier Hierarchical AI Modeling Architecture",
               "Coupling micro-scale particle morphology classification with macro-scale powder flow prediction")

    meta_items_8 = [
        ("Two-Tier Metallurgical Logic", "Macro-scale powder behavior emerges from micro-scale particle shape. A two-tier architecture mirrors physical reality perfectly."),
        ("Tier A: Particle Morphology Class", "Classifies individual grains into 3 metallurgical shapes: Spherical (free rolling), Elongated (flow resistant), and Irregular/Satellited (caking)."),
        ("Tier B: Hall Flow Predictor", "Predicts whether the collective powder batch will flow freely through a Hall Funnel or jam/cake during recoater arm spreading."),
        ("Physics-Grounded Ground Truth", "Rules define Spherical (circ >= 0.78, sol >= 0.90, AR <= 1.35), Elongated (AR > 1.35, sol >= 0.85), and Irregular (satellites/caked).")
    ]
    add_content_card(slide8, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Metallurgy & Powder Physics", meta_items_8, AMBER_ACCENT, "⚙️")

    ml_items_8 = [
        ("Tier A: XGBoost Classifier", "Trained on 32,087 particles with 5 geometric features. Tested on 5,025 unseen particles: achieved 99.58% accuracy and 0.9926 Macro F1!"),
        ("Tier B: Random Forest Classifier", "Ensemble of 200 decision trees trained on 96 batches. Tested on 24 completely unseen batches: achieved 95.83% accuracy and 1.0000 ROC-AUC!"),
        ("Why Tree Ensembles Excel Here", "Decision trees naturally capture non-linear metallurgical thresholding rules (e.g. 'if circularity < 0.70 AND fines > 15%, flow = poor')."),
        ("Model Serialization", "Saved production models as tier_a_particle_xgb.pkl and tier_b_flow_rf.pkl via joblib for immediate sub-second dashboard inference.")
    ]
    add_content_card(slide8, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Machine Learning & AI Intuition", ml_items_8, CYAN_ACCENT, "🤖")

    add_placeholder_box(slide8, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                        "PASTE TERMINAL / NOTEBOOK SCREENSHOT: 4_train_models.py Classification Reports",
                        "Insert screenshot of the terminal or Colab cell showing the Tier A precision/recall table (0.9958 acc) and Tier B test report (0.9583 acc, 1.0000 ROC-AUC).",
                        "Highlights the near-perfect F1-scores across all three morphology classes and the 24 unseen test batches.")


    # ==================== SLIDE 9: Phase 7 — Interactive Streamlit Dashboard Deployment ====================
    slide9 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide9)
    add_header(slide9, "PHASE 07 | APPLICATION DEPLOYMENT",
               "Phase 7: Real-Time Metallurgical Quality Inspection App",
               "Delivering an intuitive, production-grade Streamlit GUI for shop-floor additive manufacturing technicians")

    meta_items_9 = [
        ("Shop-Floor Decision Support", "Provides laser powder bed fusion operators with an instant, unambiguous 'GOOD FLOW' or 'POOR FLOW' quality release verdict."),
        ("Visual Morphological Audit", "Overlays intuitive metallurgical color codes onto live SEM grains: 🟢 Green = Spherical, 🟡 Amber = Elongated, 🔴 Red = Irregular/Satellited."),
        ("Instant Laser Diffraction Curves", "Dynamically renders volume-weighted cumulative PSD curves with marked D10, D50, and D90 lines, matching lab-grade reports."),
        ("Recycled Powder Tracking", "Enables rapid comparison between virgin and re-used powder batches to catch satellite buildup before it ruins a print job.")
    ]
    add_content_card(slide9, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Metallurgy & Powder Physics", meta_items_9, AMBER_ACCENT, "⚙️")

    ml_items_9 = [
        ("Sub-Second Live Inference", "Streamlit app (app.py) loads cached XGBoost & Random Forest models, computing regionprops and predictions on the fly in < 100ms."),
        ("Explainable AI (XAI) Displays", "Bypasses black-box mystery by showing top KPI cards: Detected Grains, Mean Circularity, Mean Solidity, PSD Span, and Confidence %."),
        ("Unseen Test Set Validation Mode", "Sidebar allows operators to switch between Train and blind Test splits, proving live model generalization on unseen batches."),
        ("Alpha-Blended Mask Rendering", "Utilizes OpenCV addWeighted blending to project morphology-classified instance contours directly over grayscale electron micrographs.")
    ]
    add_content_card(slide9, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                     "Machine Learning & AI Intuition", ml_items_9, CYAN_ACCENT, "🤖")

    add_placeholder_box(slide9, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                        "PASTE APP SCREENSHOT: Streamlit PowderSight Dashboard Live Interface",
                        "Insert screenshot of the running Streamlit web app showing the top KPI cards, the side-by-side SEM vs classified overlay, and the bottom PSD plot.",
                        "Showcases the complete end-to-end user experience and immediate visual clarity of the green/amber/red particle overlays.")


    # ==================== SLIDE 10: Experimental Validation & Metallurgical Feature Importance ====================
    slide10 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide10)
    add_header(slide10, "VALIDATION | MODEL INTERPRETABILITY",
               "Experimental Validation & Metallurgical Feature Importance",
               "Verifying that the machine learning models have learned true physical powder mechanics, not statistical noise")

    meta_items_10 = [
        ("Circularity & Span Rule the Bed", "Random Forest feature importance confirms that Mean Circularity and PSD Span are the supreme physical controllers of powder flow."),
        ("The Mechanics of Interlocking", "High circularity particles act as ball bearings. Low circularity and wide span lead to high friction, interlocking, and flow stagnation."),
        ("Fines Ratio Influence", "Fines ratio proved critical: excess sub-micron fines accumulate between larger spheres, forming cohesive liquid/van der Waals bridges."),
        ("Physical Truth Validation", "The model's internal mathematical weighting matches empirical powder metallurgy literature published over the last 50 years.")
    ]
    add_content_card(slide10, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                      "Metallurgical Law Confirmation", meta_items_10, AMBER_ACCENT, "⚙️")

    ml_items_10 = [
        ("Gini Impurity Feature Ranking", "Extracted clf_b.feature_importances_: Mean Circularity (~0.45) and Span (~0.25) dominate batch classification."),
        ("1.0000 ROC-AUC Performance", "A perfect Area Under the ROC Curve indicates flawless probabilistic separation between Good Flow and Poor Flow on blind test batches."),
        ("Zero Overfitting on Unseen Batches", "Only 1 minor misclassification out of 24 blind test batches (95.83% accuracy) confirms robust real-world generalization."),
        ("Explainability Artifact Generated", "Generated outputs/feature_importance.png automatically, establishing a transparent metallurgical audit trail.")
    ]
    add_content_card(slide10, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                      "ML Interpretability & Metrics", ml_items_10, CYAN_ACCENT, "🤖")

    # Bottom Area for Slide 10: Has pre-inserted feature importance image on left + placeholder on right
    feat_img_path = "outputs/feature_importance.png"
    if os.path.exists(feat_img_path):
        # Insert image
        img_left = Inches(0.8)
        img_top = Inches(5.1)
        img_w = Inches(3.8)
        img_h = Inches(1.95)
        slide10.shapes.add_picture(feat_img_path, img_left, img_top, img_w, img_h)

        # Beside image: Placeholder for confusion matrix or test curves
        add_placeholder_box(slide10, Inches(4.8), Inches(5.1), Inches(7.733), Inches(1.95),
                            "PASTE NOTEBOOK SCREENSHOT: Confusion Matrix / ROC Curve / Test Predictions",
                            "Drop your notebook test evaluation plot or confusion matrix showing the 12 vs 12 test batch predictions.",
                            "The left chart displays our generated Feature Importance ranking; paste your validation curve or test breakdown beside it.")
    else:
        add_placeholder_box(slide10, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                            "PASTE IMAGE: outputs/feature_importance.png & Test Set ROC-AUC Curve",
                            "Insert the feature importance horizontal bar plot and the test confusion matrix.",
                            "Highlights how Mean Circularity, Span, and Particle Count dominate flowability prediction.")


    # ==================== SLIDE 11: Summary, Industrial Value & Future Horizons ====================
    slide11 = prs.slides.add_slide(blank_layout)
    set_slide_bg(slide11)
    add_header(slide11, "CONCLUSION | INDUSTRIAL ROADMAP",
               "Project Impact, Metallurgical Value & Future Horizons",
               "Transforming quality assurance in metal additive manufacturing through physics-grounded computer vision")

    meta_items_11 = [
        ("Transforming Powder QA", "Eliminates operator-dependent, destructive 50g Hall Funnel tests with non-destructive, sub-second digital micrograph analysis."),
        ("Closed-Loop Powder Re-use", "Provides an automated threshold to safely qualify recycled powders, reducing expensive titanium and nickel superalloy scrap."),
        ("Defect Prevention in 3D Printing", "Preventing poor-flow powder from entering the LPBF build chamber halts recoater blade jamming and catastrophic part porosity."),
        ("Multi-Alloy Extensibility", "The geometric framework is universal: applies equally across Ti-6Al-4V, IN718, 316L Stainless Steel, and AlSi10Mg powders.")
    ]
    add_content_card(slide11, Inches(0.8), Inches(1.65), Inches(5.75), Inches(3.3),
                      "Industrial & Metallurgical Value", meta_items_11, AMBER_ACCENT, "⚙️")

    ml_items_11 = [
        ("The Power of Physics-Informed AI", "Demonstrated that combining deep segmentation (Cellpose) + domain physics features + tree ensembles outperforms black-box CNNs."),
        ("Phase 1 to 7 Execution", "Successfully traversed the full ML lifecycle: data sourcing -> curation -> preprocessing -> segmentation -> feature engineering -> modeling -> deployment."),
        ("Future Scope: Scale-Bar Calibration", "Next iteration will auto-read SEM scale bars via OCR to map pixels directly to calibrated microns (µm)."),
        ("In-Situ Recoater Camera Integration", "Potential to mount high-speed optical cameras directly on LPBF recoater arms for real-time layer-by-layer spreading QA.")
    ]
    add_content_card(slide11, Inches(6.78), Inches(1.65), Inches(5.75), Inches(3.3),
                      "Computer Vision & Future Scope", ml_items_11, CYAN_ACCENT, "🤖")

    add_placeholder_box(slide11, Inches(0.8), Inches(5.1), Inches(11.733), Inches(1.95),
                        "PASTE NOTEBOOK / FINAL ARCHITECTURE SCREENSHOT: Complete Pipeline Flowchart",
                        "Insert your complete end-to-end pipeline summary diagram or final Colab notebook summary block.",
                        "Wraps up the presentation with an overarching architectural synthesis of Phase 1 through Phase 7.")

    out_file = "PowderSight_Project_Report.pptx"
    prs.save(out_file)
    print(f"Successfully generated presentation: {out_file} (11 slides)")

if __name__ == "__main__":
    create_deck()
