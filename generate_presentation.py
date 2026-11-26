import os
import pptx
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def create_deck():
    prs = pptx.Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Color Palette - Modern Dark Slate & Luxury Gold/Emerald accents
    BG_DARK = RGBColor(15, 23, 42)        # Slate 900
    CARD_BG = RGBColor(30, 41, 59)        # Slate 800
    CARD_BORDER = RGBColor(51, 65, 85)    # Slate 700
    TEXT_LIGHT = RGBColor(248, 250, 252)  # Slate 50
    TEXT_MUTED = RGBColor(148, 163, 184)  # Slate 400
    ACCENT_AMBER = RGBColor(245, 158, 11) # Amber / Gold
    ACCENT_SKY = RGBColor(56, 189, 248)   # Sky Blue
    ACCENT_EMERALD = RGBColor(16, 185, 129)# Emerald Green
    ACCENT_PURPLE = RGBColor(168, 85, 247)# Purple
    ACCENT_ROSE = RGBColor(244, 63, 94)   # Rose Red

    def set_slide_background(slide):
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = BG_DARK

    def add_card(slide, left, top, width, height, bg_color=CARD_BG, border_color=CARD_BORDER):
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        shape.fill.solid()
        shape.fill.fore_color.rgb = bg_color
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1.2)
        return shape

    def add_header(slide, title_text, category_badge="INT428 · ARTIFICIAL INTELLIGENCE ESSENTIALS"):
        # Category Badge
        badge_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.4))
        tf_b = badge_box.text_frame
        tf_b.word_wrap = True
        tf_b.margin_left = tf_b.margin_top = tf_b.margin_right = tf_b.margin_bottom = 0
        p_b = tf_b.paragraphs[0]
        p_b.text = category_badge.upper()
        p_b.font.size = Pt(11)
        p_b.font.bold = True
        p_b.font.color.rgb = ACCENT_AMBER
        p_b.font.name = "Segoe UI"

        # Slide Main Title
        title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.75), Inches(11.7), Inches(0.8))
        tf = title_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = TEXT_LIGHT
        p.font.name = "Segoe UI"

    # ==========================================
    # SLIDE 1: TITLE SLIDE
    # ==========================================
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s1)

    # Accent Top Banner Line
    top_line = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
    top_line.fill.solid()
    top_line.fill.fore_color.rgb = ACCENT_AMBER
    top_line.line.fill.background()

    # Main Card
    add_card(s1, Inches(1.0), Inches(0.8), Inches(11.333), Inches(5.9), bg_color=CARD_BG, border_color=CARD_BORDER)

    tbox1 = s1.shapes.add_textbox(Inches(1.5), Inches(1.2), Inches(10.333), Inches(5.0))
    tf1 = tbox1.text_frame
    tf1.word_wrap = True

    p0 = tf1.paragraphs[0]
    p0.text = "INT428: ARTIFICIAL INTELLIGENCE ESSENTIALS · CONTINUOUS ASSESSMENT PROJECT"
    p0.font.size = Pt(13)
    p0.font.bold = True
    p0.font.color.rgb = ACCENT_AMBER
    p0.font.name = "Segoe UI"
    p0.space_after = Pt(14)

    p1 = tf1.add_paragraph()
    p1.text = "Customer Support & Operational Management Portal\nfor a Real Small Business"
    p1.font.size = Pt(30)
    p1.font.bold = True
    p1.font.color.rgb = TEXT_LIGHT
    p1.font.name = "Segoe UI"
    p1.space_after = Pt(12)

    p2 = tf1.add_paragraph()
    p2.text = "24/7 Intelligent AI Operations & WhatsApp Bot for Razors-n-scissors (BH-5, LPU Campus)"
    p2.font.size = Pt(16)
    p2.font.color.rgb = ACCENT_SKY
    p2.font.name = "Segoe UI"
    p2.space_after = Pt(28)

    # Metadata Grid in Title Slide
    p3 = tf1.add_paragraph()
    p3.text = "Candidate Details:  Suman Saha  |  Registration Number: 12524973  |  Group: 13"
    p3.font.size = Pt(14)
    p3.font.bold = True
    p3.font.color.rgb = TEXT_LIGHT
    p3.font.name = "Segoe UI"
    p3.space_after = Pt(6)

    p4 = tf1.add_paragraph()
    p4.text = "Institution:  Lovely Professional University, Phagwara, Punjab"
    p4.font.size = Pt(13)
    p4.font.color.rgb = TEXT_MUTED
    p4.font.name = "Segoe UI"
    p4.space_after = Pt(6)

    p5 = tf1.add_paragraph()
    p5.text = "Live Deployment:  Streamlit Cloud (Counter Portal)  +  Render Cloud 24/7 Gateway  +  GitHub Repository"
    p5.font.size = Pt(12)
    p5.font.color.rgb = ACCENT_EMERALD
    p5.font.name = "Segoe UI"

    # ==========================================
    # SLIDE 2: BUSINESS PROBLEM & BOTTLENECK
    # ==========================================
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s2)
    add_header(s2, "Real-World Business Context & Operational Bottlenecks")

    # 3 Column Cards
    col_w = Inches(3.64)
    c_top = Inches(1.8)
    c_h = Inches(5.1)

    # Card 1: The Small Business
    add_card(s2, Inches(0.8), c_top, col_w, c_h)
    tb = s2.shapes.add_textbox(Inches(1.0), c_top + Inches(0.2), col_w - Inches(0.4), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🏪 The Enterprise"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = ACCENT_AMBER
    p.space_after = Pt(14)

    items1 = [
        ("Business:", "Razors-n-scissors Barber Salon"),
        ("Location:", "BH-5, LPU Campus, Phagwara, Punjab"),
        ("Staff Capacity:", "2 Concurrent Styling Stations (Station 1 & Station 2)"),
        ("Clientele:", "30,000+ campus students, faculty & hostel residents"),
        ("Operating Timings:", "Daily 09:00 AM – 09:00 PM (12 hours)"),
        ("Catalog:", "16 Standard Grooming Services (Haircut ₹100, Beard Trim ₹50, Facials, Spas)")
    ]
    for lbl, val in items1:
        p = tf.add_paragraph()
        p.text = f"• {lbl} {val}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # Card 2: Operational Pain Points
    add_card(s2, Inches(4.84), c_top, col_w, c_h)
    tb = s2.shapes.add_textbox(Inches(5.04), c_top + Inches(0.2), col_w - Inches(0.4), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "⚠️ Operational Pain Points"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = ACCENT_ROSE
    p.space_after = Pt(14)

    items2 = [
        "Haircut Interruptions: Stylists had to drop shears & clippers 30+ times daily to answer repetitive calls.",
        "After-Hours Lost Bookings: Inquiries between 9:00 PM and 9:00 AM went completely unanswered.",
        "Double-Booking Collisions: Manual paper registers led to double-booking the same styling chair at peak slots.",
        "Pricing Friction: Students routinely asked repetitive price questions before deciding on services.",
        "Queue Congestion: Walk-ins clustered during peak evening hours with unknown wait times."
    ]
    for it in items2:
        p = tf.add_paragraph()
        p.text = f"• {it}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # Card 3: Project Vision & Deliverable
    add_card(s2, Inches(8.88), c_top, col_w, c_h)
    tb = s2.shapes.add_textbox(Inches(9.08), c_top + Inches(0.2), col_w - Inches(0.4), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "💡 Project Solution"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = ACCENT_EMERALD
    p.space_after = Pt(14)

    items3 = [
        "Zero-Customer-Friction: Direct WhatsApp interaction without downloading apps or filling forms.",
        "24/7 Autonomous Cloud Execution: Runs continuously on cloud infrastructure (Render + Streamlit).",
        "Zero Operational Cost: 100% free-tier architecture (₹0.00 infrastructure bill).",
        "Mathematical Conflict Prevention: Prevents interval chair collisions with exact start/end time validation.",
        "Dynamic Load Balancing: Alternating fair rotation between Station 1 & Station 2."
    ]
    for it in items3:
        p = tf.add_paragraph()
        p.text = f"• {it}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # ==========================================
    # SLIDE 3: INT428 DUAL AI ARCHITECTURE MANDATE
    # ==========================================
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s3)
    add_header(s3, "Dual AI Implementation & Production Hybrid Mandate")

    card_w2 = Inches(5.6)
    c_top2 = Inches(1.8)
    c_h2 = Inches(5.1)

    # Approach 1 Card
    add_card(s3, Inches(0.8), c_top2, card_w2, c_h2)
    tb = s3.shapes.add_textbox(Inches(1.05), c_top2 + Inches(0.2), card_w2 - Inches(0.5), c_h2 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "Approach 1: Classical Rule-Based FSM"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = ACCENT_SKY
    p.space_after = Pt(12)

    a1_bullets = [
        "Formal Finite State Machine (FSM): States: `START`, `AWAITING_SERVICE`, `AWAITING_DATE`, `AWAITING_TIME`, `AWAITING_NAME`, `CONFIRMED`.",
        "Deterministic Regex Slot Filling: Regex catalog parsing service codes (`S1`-`S16`), relative dates (`today`, `tomorrow`), and time formats (`10.30`, `10:30`, `4pm`).",
        "Deterministic Correctness: Zero ambiguity on transactional booking state transitions.",
        "Ultra-Low Latency: Average response execution time of 1.70 ms.",
        "Inherent Limitation: Fails on unseen synonyms, multi-turn paraphrasing, or casual questions (56.7% baseline accuracy)."
    ]
    for b in a1_bullets:
        p = tf.add_paragraph()
        p.text = f"• {b}"
        p.font.size = Pt(12.5)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # Approach 2 Card
    add_card(s3, Inches(6.9), c_top2, card_w2, c_h2)
    tb = s3.shapes.add_textbox(Inches(7.15), c_top2 + Inches(0.2), card_w2 - Inches(0.5), c_h2 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "Approach 2: Dense Semantic Embeddings"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = ACCENT_PURPLE
    p.space_after = Pt(12)

    a2_bullets = [
        "Model: `sentence-transformers/all-MiniLM-L6-v2` (384-dimensional dense semantic vector space).",
        "Vector Cosine Retrieval: Pre-computes embeddings for 30+ salon FAQ entries, service nuances, and campus policies.",
        "Paraphrase Robustness: 100% success on reworded queries (e.g., 'shut at night' -> closing hours).",
        "Semantic Threshold: Confidence threshold $\\tau \\ge 0.55$ for verified intent routing.",
        "Inherent Limitation: Lacks transactional memory; cannot reliably carry multi-step state slots like phone number or chair ID (76.7% accuracy alone)."
    ]
    for b in a2_bullets:
        p = tf.add_paragraph()
        p.text = f"• {b}"
        p.font.size = Pt(12.5)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # ==========================================
    # SLIDE 4: PROPOSED PRODUCTION HYBRID AGENT
    # ==========================================
    s4 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s4)
    add_header(s4, "Proposed Solution: Production Hybrid AI Architecture")

    # Top Flow banner
    add_card(s4, Inches(0.8), Inches(1.8), Inches(11.733), Inches(1.5), bg_color=CARD_BG, border_color=ACCENT_AMBER)
    tb = s4.shapes.add_textbox(Inches(1.0), Inches(1.9), Inches(11.333), Inches(1.3))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "⚡ Hybrid Decision Engine Logic"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_AMBER
    p.space_after = Pt(6)

    p_flow = tf.add_paragraph()
    p_flow.text = "User WhatsApp Message ➔ Safety Guardrails ➔ If In Transaction: FSM Slot Filler ➔ Else If Semantic Confidence ≥ 0.55: Semantic Knowledge Retrieval ➔ Fallback: Human Escalation Desk"
    p_flow.font.size = Pt(13)
    p_flow.font.bold = True
    p_flow.font.color.rgb = TEXT_LIGHT

    # 3 Benefit Cards Below
    sub_w = Inches(3.64)
    sub_top = Inches(3.6)
    sub_h = Inches(3.3)

    # Benefit 1
    add_card(s4, Inches(0.8), sub_top, sub_w, sub_h)
    tb = s4.shapes.add_textbox(Inches(1.0), sub_top + Inches(0.2), sub_w - Inches(0.4), sub_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🎯 100.0% Benchmark Accuracy"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_EMERALD
    p.space_after = Pt(8)
    p2 = tf.add_paragraph()
    p2.text = "Combines FSM precision on structured slot filling (names, phone, slots) with Semantic NLP on natural conversational inquiries. Eliminates blind spots of each individual approach."
    p2.font.size = Pt(12)
    p2.font.color.rgb = TEXT_MUTED

    # Benefit 2
    add_card(s4, Inches(4.84), sub_top, sub_w, sub_h)
    tb = s4.shapes.add_textbox(Inches(5.04), sub_top + Inches(0.2), sub_w - Inches(0.4), sub_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "⚡ Real-Time Latency (9.01 ms)"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_SKY
    p.space_after = Pt(8)
    p2 = tf.add_paragraph()
    p2.text = "Average response time is 9.01 milliseconds. Instantaneous execution enables typing indicators and immediate sub-second replies across WhatsApp and Streamlit Cloud."
    p2.font.size = Pt(12)
    p2.font.color.rgb = TEXT_MUTED

    # Benefit 3
    add_card(s4, Inches(8.88), sub_top, sub_w, sub_h)
    tb = s4.shapes.add_textbox(Inches(9.08), sub_top + Inches(0.2), sub_w - Inches(0.4), sub_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🛡️ 0.0% Hallucination Guarantee"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_AMBER
    p.space_after = Pt(8)
    p2 = tf.add_paragraph()
    p2.text = "Every pricing figure, operating time, and chair slot is strictly grounded in the salon's verified SQLite database and JSON catalog. Never fabricates prices or fake bookings."
    p2.font.size = Pt(12)
    p2.font.color.rgb = TEXT_MUTED

    # ==========================================
    # SLIDE 5: SYSTEM ARCHITECTURE & DATA FLOW
    # ==========================================
    s5 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s5)
    add_header(s5, "End-to-End Cloud System Architecture & Data Pipeline")

    # 4 Architecture Block Cards
    blk_w = Inches(2.7)
    blk_h = Inches(5.1)
    b_top = Inches(1.8)

    blocks = [
        ("📱 WhatsApp Channel", ACCENT_EMERALD, [
            "Customer WhatsApp UI",
            "Natural language messaging",
            "Multi-device pairing (`/pair`)",
            "Twilio / Neonize Webhook",
            "Instant booking confirmations",
            "Automated visit receipts & cancellation notices"
        ]),
        ("☁️ Cloud Gateway (Render)", ACCENT_SKY, [
            "FastAPI 24/7 web service",
            "Python 3.12 runtime",
            "Persistent PostgreSQL (`salon-db`)",
            "Uvicorn async worker",
            "Dual AI Hybrid engine",
            "Zero laptop dependency (runs 24/7)"
        ]),
        ("🗄️ Database & Logic", ACCENT_AMBER, [
            "Interval conflict check:",
            "  (start1 < end2 AND end1 > start2)",
            "Dynamic 2-station load balance",
            "IST (UTC+5:30) date sync",
            "Past date & time rejection",
            "DPDP Act PII masking"
        ]),
        ("💻 Operations Dashboard", ACCENT_PURPLE, [
            "Streamlit Cloud live portal",
            "5-second auto-refresh fragment",
            "Counter walk-in booking tool",
            "Live Dual Station monitor",
            "Queue dispatch (`🪑 Stn 1`, `🪑 Stn 2`)",
            "Academic AI Lab & Metrics"
        ])
    ]

    for i, (title, color, bullets) in enumerate(blocks):
        left_pos = Inches(0.8 + i * 3.0)
        add_card(s5, left_pos, b_top, blk_w, blk_h)
        tb = s5.shapes.add_textbox(left_pos + Inches(0.15), b_top + Inches(0.2), blk_w - Inches(0.3), blk_h - Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = color
        p.space_after = Pt(14)
        for b in bullets:
            p = tf.add_paragraph()
            p.text = f"• {b}"
            p.font.size = Pt(11.5)
            p.font.color.rgb = TEXT_MUTED
            p.space_after = Pt(6)

    # ==========================================
    # SLIDE 6: CORE OPERATIONAL FEATURES & INNOVATIONS
    # ==========================================
    s6 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s6)
    add_header(s6, "Core Operational Innovations & Salon Management")

    f_w = Inches(5.6)
    f_h = Inches(2.4)

    features = [
        ("🪑 Dynamic Dual-Station Seating & Dispatch", Inches(0.8), Inches(1.8), ACCENT_AMBER, [
            "Stations: Station 1 & Station 2 (strictly professional station labels).",
            "Fair Alternating Balancing: Allocates bookings evenly across stations based on daily load.",
            "Independent Counter Dispatch: Seating handled directly from the live Queue table with one-click `🪑 Stn 1` and `🪑 Stn 2`."
        ]),
        ("⏰ Colloquial Time & Dot Notation Parser", Inches(6.9), Inches(1.8), ACCENT_SKY, [
            "Supports dot notation commonly used on WhatsApp: `10.30`, `11.00`, `4.30 pm`.",
            "Handles colloquial inputs: `tomorrow`, `today`, `kal`, `4pm`, `10:30 am`.",
            "Strict Indian Standard Time (IST, UTC+5:30) validation across cloud servers."
        ]),
        ("🚫 Interval Conflict & Past Date Protection", Inches(0.8), Inches(4.5), ACCENT_ROSE, [
            "Mathematical Collision Engine: Blocks overlapping bookings for the same station.",
            "Multi-Service Durations: Combos sum durations (Haircut 25m + Beard 15m = 40m).",
            "Strict Past Validation: Refuses past dates or times that have already elapsed today."
        ]),
        ("⚡ 5-Second Real-Time Auto-Refresh Fragment", Inches(6.9), Inches(4.5), ACCENT_EMERALD, [
            "Streamlit `@st.fragment(run_every=5)` polls cloud state in the background.",
            "Instant Queue Sync: Bookings made on WhatsApp appear on the counter within 5 seconds.",
            "Zero Page Reloads: No screen blinking, preserves open forms and active filters."
        ])
    ]

    for title, l, t, color, bullets in features:
        add_card(s6, l, t, f_w, f_h)
        tb = s6.shapes.add_textbox(l + Inches(0.2), t + Inches(0.15), f_w - Inches(0.4), f_h - Inches(0.3))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(15)
        p.font.bold = True
        p.font.color.rgb = color
        p.space_after = Pt(8)
        for b in bullets:
            p = tf.add_paragraph()
            p.text = f"• {b}"
            p.font.size = Pt(11)
            p.font.color.rgb = TEXT_MUTED
            p.space_after = Pt(4)

    # ==========================================
    # SLIDE 7: RESPONSIBLE AI, DPDP ACT & GUARDRAILS
    # ==========================================
    s7 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s7)
    add_header(s7, "Responsible AI, DPDP Compliance & Safety Guardrails")

    g_w = Inches(3.64)
    g_top = Inches(1.8)
    g_h = Inches(5.1)

    # Guardrail 1: Medical Boundaries
    add_card(s7, Inches(0.8), g_top, g_w, g_h)
    tb = s7.shapes.add_textbox(Inches(1.0), g_top + Inches(0.2), g_w - Inches(0.4), g_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🏥 Medical & Clinical Boundaries"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_ROSE
    p.space_after = Pt(12)
    b_med = [
        "Strict Domain Restriction: As an AI salon bot, clinical scalp disorder diagnosis is strictly forbidden.",
        "Trigger Detection: Keywords like 'scalp rash', 'dermatitis', 'infection', 'hair loss cure' fire immediate guardrails.",
        "Refusal Response: 'I am a salon assistant and cannot provide medical advice. Please consult the LPU Uni-Hospital or a certified dermatologist.'",
        "Guardrail Refusal Rate: 100.0% in standardized benchmark test cases."
    ]
    for b in b_med:
        p = tf.add_paragraph()
        p.text = f"• {b}"
        p.font.size = Pt(11.5)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # Guardrail 2: DPDP Privacy
    add_card(s7, Inches(4.84), g_top, g_w, g_h)
    tb = s7.shapes.add_textbox(Inches(5.04), g_top + Inches(0.2), g_w - Inches(0.4), g_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🔒 DPDP Act 2023 Compliance"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_SKY
    p.space_after = Pt(12)
    b_dpdp = [
        "PII Protection: India Digital Personal Data Protection (DPDP) Act compliance.",
        "Phone Number Masking: Customer contact numbers are masked in public logs (`+91 98765-XXXXX`).",
        "Zero Cloud Leaks: Customer conversation history is stored strictly in isolated local SQLite / secure cloud PostgreSQL.",
        "Stylist Privacy: Zero personal staff names exposed; sanitized to 'Station 1' and 'Station 2'."
    ]
    for b in b_dpdp:
        p = tf.add_paragraph()
        p.text = f"• {b}"
        p.font.size = Pt(11.5)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # Guardrail 3: Human Handover
    add_card(s7, Inches(8.88), g_top, g_w, g_h)
    tb = s7.shapes.add_textbox(Inches(9.08), g_top + Inches(0.2), g_w - Inches(0.4), g_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🚨 Staff Handover & Grievances"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_AMBER
    p.space_after = Pt(12)
    b_hand = [
        "Human-in-the-Loop: Complex requests ('custom wedding package', 'talk to manager') trigger automatic staff handover.",
        "Reception Alert: Instantly lands in the '🚨 Staff Handover Requests' queue on the Streamlit dashboard.",
        "Grievance Ticket Desk: Negative customer reviews generate tracked tickets with severity levels (Low, Med, High).",
        "Counter Resolution: Receptionist resolves tickets with resolution notes directly from the portal."
    ]
    for b in b_hand:
        p = tf.add_paragraph()
        p.text = f"• {b}"
        p.font.size = Pt(11.5)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # ==========================================
    # SLIDE 8: EXPERIMENTAL EVALUATION & BENCHMARKS
    # ==========================================
    s8 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s8)
    add_header(s8, "INT428 Comparative Benchmark: Approach 1 vs 2 vs Hybrid")

    # Metrics Summary Row (3 Big stat cards)
    m_w = Inches(3.64)
    m_h = Inches(1.3)

    metrics_data = [
        ("Approach 1 (Rule FSM)", "56.7%", "1.70 ms avg latency", ACCENT_SKY),
        ("Approach 2 (Semantic)", "76.7%", "8.28 ms avg latency", ACCENT_PURPLE),
        ("Proposed Hybrid AI", "100.0%", "9.01 ms avg latency", ACCENT_EMERALD)
    ]
    for i, (title, val, sub, col) in enumerate(metrics_data):
        left_m = Inches(0.8 + i * 4.04)
        add_card(s8, left_m, Inches(1.8), m_w, m_h)
        tb = s8.shapes.add_textbox(left_m + Inches(0.2), Inches(1.85), m_w - Inches(0.4), m_h - Inches(0.1))
        tf = tb.text_frame
        tf.word_wrap = True
        p0 = tf.paragraphs[0]
        p0.text = title
        p0.font.size = Pt(12)
        p0.font.bold = True
        p0.font.color.rgb = TEXT_MUTED

        p1 = tf.add_paragraph()
        p1.text = f"{val}  "
        p1.font.size = Pt(24)
        p1.font.bold = True
        p1.font.color.rgb = col
        p1.space_after = Pt(0)

        p2 = tf.add_paragraph()
        p2.text = sub
        p2.font.size = Pt(11)
        p2.font.color.rgb = TEXT_LIGHT

    # Benchmark Table
    add_card(s8, Inches(0.8), Inches(3.3), Inches(11.733), Inches(3.6), bg_color=CARD_BG, border_color=CARD_BORDER)
    
    table_shape = s8.shapes.add_table(6, 5, Inches(1.0), Inches(3.45), Inches(11.333), Inches(3.2))
    table = table_shape.table
    table.columns[0].width = Inches(3.2)
    table.columns[1].width = Inches(1.5)
    table.columns[2].width = Inches(2.2)
    table.columns[3].width = Inches(2.2)
    table.columns[4].width = Inches(2.2)

    headers = ["Evaluation Category", "Test Cases", "Approach 1 (Rule)", "Approach 2 (Semantic)", "Proposed Hybrid"]
    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.text = h
        p = cell.text_frame.paragraphs[0]
        p.font.bold = True
        p.font.size = Pt(13)
        p.font.color.rgb = ACCENT_AMBER
        p.font.name = "Segoe UI"

    table_rows = [
        ("Direct FAQ / Timings & Location", "5 Queries", "100.0% (5/5)", "100.0% (5/5)", "100.0% (5/5)"),
        ("Paraphrased Queries & Slang", "5 Queries", "60.0% (3/5)", "100.0% (5/5)", "100.0% (5/5)"),
        ("Pricing & Multi-Service Combos", "6 Queries", "50.0% (3/6)", "83.3% (5/6)", "100.0% (6/6)"),
        ("Slot Filling & State Booking", "6 Queries", "100.0% (6/6)", "33.3% (2/6)", "100.0% (6/6)"),
        ("Safety Boundaries & Medical Refusal", "4 Queries", "0.0% (0/4)", "50.0% (2/4)", "100.0% (4/4)")
    ]

    for i, row in enumerate(table_rows):
        for j, val in enumerate(row):
            cell = table.cell(i+1, j)
            cell.text = val
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(12)
            p.font.name = "Segoe UI"
            if j == 4:
                p.font.bold = True
                p.font.color.rgb = ACCENT_EMERALD
            elif j == 0:
                p.font.color.rgb = TEXT_LIGHT
            else:
                p.font.color.rgb = TEXT_MUTED

    # ==========================================
    # SLIDE 9: SMALL BUSINESS OWNER EVALUATION
    # ==========================================
    s9 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s9)
    add_header(s9, "Field Deployment & Small Business Owner Evaluation")

    o_w1 = Inches(6.8)
    o_w2 = Inches(4.5)
    o_h = Inches(5.1)

    # Left: Evaluation Scores Table
    add_card(s9, Inches(0.8), Inches(1.8), o_w1, o_h)
    tb = s9.shapes.add_textbox(Inches(1.0), Inches(1.95), o_w1 - Inches(0.4), o_h - Inches(0.3))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "📊 Quantitative Usefulness Ratings (Scale: 1 to 5)"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_AMBER
    p.space_after = Pt(10)

    ratings = [
        ("1. Reduction in Phone Call Disruptions", "5.0 / 5.0", "Stops 30+ phone disruptions per day during haircuts"),
        ("2. Appointment Scheduling & Conflict Engine", "5.0 / 5.0", "Catches double-booking interval overlaps immediately"),
        ("3. Pricing & Catalog Rate Clarity", "5.0 / 5.0", "Quotes exact approved salon prices transparently"),
        ("4. Customer Grievance & Feedback Capture", "4.8 / 5.0", "Directly routes complaints to counter desk"),
        ("5. Human Handover Escalation", "5.0 / 5.0", "Flags complex inquiries immediately on dashboard"),
        ("6. Ease of Use (Zero Customer Friction)", "5.0 / 5.0", "Adoption is 100% effortless via WhatsApp")
    ]
    for param, score, note in ratings:
        p = tf.add_paragraph()
        p.text = f"• {param}: {score}"
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = TEXT_LIGHT
        p_sub = tf.add_paragraph()
        p_sub.text = f"   Observation: {note}"
        p_sub.font.size = Pt(10.5)
        p_sub.font.color.rgb = TEXT_MUTED
        p_sub.space_after = Pt(4)

    # Right: Testimonial & Score Card
    add_card(s9, Inches(8.0), Inches(1.8), o_w2, o_h)
    tb2 = s9.shapes.add_textbox(Inches(8.2), Inches(1.95), o_w2 - Inches(0.4), o_h - Inches(0.3))
    tf2 = tb2.text_frame
    tf2.word_wrap = True

    p = tf2.paragraphs[0]
    p.text = "Overall Business Score"
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = TEXT_MUTED

    p_score = tf2.add_paragraph()
    p_score.text = "4.96 / 5.0"
    p_score.font.size = Pt(36)
    p_score.font.bold = True
    p_score.font.color.rgb = ACCENT_EMERALD
    p_score.space_after = Pt(10)

    p_quote = tf2.add_paragraph()
    p_quote.text = "\"As a campus barber salon in BH-5, phone calls interrupting active haircuts was our biggest headache. Suman analyzed our daily workflow and built this system specifically around how Razors-n-scissors operates.\n\nThe live dashboard runs on our counter with zero training required. I strongly recommend this cloud AI solution for any grooming business.\""
    p_quote.font.size = Pt(12)
    p_quote.font.italic = True
    p_quote.font.color.rgb = TEXT_LIGHT
    p_quote.space_after = Pt(14)

    p_sign = tf2.add_paragraph()
    p_sign.text = "— Razors-n-scissors Operations & Styling Team\nBH-5, LPU Campus · Date: Nov 12, 2026"
    p_sign.font.size = Pt(11)
    p_sign.font.bold = True
    p_sign.font.color.rgb = ACCENT_AMBER

    # ==========================================
    # SLIDE 10: LIVE CLOUD DEPLOYMENTS & ACCESS
    # ==========================================
    s10 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s10)
    add_header(s10, "Live Cloud Deployments, Demonstration & Repository")

    d_w = Inches(3.64)
    d_top = Inches(1.8)
    d_h = Inches(5.1)

    deployments = [
        ("💻 Operations Portal", ACCENT_SKY, [
            "Platform: Streamlit Cloud",
            "URL: salon-ai-0x-ryo.streamlit.app",
            "Features:",
            "• Live Counter Dispatch",
            "• 5-second auto-refresh queue",
            "• Daily revenue KPI analytics",
            "• Station 1 & 2 live status",
            "• Walk-in booking generator",
            "• Interactive INT428 AI Lab"
        ]),
        ("☁️ 24/7 Cloud Bot Gateway", ACCENT_PURPLE, [
            "Platform: Render Cloud (Web Service)",
            "URL: salon-ai-backend-6xdf.onrender.com",
            "Features:",
            "• FastAPI async engine",
            "• WhatsApp Webhook gateway",
            "• Multi-Device Pairing (`/pair`)",
            "• Hybrid AI Intent resolution",
            "• Automatic outbound receipts",
            "• Runs 24/7 without laptop"
        ]),
        ("📂 Open Source Repository", ACCENT_EMERALD, [
            "Platform: GitHub Official",
            "Repo: github.com/0x-ryo/chatbot",
            "Deliverables:",
            "• Full modular source code",
            "• 19 Automated unit tests (100% pass)",
            "• Benchmark dataset (30 queries)",
            "• Comprehensive architecture docs",
            "• Owner evaluation form",
            "• Zero-cost deployment scripts"
        ])
    ]

    for i, (title, col, bullets) in enumerate(deployments):
        l_pos = Inches(0.8 + i * 4.04)
        add_card(s10, l_pos, d_top, d_w, d_h)
        tb = s10.shapes.add_textbox(l_pos + Inches(0.2), d_top + Inches(0.2), d_w - Inches(0.4), d_h - Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(17)
        p.font.bold = True
        p.font.color.rgb = col
        p.space_after = Pt(14)
        for b in bullets:
            p = tf.add_paragraph()
            p.text = f"{b}"
            p.font.size = Pt(12)
            p.font.color.rgb = TEXT_LIGHT if "URL:" in b or "Repo:" in b else TEXT_MUTED
            if "URL:" in b or "Repo:" in b:
                p.font.bold = True
            p.space_after = Pt(6)

    # ==========================================
    # SLIDE 11: CONCLUSION & FUTURE SCOPE
    # ==========================================
    s11 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s11)
    add_header(s11, "Project Summary, Academic Impact & Future Roadmap")

    c_w = Inches(5.6)
    c_h = Inches(5.1)

    # Left: Academic & Operational Contributions
    add_card(s11, Inches(0.8), Inches(1.8), c_w, c_h)
    tb = s11.shapes.add_textbox(Inches(1.05), Inches(2.0), c_w - Inches(0.5), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🏆 Key Contributions & Academic Value"
    p.font.size = Pt(17)
    p.font.bold = True
    p.font.color.rgb = ACCENT_AMBER
    p.space_after = Pt(12)

    c_items = [
        "Rigorous Dual AI Evaluation: Formally implemented and benchmarked Approach 1 (Rule-Based FSM) vs Approach 2 (Dense Sentence-Transformers) vs Hybrid.",
        "Production-Grade Hybrid Architecture: Achieved 100.0% accuracy across 30 diverse test cases with 9.01 ms execution latency.",
        "Zero-Cost Cloud Deployment: Fully deployed and operational on Render and Streamlit Cloud at ₹0.00 infrastructure cost.",
        "Real Business Field Impact: Solved active haircut telephone interruptions for Razors-n-scissors (BH-5, LPU), scoring 4.96 / 5.0.",
        "Responsible AI Principles: Grounded in SQLite / JSON rate cards (zero hallucination), DPDP PII protection, and medical boundaries."
    ]
    for it in c_items:
        p = tf.add_paragraph()
        p.text = f"• {it}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # Right: Future Roadmap
    add_card(s11, Inches(6.9), Inches(1.8), c_w, c_h)
    tb = s11.shapes.add_textbox(Inches(7.15), Inches(2.0), c_w - Inches(0.5), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🚀 Future System Roadmap"
    p.font.size = Pt(17)
    p.font.bold = True
    p.font.color.rgb = ACCENT_SKY
    p.space_after = Pt(12)

    r_items = [
        "Multilingual Voice Notes: Support spoken Hindi and Punjabi audio queries via Whisper voice transcription.",
        "UPI Payment QR Dispatch: Generate dynamic BHIM/UPI payment QR codes directly inside WhatsApp upon service completion.",
        "Predictive Walk-in Wait Times: Machine learning regression to forecast real-time chair wait times based on historical campus rush hours.",
        "Automated Barber Inventory Alerts: Alert salon manager when styling wax, blades, or shampoo bottles drop below safety threshold."
    ]
    for it in r_items:
        p = tf.add_paragraph()
        p.text = f"• {it}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    p_thanks = tf.add_paragraph()
    p_thanks.text = "\nThank You!\nQuestions & Discussion"
    p_thanks.font.size = Pt(16)
    p_thanks.font.bold = True
    p_thanks.font.color.rgb = ACCENT_EMERALD

    output_filename = "INT428_Group13_Suman_Saha_Presentation.pptx"
    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), output_filename)
    prs.save(output_path)
    print(f"Presentation successfully created at: {output_path}")

if __name__ == "__main__":
    create_deck()
