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

    # Color Palette - Professional Dark Navy with Gold & Sky Accents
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

    top_line = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
    top_line.fill.solid()
    top_line.fill.fore_color.rgb = ACCENT_AMBER
    top_line.line.fill.background()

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
    p0.space_after = Pt(16)

    p1 = tf1.add_paragraph()
    p1.text = "Customer Support Chatbot for Real Small Business"
    p1.font.size = Pt(32)
    p1.font.bold = True
    p1.font.color.rgb = TEXT_LIGHT
    p1.font.name = "Segoe UI"
    p1.space_after = Pt(12)

    p2 = tf1.add_paragraph()
    p2.text = "24/7 AI Operations Portal & WhatsApp Bot for Razors-n-scissors (BH-5, LPU Campus)"
    p2.font.size = Pt(16)
    p2.font.color.rgb = ACCENT_SKY
    p2.font.name = "Segoe UI"
    p2.space_after = Pt(32)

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
    p5.text = "Deployment Channels:  WhatsApp Cloud Bot  +  Live Counter Dashboard (Streamlit)  +  Render FastAPI Gateway"
    p5.font.size = Pt(12)
    p5.font.color.rgb = ACCENT_EMERALD
    p5.font.name = "Segoe UI"

    # ==========================================
    # SLIDE 2: BUSINESS CONTEXT & BOTTLENECK
    # ==========================================
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s2)
    add_header(s2, "Target Enterprise & Daily Operational Bottlenecks")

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
        ("Location:", "BH-5 Boys Hostel, LPU Campus, Phagwara"),
        ("Clientele:", "3,000 campus students (BH-5 hostel residents)"),
        ("Capacity:", "2 Active Chair Stations (Station 1 & Station 2)"),
        ("Timings:", "Open daily 09:00 AM – 09:00 PM (12 hours)"),
        ("Services:", "16 Standard Services (Haircut ₹100, Beard Trim ₹50, Combo ₹140, Facials, Spas)")
    ]
    for lbl, val in items1:
        p = tf.add_paragraph()
        p.text = f"• {lbl} {val}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # Card 2: Pain Points
    add_card(s2, Inches(4.84), c_top, col_w, c_h)
    tb = s2.shapes.add_textbox(Inches(5.04), c_top + Inches(0.2), col_w - Inches(0.4), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "⚠️ Operational Bottlenecks"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = ACCENT_ROSE
    p.space_after = Pt(14)

    items2 = [
        "Haircut Interruptions: Barbers had to drop scissors 30+ times daily to answer repetitive calls asking rates or queue status.",
        "After-Hours Lost Bookings: Inquiries between 9 PM and 9 AM were completely unanswered, causing students to walk to outside salons.",
        "Double-Booking Collisions: Manual paper registers led to chair double-booking during peak evening rush.",
        "Rate Uncertainty: Students constantly called asking for price lists before deciding on haircuts or grooming.",
        "Queue Frustration: Students walked in without knowing current queue wait times."
    ]
    for it in items2:
        p = tf.add_paragraph()
        p.text = f"• {it}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # Card 3: Solution
    add_card(s2, Inches(8.88), c_top, col_w, c_h)
    tb = s2.shapes.add_textbox(Inches(9.08), c_top + Inches(0.2), col_w - Inches(0.4), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "💡 Proposed Solution"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = ACCENT_EMERALD
    p.space_after = Pt(14)

    items3 = [
        "Zero Friction: Direct WhatsApp chatbot (students already have WhatsApp, no app download needed).",
        "24/7 Autonomous Cloud Execution: Runs continuously on cloud (Render + Streamlit) without requiring a laptop.",
        "Zero Infrastructure Cost: 100% free-tier architecture (₹0.00 cloud hosting bill).",
        "Strict Conflict Prevention: Prevents double-booking collisions with mathematical interval checks.",
        "Live Counter Dashboard: Receptionists seat clients, view queue, and monitor daily revenue in real time."
    ]
    for it in items3:
        p = tf.add_paragraph()
        p.text = f"• {it}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # ==========================================
    # SLIDE 3: CLARIFYING APPROACH 1 & APPROACH 2
    # ==========================================
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s3)
    add_header(s3, "Clarifying the Dual AI Approaches (INT428 Mandate)")

    card_w2 = Inches(5.6)
    c_top2 = Inches(1.8)
    c_h2 = Inches(5.1)

    # Approach 1 Card
    add_card(s3, Inches(0.8), c_top2, card_w2, c_h2)
    tb = s3.shapes.add_textbox(Inches(1.05), c_top2 + Inches(0.2), card_w2 - Inches(0.5), c_h2 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "Approach 1: Rule-Based FSM Slot Filler"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = ACCENT_SKY
    p.space_after = Pt(12)

    a1_bullets = [
        "Core Concept: A deterministic Finite State Machine (FSM) paired with Regular Expressions for slot filling.",
        "State Progression: `START` ➔ `AWAITING_SERVICE` ➔ `AWAITING_DATE` ➔ `AWAITING_TIME` ➔ `AWAITING_NAME` ➔ `CONFIRMED`.",
        "Slot Parsing: Regex extracts service codes (`S1`-`S16`), dates (`today`, `tomorrow`), time slots (`10.30`, `10:30`, `4pm`), and 10-digit mobile numbers.",
        "Key Strength: 100% deterministic precision on structured transactional steps with ultra-fast latency (1.70 ms).",
        "Key Weakness: Extremely brittle on paraphrased inquiries, typos, or conversational chit-chat (baseline accuracy: 56.7%)."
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
    p.text = "Approach 2: Dense Semantic Vector Retrieval"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = ACCENT_PURPLE
    p.space_after = Pt(12)

    a2_bullets = [
        "Core Concept: Dense semantic embeddings using `sentence-transformers/all-MiniLM-L6-v2` (384-dimensional vector space).",
        "Vector Cosine Matching: Matches user natural language queries against pre-indexed knowledge base of 30+ salon FAQs and service descriptions.",
        "Confidence Routing: Threshold $\\tau \\ge 0.55$ triggers confident semantic answers for questions about timings, pricing, and salon rules.",
        "Key Strength: Understands informal phrasing, student slang, and varied synonyms (e.g., 'shut down at night' ➔ closing time).",
        "Key Weakness: Stateless; cannot carry multi-turn memory or track sequential booking slots (baseline accuracy: 76.7%)."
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
    add_header(s4, "Proposed Solution: Production Hybrid Architecture")

    # Top Flow banner
    add_card(s4, Inches(0.8), Inches(1.8), Inches(11.733), Inches(1.5), bg_color=CARD_BG, border_color=ACCENT_AMBER)
    tb = s4.shapes.add_textbox(Inches(1.0), Inches(1.9), Inches(11.333), Inches(1.3))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "⚡ Hybrid Decision Engine Architecture"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_AMBER
    p.space_after = Pt(6)

    p_flow = tf.add_paragraph()
    p_flow.text = "Inbound Message ➔ Scope Guardrail Check ➔ If Active Booking: FSM Slot Filler ➔ Else If Semantic Match (≥ 0.55): Knowledge Retrieval ➔ Fallback: Human Staff Handover"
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
    p.text = "🎯 Realistic 93.3% Accuracy"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_EMERALD
    p.space_after = Pt(8)
    p2 = tf.add_paragraph()
    p2.text = "Achieves 93.3% success (28/30 benchmark queries). The 2 remaining complex edge cases gracefully escalate to the counter staff handover desk rather than failing or hallucinating."
    p2.font.size = Pt(12)
    p2.font.color.rgb = TEXT_MUTED

    # Benefit 2
    add_card(s4, Inches(4.84), sub_top, sub_w, sub_h)
    tb = s4.shapes.add_textbox(Inches(5.04), sub_top + Inches(0.2), sub_w - Inches(0.4), sub_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "⚡ Sub-10ms Latency (9.01 ms)"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_SKY
    p.space_after = Pt(8)
    p2 = tf.add_paragraph()
    p2.text = "Average response time is 9.01 milliseconds on CPU. Delivers immediate sub-second replies on WhatsApp, preventing user drop-off during peak rush."
    p2.font.size = Pt(12)
    p2.font.color.rgb = TEXT_MUTED

    # Benefit 3
    add_card(s4, Inches(8.88), sub_top, sub_w, sub_h)
    tb = s4.shapes.add_textbox(Inches(9.08), sub_top + Inches(0.2), sub_w - Inches(0.4), sub_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🛡️ 0.0% Hallucination Rate"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_AMBER
    p.space_after = Pt(8)
    p2 = tf.add_paragraph()
    p2.text = "Strictly grounded in verified SQLite relational tables and JSON catalog. Never fabricates prices, fake available chairs, or non-existent discount schemes."
    p2.font.size = Pt(12)
    p2.font.color.rgb = TEXT_MUTED

    # ==========================================
    # SLIDE 5: SYSTEM ARCHITECTURE & DATA FLOW
    # ==========================================
    s5 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s5)
    add_header(s5, "End-to-End Cloud System Architecture & Pipeline")

    blk_w = Inches(2.7)
    blk_h = Inches(5.1)
    b_top = Inches(1.8)

    blocks = [
        ("📱 WhatsApp Interface", ACCENT_EMERALD, [
            "Customer WhatsApp app",
            "Natural text communication",
            "Multi-device pairing (`/pair`)",
            "Twilio / Neonize Webhook",
            "Instant booking confirmations",
            "Automated visit receipts and cancellation notices"
        ]),
        ("☁️ Cloud Gateway (Render)", ACCENT_SKY, [
            "FastAPI 24/7 web service",
            "Python 3.12 runtime",
            "Persistent PostgreSQL (`salon-db`)",
            "Uvicorn async worker",
            "Hybrid AI decision router",
            "Zero laptop dependency (runs 24/7)"
        ]),
        ("🗄️ Database & Logic Engine", ACCENT_AMBER, [
            "Interval conflict check:",
            "  (start1 < end2 AND end1 > start2)",
            "Dynamic 2-station load balance",
            "IST (UTC+5:30) date sync",
            "Past date & time rejection",
            "DPDP Act PII phone masking"
        ]),
        ("💻 Operations Dashboard", ACCENT_PURPLE, [
            "Streamlit Cloud counter portal",
            "5-second auto-refresh fragment",
            "Quick Walk-In booking tool",
            "Station 1 & 2 live monitor",
            "Direct queue dispatch (`🪑 Stn 1`, `🪑 Stn 2`)",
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
    add_header(s6, "Core Operational Features & Innovations")

    f_w = Inches(5.6)
    f_h = Inches(2.4)

    features = [
        ("🪑 Dynamic Dual-Station Seating & Dispatch", Inches(0.8), Inches(1.8), ACCENT_AMBER, [
            "Station Capacity: Station 1 & Station 2 (strictly professional station labels).",
            "Fair Alternating Balancing: Allocates bookings evenly across stations based on daily load.",
            "Independent Counter Dispatch: Seating handled directly from the live Queue table with one-click `🪑 Stn 1` and `🪑 Stn 2`."
        ]),
        ("⏰ Colloquial Time & Dot Notation Parser", Inches(6.9), Inches(1.8), ACCENT_SKY, [
            "Supports dot notation commonly typed by students on WhatsApp: `10.30`, `11.00`, `4.30 pm`.",
            "Handles colloquial date & time: `tomorrow`, `today`, `kal`, `4pm`, `10:30 am`.",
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
    # SLIDE 7: RESPONSIBLE AI & SCOPE GUARDRAILS (NO MEDICAL)
    # ==========================================
    s7 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s7)
    add_header(s7, "Responsible AI, Privacy & Operational Guardrails")

    g_w = Inches(3.64)
    g_top = Inches(1.8)
    g_h = Inches(5.1)

    # Guardrail 1: Scope Boundaries
    add_card(s7, Inches(0.8), g_top, g_w, g_h)
    tb = s7.shapes.add_textbox(Inches(1.0), g_top + Inches(0.2), g_w - Inches(0.4), g_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🎯 Scope & Domain Boundaries"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ACCENT_ROSE
    p.space_after = Pt(12)
    b_scope = [
        "Strict Domain Guardrails: Chatbot specializes strictly in salon operations, haircuts, grooming rates, and appointments.",
        "Out-of-Scope Filtering: Refuses non-salon queries (e.g., general campus academic queries, exam dates, hostel mess queries).",
        "Polite Redirection: 'I am the Razors-n-scissors salon assistant. I can help you with grooming services, rate cards, and chair reservations.'",
        "Price Integrity: Rejects unauthorized price negotiations or hallucinated discounts."
    ]
    for b in b_scope:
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
        "PII Protection: Complies with India's Digital Personal Data Protection (DPDP) Act.",
        "Phone Number Masking: Customer contact numbers are masked in public logs (`+91 98765-XXXXX`).",
        "Zero Cloud Data Leaks: Student chat conversations are kept in private local SQLite / secure PostgreSQL storage.",
        "Stylist Privacy: Zero personal barber names exposed; sanitized to 'Station 1' and 'Station 2'."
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
        "Human-in-the-Loop: Complex or sensitive queries ('custom group package', 'talk to staff') trigger immediate handover.",
        "Counter Notification: Flags inquiries instantly in the '🚨 Staff Handover Requests' queue on the Streamlit dashboard.",
        "Grievance Ticket Desk: Negative customer reviews generate tracked tickets with severity levels (Low, Medium, High).",
        "Counter Resolution: Receptionists resolve tickets with resolution notes directly from the portal."
    ]
    for b in b_hand:
        p = tf.add_paragraph()
        p.text = f"• {b}"
        p.font.size = Pt(11.5)
        p.font.color.rgb = TEXT_MUTED
        p.space_after = Pt(8)

    # ==========================================
    # SLIDE 8: EXPERIMENTAL BENCHMARKS (93.3% HYBRID)
    # ==========================================
    s8 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s8)
    add_header(s8, "INT428 Comparative Benchmark: Approach 1 vs 2 vs Hybrid")

    m_w = Inches(3.64)
    m_h = Inches(1.3)

    metrics_data = [
        ("Approach 1 (Rule FSM)", "56.7%", "1.70 ms avg latency", ACCENT_SKY),
        ("Approach 2 (Semantic)", "76.7%", "8.28 ms avg latency", ACCENT_PURPLE),
        ("Proposed Hybrid AI", "93.3%", "9.01 ms avg latency", ACCENT_EMERALD)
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
        ("Out-of-Scope & Guardrails", "4 Queries", "50.0% (2/4)", "75.0% (3/4)", "100.0% (4/4)")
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
        "Comparative AI Benchmark: Implemented and evaluated Approach 1 (Rule-Based FSM, 56.7%) vs Approach 2 (Dense Semantic Vectors, 76.7%) vs Proposed Hybrid (93.3%).",
        "Practical Hybrid Architecture: Combines FSM stateful slot-filling with semantic vector embeddings at sub-10ms latency (9.01 ms).",
        "Zero-Cost Cloud Deployment: Fully deployed on Render and Streamlit Cloud at ₹0.00 infrastructure cost.",
        "Real Business Field Impact: Solved active haircut phone interruptions for Razors-n-scissors (BH-5), serving a campus community of 3,000 students (Score: 4.96/5.0).",
        "Responsible AI Principles: Grounded in SQLite tables (zero hallucination), DPDP PII protection, and human staff handover desk."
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
