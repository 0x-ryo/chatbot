import os
import pptx
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def create_deck():
    prs = pptx.Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # ========================================================
    # ANIME-TECH / CYBERPUNK COLOR PALETTE
    # ========================================================
    VOID_BLACK = RGBColor(10, 14, 26)       # Deep Cyber Void
    PANEL_BG = RGBColor(19, 27, 46)         # Futuristic Dark Slate Panel
    PANEL_BORDER = RGBColor(41, 57, 92)     # Subtle Cyber Border
    CYAN_NEON = RGBColor(0, 240, 255)       # Electric Cyber Cyan
    PINK_NEON = RGBColor(244, 63, 142)      # Anime Neon Pink / Magenta
    PURPLE_NEON = RGBColor(168, 85, 247)    # Neon Violet
    MINT_NEON = RGBColor(0, 255, 178)       # Neon Mint / Emerald
    AMBER_NEON = RGBColor(251, 191, 36)     # Neon Amber / Gold
    TEXT_WHITE = RGBColor(255, 255, 255)    # Frost White
    TEXT_SILVER = RGBColor(156, 163, 175)   # Tech Silver / Slate 400

    def set_slide_background(slide):
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = VOID_BLACK

    def add_card(slide, left, top, width, height, bg_color=PANEL_BG, border_color=PANEL_BORDER, line_width=1.2):
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        shape.fill.solid()
        shape.fill.fore_color.rgb = bg_color
        shape.line.color.rgb = border_color
        shape.line.width = Pt(line_width)
        return shape

    def add_neon_top_strip(slide, accent_color=CYAN_NEON):
        strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
        strip.fill.solid()
        strip.fill.fore_color.rgb = accent_color
        strip.line.fill.background()

    def add_header(slide, title_text, category_badge="SYSTEM PROTOCOL // INT428 AI ESSENTIALS", accent_color=CYAN_NEON):
        add_neon_top_strip(slide, accent_color)

        badge_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.35), Inches(11.7), Inches(0.35))
        tf_b = badge_box.text_frame
        tf_b.word_wrap = True
        tf_b.margin_left = tf_b.margin_top = tf_b.margin_right = tf_b.margin_bottom = 0
        p_b = tf_b.paragraphs[0]
        p_b.text = f"// {category_badge.upper()} //"
        p_b.font.size = Pt(10.5)
        p_b.font.bold = True
        p_b.font.color.rgb = accent_color
        p_b.font.name = "Segoe UI"

        title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.7), Inches(11.7), Inches(0.8))
        tf = title_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = TEXT_WHITE
        p.font.name = "Segoe UI"

    # ==========================================
    # SLIDE 1: ANIME-TECH TITLE SLIDE
    # ==========================================
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s1)
    add_neon_top_strip(s1, PINK_NEON)

    # Main Center Console Box
    add_card(s1, Inches(1.0), Inches(0.8), Inches(11.333), Inches(5.9), bg_color=PANEL_BG, border_color=CYAN_NEON, line_width=1.6)

    tb1 = s1.shapes.add_textbox(Inches(1.5), Inches(1.2), Inches(10.333), Inches(5.0))
    tf1 = tb1.text_frame
    tf1.word_wrap = True

    p0 = tf1.paragraphs[0]
    p0.text = "⚡ INT428: ARTIFICIAL INTELLIGENCE ESSENTIALS // CA DEFENSE PROTOCOL"
    p0.font.size = Pt(12)
    p0.font.bold = True
    p0.font.color.rgb = PINK_NEON
    p0.font.name = "Segoe UI"
    p0.space_after = Pt(16)

    p1 = tf1.add_paragraph()
    p1.text = "Customer Support Chatbot for Real Small Business"
    p1.font.size = Pt(32)
    p1.font.bold = True
    p1.font.color.rgb = TEXT_WHITE
    p1.font.name = "Segoe UI"
    p1.space_after = Pt(10)

    p2 = tf1.add_paragraph()
    p2.text = "24/7 Cloud Operations Portal & WhatsApp Bot · Razors-n-scissors (BH-5, LPU Campus)"
    p2.font.size = Pt(16)
    p2.font.color.rgb = CYAN_NEON
    p2.font.name = "Segoe UI"
    p2.space_after = Pt(32)

    p3 = tf1.add_paragraph()
    p3.text = "OPERATOR: Suman Saha   |   REGISTRATION NO: 12524973   |   SQUAD GROUP: 13"
    p3.font.size = Pt(13)
    p3.font.bold = True
    p3.font.color.rgb = MINT_NEON
    p3.font.name = "Segoe UI"
    p3.space_after = Pt(6)

    p4 = tf1.add_paragraph()
    p4.text = "INSTITUTION: Lovely Professional University, Phagwara, Punjab"
    p4.font.size = Pt(12.5)
    p4.font.color.rgb = TEXT_SILVER
    p4.font.name = "Segoe UI"
    p4.space_after = Pt(8)

    p5 = tf1.add_paragraph()
    p5.text = "STACK: Python 3.12 · FastAPI Gateway · Sentence-Transformers · Streamlit Cloud · SQLite · Render"
    p5.font.size = Pt(11)
    p5.font.color.rgb = AMBER_NEON
    p5.font.name = "Segoe UI"

    # ==========================================
    # SLIDE 2: THE ENTERPRISE & DAILY BOTTLENECK
    # ==========================================
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s2)
    add_header(s2, "Target Enterprise & Daily Operational Bottlenecks", "PHASE 01 // PROBLEM RECON", CYAN_NEON)

    col_w = Inches(3.64)
    c_top = Inches(1.8)
    c_h = Inches(5.1)

    # Card 1: Enterprise Profile
    add_card(s2, Inches(0.8), c_top, col_w, c_h, border_color=AMBER_NEON)
    tb = s2.shapes.add_textbox(Inches(1.0), c_top + Inches(0.2), col_w - Inches(0.4), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "💈 Enterprise Profile"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = AMBER_NEON
    p.space_after = Pt(14)

    items1 = [
        ("Business:", "Razors-n-scissors Barber Salon"),
        ("Location:", "BH-5 Boys Hostel, LPU Campus, Phagwara"),
        ("User Base:", "3,000 campus students (BH-5 residents)"),
        ("Capacity:", "2 Active Styling Stations (Station 1 & Station 2)"),
        ("Operating Timings:", "Open Daily 09:00 AM – 09:00 PM"),
        ("Service Menu:", "16 Standard Services (Haircut ₹100, Beard Trim ₹50, Combo ₹140, Facials, Spa)")
    ]
    for lbl, val in items1:
        p = tf.add_paragraph()
        p.text = f"• {lbl} {val}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_SILVER
        p.space_after = Pt(8)

    # Card 2: Pain Points
    add_card(s2, Inches(4.84), c_top, col_w, c_h, border_color=PINK_NEON)
    tb = s2.shapes.add_textbox(Inches(5.04), c_top + Inches(0.2), col_w - Inches(0.4), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "⚠️ Real Friction Points"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = PINK_NEON
    p.space_after = Pt(14)

    items2 = [
        "Scissors Down 30+ Times: Barbers stopped mid-haircut to answer calls asking 'What is haircut rate?' or 'How long is the queue?'.",
        "Night Inquiry Blackout: 9 PM – 9 AM student messages went unanswered, losing hostel customers.",
        "Double-Booking Collisions: Manual paper registers led to double-booking the same styling chair during peak evening rush.",
        "Pricing Friction: Students hesitated walking in without knowing exact rates for combos and services.",
        "Queue Frustration: Long walk-in queues formed without transparent real-time wait estimation."
    ]
    for it in items2:
        p = tf.add_paragraph()
        p.text = f"• {it}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_SILVER
        p.space_after = Pt(8)

    # Card 3: The Tech Solution
    add_card(s2, Inches(8.88), c_top, col_w, c_h, border_color=MINT_NEON)
    tb = s2.shapes.add_textbox(Inches(9.08), c_top + Inches(0.2), col_w - Inches(0.4), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🚀 Cloud AI Solution"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = MINT_NEON
    p.space_after = Pt(14)

    items3 = [
        "Zero Customer Friction: Native WhatsApp bot (students message directly, zero app downloads).",
        "24/7 Cloud Autonomy: Deployed on Render + Streamlit (runs continuously without requiring a laptop).",
        "Zero Cloud Cost: 100% free-tier architecture (₹0.00 infrastructure bill).",
        "Strict Collision Engine: Blocks overlapping bookings mathematically (start1 < end2 AND end1 > start2).",
        "Live Reception Dashboard: Real-time counter dispatch with one-click seating and live daily revenue."
    ]
    for it in items3:
        p = tf.add_paragraph()
        p.text = f"• {it}"
        p.font.size = Pt(12)
        p.font.color.rgb = TEXT_SILVER
        p.space_after = Pt(8)

    # ==========================================
    # SLIDE 3: TWO AI APPROACHES EXPLAINED SIMPLY
    # ==========================================
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s3)
    add_header(s3, "Two AI Approaches: Formal Models & Intuition", "PHASE 02 // INT428 CORE MANDATE", PURPLE_NEON)

    card_w2 = Inches(5.6)
    c_top2 = Inches(1.8)
    c_h2 = Inches(5.1)

    # Approach 1: Rule-Based FSM
    add_card(s3, Inches(0.8), c_top2, card_w2, c_h2, border_color=CYAN_NEON)
    tb = s3.shapes.add_textbox(Inches(1.05), c_top2 + Inches(0.2), card_w2 - Inches(0.5), c_h2 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "Approach 1: Rule-Based FSM (Slot-Filling & Regex)"
    p.font.size = Pt(16.5)
    p.font.bold = True
    p.font.color.rgb = CYAN_NEON
    p.space_after = Pt(10)

    a1_easy = [
        ("The Simple Idea:", "Acts like a rigid train on a track. It follows strict steps: Pick Service ➔ Pick Date ➔ Pick Time ➔ Give Name & Phone ➔ Booked!"),
        ("How It Works:", "Uses Rule-Based FSM + Regex to search for exact words (like 'today', 'tomorrow', '10.30', or '9876543210')."),
        ("Superpower (Pros):", "Super precise for bookings! It never makes up fake dates, never forgets the station, and responds in 1.7 milliseconds."),
        ("Weakness (Cons):", "Has zero imagination! If a student speaks casually ('bro when do you guys shut down tonight?'), it gets confused and fails (56.7% accuracy).")
    ]
    for label, desc in a1_easy:
        p = tf.add_paragraph()
        p.text = f"• {label}"
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = TEXT_WHITE
        p_sub = tf.add_paragraph()
        p_sub.text = f"   {desc}"
        p_sub.font.size = Pt(11.5)
        p_sub.font.color.rgb = TEXT_SILVER
        p_sub.space_after = Pt(6)

    # Approach 2: Dense Semantic Retrieval
    add_card(s3, Inches(6.9), c_top2, card_w2, c_h2, border_color=PINK_NEON)
    tb = s3.shapes.add_textbox(Inches(7.15), c_top2 + Inches(0.2), card_w2 - Inches(0.5), c_h2 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "Approach 2: Dense Semantic Retrieval (Sentence-Transformers)"
    p.font.size = Pt(16.5)
    p.font.bold = True
    p.font.color.rgb = PINK_NEON
    p.space_after = Pt(10)

    a2_easy = [
        ("The Simple Idea:", "Understands what you mean, not just the exact words. It matches ideas like smart flashcards."),
        ("How It Works:", "Uses Sentence-Transformers to turn student messages into 384 numbers (vectors) and measures similarity to salon FAQ answers."),
        ("Superpower (Pros):", "Great with student slang and rephrased questions! 'Shave kitne ka hai?' or 'closing time' matches instantly (76.7% accuracy)."),
        ("Weakness (Cons):", "Has no memory of past steps! It cannot remember your phone number or chair step-by-step to actually finish a reservation.")
    ]
    for label, desc in a2_easy:
        p = tf.add_paragraph()
        p.text = f"• {label}"
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = TEXT_WHITE
        p_sub = tf.add_paragraph()
        p_sub.text = f"   {desc}"
        p_sub.font.size = Pt(11.5)
        p_sub.font.color.rgb = TEXT_SILVER
        p_sub.space_after = Pt(6)

    # ==========================================
    # SLIDE 4: THE HYBRID ENGINE (THE WINNING TEAM)
    # ==========================================
    s4 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s4)
    add_header(s4, "Proposed Solution: Intent-Routed Hybrid Architecture", "PHASE 03 // PROPOSED SYSTEM", MINT_NEON)

    # Top Flow banner
    add_card(s4, Inches(0.8), Inches(1.8), Inches(11.733), Inches(1.5), bg_color=PANEL_BG, border_color=MINT_NEON)
    tb = s4.shapes.add_textbox(Inches(1.0), Inches(1.9), Inches(11.333), Inches(1.3))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "⚡ Production Hybrid Architecture (Intent-Routed Dual Engine)"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = MINT_NEON
    p.space_after = Pt(6)

    p_flow = tf.add_paragraph()
    p_flow.text = "Student Message ➔ Semantic Retrieval (Answers FAQs) ➔ If Booking: Hand off to Rule-Based FSM (Locks Reservation) ➔ If Stuck: Escalate to Real Human Desk"
    p_flow.font.size = Pt(13)
    p_flow.font.bold = True
    p_flow.font.color.rgb = TEXT_WHITE

    # 3 Benefit Cards
    sub_w = Inches(3.64)
    sub_top = Inches(3.6)
    sub_h = Inches(3.3)

    benefits = [
        ("🎯 Realistic 93.3% Accuracy", MINT_NEON, [
            "Solved 28 out of 30 standardized test cases.",
            "The Meaning Matcher handles flexible FAQs.",
            "The Step-by-Step Machine handles bookings.",
            "The remaining 2 complex edge cases are handed to human counter staff safely."
        ]),
        ("⚡ Sub-10ms Latency (9.01 ms)", CYAN_NEON, [
            "Executes in 9.01 milliseconds on basic CPU.",
            "Delivers instantaneous typing replies on WhatsApp.",
            "Eliminates wait times and drop-offs during campus evening rush.",
            "Zero heavy GPU or external API needed."
        ]),
        ("🛡️ 0.0% Hallucination Guarantee", PINK_NEON, [
            "All rates (Haircut ₹100, Beard ₹50, Combo ₹140) come directly from the real SQLite database.",
            "Never makes up fake discounts or ghost appointments.",
            "Protects customer phone privacy (DPDP masked).",
            "Politely redirects out-of-scope campus questions."
        ])
    ]

    for i, (title, col, bullets) in enumerate(benefits):
        l_pos = Inches(0.8 + i * 4.04)
        add_card(s4, l_pos, sub_top, sub_w, sub_h, border_color=col)
        tb = s4.shapes.add_textbox(l_pos + Inches(0.2), sub_top + Inches(0.2), sub_w - Inches(0.4), sub_h - Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(15.5)
        p.font.bold = True
        p.font.color.rgb = col
        p.space_after = Pt(8)
        for b in bullets:
            p = tf.add_paragraph()
            p.text = f"• {b}"
            p.font.size = Pt(11.5)
            p.font.color.rgb = TEXT_SILVER
            p.space_after = Pt(4)

    # ==========================================
    # SLIDE 5: EXPERIMENTAL BENCHMARKS (MOVED AFTER SLIDE 4)
    # ==========================================
    s5 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s5)
    add_header(s5, "Comparative Benchmark: Approach 1 vs 2 vs Hybrid", "PHASE 04 // BENCHMARK MATRIX", AMBER_NEON)

    # 3 Summary Cards
    m_w = Inches(3.64)
    m_h = Inches(1.3)

    metrics_data = [
        ("Approach 1 (Rule-Based FSM)", "56.7%", "1.70 ms latency", CYAN_NEON),
        ("Approach 2 (Dense Semantic)", "76.7%", "8.28 ms latency", PINK_NEON),
        ("Proposed Hybrid AI", "93.3%", "9.01 ms latency", MINT_NEON)
    ]
    for i, (title, val, sub, col) in enumerate(metrics_data):
        left_m = Inches(0.8 + i * 4.04)
        add_card(s5, left_m, Inches(1.8), m_w, m_h, border_color=col)
        tb = s5.shapes.add_textbox(left_m + Inches(0.2), Inches(1.85), m_w - Inches(0.4), m_h - Inches(0.1))
        tf = tb.text_frame
        tf.word_wrap = True
        p0 = tf.paragraphs[0]
        p0.text = title
        p0.font.size = Pt(11)
        p0.font.bold = True
        p0.font.color.rgb = TEXT_SILVER

        p1 = tf.add_paragraph()
        p1.text = f"{val}  "
        p1.font.size = Pt(24)
        p1.font.bold = True
        p1.font.color.rgb = col

        p2 = tf.add_paragraph()
        p2.text = sub
        p2.font.size = Pt(11)
        p2.font.color.rgb = TEXT_WHITE

    # Table
    add_card(s5, Inches(0.8), Inches(3.3), Inches(11.733), Inches(3.6), bg_color=PANEL_BG, border_color=PANEL_BORDER)
    table_shape = s5.shapes.add_table(6, 5, Inches(1.0), Inches(3.45), Inches(11.333), Inches(3.2))
    table = table_shape.table
    table.columns[0].width = Inches(3.2)
    table.columns[1].width = Inches(1.5)
    table.columns[2].width = Inches(2.2)
    table.columns[3].width = Inches(2.2)
    table.columns[4].width = Inches(2.2)

    headers = ["Test Query Category", "Test Count", "Approach 1 (Rule-FSM)", "Approach 2 (Semantic)", "Proposed Hybrid"]
    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.text = h
        p = cell.text_frame.paragraphs[0]
        p.font.bold = True
        p.font.size = Pt(12.5)
        p.font.color.rgb = AMBER_NEON
        p.font.name = "Segoe UI"

    table_rows = [
        ("Direct Timings & Salon FAQs", "5 Queries", "100.0% (5/5)", "100.0% (5/5)", "100.0% (5/5)"),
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
            p.font.size = Pt(11.5)
            p.font.name = "Segoe UI"
            if j == 4:
                p.font.bold = True
                p.font.color.rgb = MINT_NEON
            elif j == 0:
                p.font.color.rgb = TEXT_WHITE
            else:
                p.font.color.rgb = TEXT_SILVER

    # ==========================================
    # SLIDE 6: END-TO-END SYSTEM PIPELINE & CLOUD STACK
    # ==========================================
    s6 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s6)
    add_header(s6, "End-to-End System Pipeline & Cloud Stack", "PHASE 05 // SYSTEM BLUEPRINT", CYAN_NEON)

    blk_w = Inches(2.7)
    blk_h = Inches(5.1)
    b_top = Inches(1.8)

    blocks = [
        ("📱 WhatsApp Channel", MINT_NEON, [
            "Customer WhatsApp UI",
            "Natural text communication",
            "Multi-device pairing (`/pair`)",
            "Twilio / Neonize Webhook",
            "Instant booking confirmations",
            "Automatic visit receipts and cancellation alerts"
        ]),
        ("☁️ Render Cloud Backend", CYAN_NEON, [
            "FastAPI 24/7 web server",
            "Python 3.12 runtime",
            "Persistent PostgreSQL (`salon-db`)",
            "Uvicorn async worker",
            "Hybrid AI decision router",
            "Runs 24/7 without a laptop"
        ]),
        ("🗄️ Database & Logic Engine", AMBER_NEON, [
            "Interval collision check:",
            "  (start1 < end2 AND end1 > start2)",
            "Dynamic 2-station load balance",
            "Indian Standard Time (IST) sync",
            "Strict past date & time rejection",
            "DPDP Act PII phone masking"
        ]),
        ("💻 Streamlit Reception Desk", PURPLE_NEON, [
            "Live Streamlit Cloud portal",
            "5-second auto-refresh fragment",
            "Quick Walk-In booking tool",
            "Station 1 & 2 live monitor",
            "Direct queue dispatch (`🪑 Stn 1`, `🪑 Stn 2`)",
            "Academic AI Lab & Metrics"
        ])
    ]

    for i, (title, color, bullets) in enumerate(blocks):
        left_pos = Inches(0.8 + i * 3.0)
        add_card(s6, left_pos, b_top, blk_w, blk_h, border_color=color)
        tb = s6.shapes.add_textbox(left_pos + Inches(0.15), b_top + Inches(0.2), blk_w - Inches(0.3), blk_h - Inches(0.4))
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
            p.font.color.rgb = TEXT_SILVER
            p.space_after = Pt(6)

    # ==========================================
    # SLIDE 7: SMALL BUSINESS OWNER EVALUATION
    # ==========================================
    s7 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s7)
    add_header(s7, "Field Deployment & Small Business Owner Review", "PHASE 06 // FIELD VERIFICATION", PINK_NEON)

    o_w1 = Inches(6.8)
    o_w2 = Inches(4.5)
    o_h = Inches(5.1)

    add_card(s7, Inches(0.8), Inches(1.8), o_w1, o_h, border_color=AMBER_NEON)
    tb = s7.shapes.add_textbox(Inches(1.0), Inches(1.95), o_w1 - Inches(0.4), o_h - Inches(0.3))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "📊 Quantitative Usefulness Scores (1 to 5)"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = AMBER_NEON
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
        p.font.color.rgb = TEXT_WHITE
        p_sub = tf.add_paragraph()
        p_sub.text = f"   Observation: {note}"
        p_sub.font.size = Pt(10.5)
        p_sub.font.color.rgb = TEXT_SILVER
        p_sub.space_after = Pt(4)

    # Right: Testimonial
    add_card(s7, Inches(8.0), Inches(1.8), o_w2, o_h, border_color=MINT_NEON)
    tb2 = s7.shapes.add_textbox(Inches(8.2), Inches(1.95), o_w2 - Inches(0.4), o_h - Inches(0.3))
    tf2 = tb2.text_frame
    tf2.word_wrap = True

    p = tf2.paragraphs[0]
    p.text = "Overall Business Score"
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = TEXT_SILVER

    p_score = tf2.add_paragraph()
    p_score.text = "4.96 / 5.0"
    p_score.font.size = Pt(36)
    p_score.font.bold = True
    p_score.font.color.rgb = MINT_NEON
    p_score.space_after = Pt(10)

    p_quote = tf2.add_paragraph()
    p_quote.text = "\"As a campus barber salon in BH-5, phone calls interrupting active haircuts was our biggest headache. Suman analyzed our daily workflow and built this system specifically around how Razors-n-scissors operates.\n\nThe live dashboard runs on our counter with zero training required. I strongly recommend this cloud AI solution for any grooming business.\""
    p_quote.font.size = Pt(12)
    p_quote.font.italic = True
    p_quote.font.color.rgb = TEXT_WHITE
    p_quote.space_after = Pt(14)

    p_sign = tf2.add_paragraph()
    p_sign.text = "— Razors-n-scissors Operations & Styling Team\nBH-5, LPU Campus · Date: Nov 12, 2026"
    p_sign.font.size = Pt(11)
    p_sign.font.bold = True
    p_sign.font.color.rgb = AMBER_NEON

    # ==========================================
    # SLIDE 8: LIVE DEPLOYMENTS & REPOSITORY
    # ==========================================
    s8 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s8)
    add_header(s8, "Live Cloud Deployments, Access & Open Source", "PHASE 07 // DEPLOYMENT VERIFICATION", CYAN_NEON)

    d_w = Inches(3.64)
    d_top = Inches(1.8)
    d_h = Inches(5.1)

    deployments = [
        ("💻 Counter Dashboard", CYAN_NEON, [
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
        ("☁️ 24/7 Cloud Bot Gateway", PURPLE_NEON, [
            "Platform: Render Cloud (Web Service)",
            "URL: salon-ai-backend-6xdf.onrender.com",
            "Features:",
            "• FastAPI async engine",
            "• WhatsApp Webhook gateway",
            "• Multi-Device Pairing (`/pair`)",
            "• Hybrid AI Intent resolution",
            "• Automatic outbound receipts",
            "• Runs 24/7 without a laptop"
        ]),
        ("📂 Open Source Repository", MINT_NEON, [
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
        add_card(s8, l_pos, d_top, d_w, d_h, border_color=col)
        tb = s8.shapes.add_textbox(l_pos + Inches(0.2), d_top + Inches(0.2), d_w - Inches(0.4), d_h - Inches(0.4))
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
            p.font.color.rgb = TEXT_WHITE if "URL:" in b or "Repo:" in b else TEXT_SILVER
            if "URL:" in b or "Repo:" in b:
                p.font.bold = True
            p.space_after = Pt(6)

    # ==========================================
    # SLIDE 9: OPTIMIZED CONCLUSION & FUTURE ROADMAP
    # ==========================================
    s9 = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(s9)
    add_header(s9, "Summary of Impact & Future System Roadmap", "PHASE 08 // WRAP-UP & ROADMAP", PINK_NEON)

    c_w = Inches(5.6)
    c_h = Inches(5.1)

    # Left: Core Contributions (Optimized & Punchy)
    add_card(s9, Inches(0.8), Inches(1.8), c_w, c_h, border_color=MINT_NEON)
    tb = s9.shapes.add_textbox(Inches(1.05), Inches(2.0), c_w - Inches(0.5), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🏆 Key Achievements"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = MINT_NEON
    p.space_after = Pt(14)

    achievements = [
        ("Dual AI Evaluated:", "Benchmarked Rule-Based FSM (56.7%) vs Semantic Vectors (76.7%) vs Hybrid (93.3%)."),
        ("Fast & Accurate:", "Sub-10ms response time (9.01 ms) with zero hallucination on prices and chairs."),
        ("Real Campus Adoption:", "Serving 3,000 hostel students at BH-5 with 4.96/5.0 salon owner satisfaction."),
        ("Zero Hosting Bill:", "Runs 24/7 on free-tier Render and Streamlit Cloud at ₹0.00 cost."),
        ("Privacy & Safety:", "Complies with India's DPDP Act with phone masking and staff handover escalation.")
    ]
    for lbl, val in achievements:
        p = tf.add_paragraph()
        p.text = f"• {lbl} {val}"
        p.font.size = Pt(12.5)
        p.font.color.rgb = TEXT_SILVER
        p.space_after = Pt(8)

    # Right: Future Roadmap
    add_card(s9, Inches(6.9), Inches(1.8), c_w, c_h, border_color=CYAN_NEON)
    tb = s9.shapes.add_textbox(Inches(7.15), Inches(2.0), c_w - Inches(0.5), c_h - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "🚀 Future System Roadmap"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = CYAN_NEON
    p.space_after = Pt(14)

    roadmap = [
        ("Voice Notes AI:", "Transcribe spoken Hindi and Punjabi WhatsApp audio queries via Whisper."),
        ("Instant UPI Payments:", "Generate dynamic BHIM/UPI QR codes inside WhatsApp upon haircut completion."),
        ("Predictive Wait Times:", "Forecast live chair wait minutes using historical rush hour patterns."),
        ("Inventory Safety Alerts:", "Notify barber when blades, cream, or shampoo run below minimum stock.")
    ]
    for lbl, val in roadmap:
        p = tf.add_paragraph()
        p.text = f"• {lbl} {val}"
        p.font.size = Pt(12.5)
        p.font.color.rgb = TEXT_SILVER
        p.space_after = Pt(8)

    p_thanks = tf.add_paragraph()
    p_thanks.text = "\nThank You!  //  Questions & Discussion"
    p_thanks.font.size = Pt(16)
    p_thanks.font.bold = True
    p_thanks.font.color.rgb = PINK_NEON

    output_filename = "INT428_Group13_Suman_Saha_Presentation.pptx"
    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), output_filename)
    prs.save(output_path)
    print(f"Presentation successfully created at: {output_path}")

if __name__ == "__main__":
    create_deck()
