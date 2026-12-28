from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
IMG_DIR = ROOT / "public" / "images"
OUT_PATH = Path(__file__).resolve().parent / "JEEVAN_PATH_AI_Pitch_Deck.pptx"

# Brand Palette
BG_WARM = RGBColor(0xFA, 0xFA, 0xF7)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
NAVY = RGBColor(0x24, 0x4B, 0x68)
NAVY_SOFT = RGBColor(0xEA, 0xF0, 0xF5)
SAGE = RGBColor(0x8D, 0xAA, 0x91)
SAGE_DARK = RGBColor(0x4F, 0x6F, 0x54)
SAGE_SOFT = RGBColor(0xEE, 0xF4, 0xEF)
CORAL = RGBColor(0xE8, 0x9A, 0x83)
CORAL_DARK = RGBColor(0x9E, 0x53, 0x3D)
CORAL_SOFT = RGBColor(0xFD, 0xF2, 0xEE)
INK = RGBColor(0x25, 0x2B, 0x30)
INK_2 = RGBColor(0x4A, 0x53, 0x5A)
MUTED = RGBColor(0x74, 0x7C, 0x80)
BORDER = RGBColor(0xE8, 0xEA, 0xE6)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rounded_rect(slide, left, top, width, height, fill_color, border_color=None, border_pt=1):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.adjustments[0] = 0.08
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def add_textbox(slide, left, top, width, height, text, font_size=14, bold=False, color=INK, font_name="Inter", align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(2)
    tf.margin_right = Pt(2)
    tf.margin_top = Pt(2)
    tf.margin_bottom = Pt(2)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def add_pill(slide, left, top, width, text, bg_color, text_color):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, Inches(0.36))
    shape.adjustments[0] = 0.5
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg_color
    shape.line.fill.background()
    tf = shape.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Pt(10)
    tf.margin_right = Pt(10)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = "Inter"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = text_color
    return shape


def add_header_footer(slide, eyebrow, title, slide_num, total=7, pill_bg=NAVY_SOFT, pill_fg=NAVY):
    add_pill(slide, Inches(0.65), Inches(0.42), Inches(2.5), eyebrow.upper(), pill_bg, pill_fg)
    add_textbox(slide, Inches(9.8), Inches(0.45), Inches(2.9), Inches(0.35), "JEEVAN PATH AI", font_size=12, bold=True, color=NAVY, font_name="Manrope", align=PP_ALIGN.RIGHT)
    add_textbox(slide, Inches(0.65), Inches(0.88), Inches(11.8), Inches(0.62), title, font_size=28, bold=True, color=INK, font_name="Manrope")

    # Subtle bottom rule + footer
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(6.92), Inches(12.03), Pt(1))
    line.fill.solid()
    line.fill.fore_color.rgb = BORDER
    line.line.fill.background()

    add_textbox(slide, Inches(0.65), Inches(7.0), Inches(8.0), Inches(0.3), "JEEVAN PATH AI  |  Smart Healthcare Navigation Platform", font_size=10, color=MUTED)
    add_textbox(slide, Inches(11.0), Inches(7.0), Inches(1.68), Inches(0.3), f"Slide {slide_num:02d} / {total:02d}", font_size=10, bold=True, color=MUTED, align=PP_ALIGN.RIGHT)


# ==============================================================================
# SLIDE 1: COVER
# ==============================================================================
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, NAVY)

add_pill(s1, Inches(0.7), Inches(0.65), Inches(3.2), "SMART HEALTHCARE PLATFORM", RGBColor(0x34, 0x5D, 0x7C), RGBColor(0xD9, 0xEA, 0xDC))
add_textbox(s1, Inches(0.7), Inches(1.35), Inches(7.0), Inches(0.5), "JEEVAN PATH AI", font_size=20, bold=True, color=SAGE, font_name="Manrope")
add_textbox(s1, Inches(0.7), Inches(1.88), Inches(7.2), Inches(2.1), "Better Healthcare Starts With The Right Choice.", font_size=44, bold=True, color=BG_WARM, font_name="Manrope")
add_textbox(
    s1,
    Inches(0.7),
    Inches(4.05),
    Inches(6.9),
    Inches(1.25),
    "An independent, verified healthcare navigation platform helping patients identify the right medical specialty, compare hospitals transparently, book conflict-free appointments, and consult doctors privately online.",
    font_size=16,
    color=RGBColor(0xDB, 0xE4, 0xEB),
)

pills = ["22 Specialties", "Bilingual Care Guide", "Atomic Booking", "Private WebRTC", "Verified Reviews"]
px = 0.7
for lbl in pills:
    w = 1.65 if len(lbl) < 16 else 2.0
    if px + w > 7.8:
        break
    add_pill(s1, Inches(px), Inches(5.55), Inches(w), lbl, RGBColor(0x31, 0x5A, 0x78), BG_WARM)
    px += w + 0.14

hero_img = IMG_DIR / "hero-doctor-patient-consultation.jpg"
if hero_img.exists():
    frame = add_rounded_rect(s1, Inches(8.15), Inches(0.95), Inches(4.5), Inches(5.45), WHITE)
    s1.shapes.add_picture(str(hero_img), Inches(8.25), Inches(1.05), width=Inches(4.3), height=Inches(5.25))

add_textbox(s1, Inches(0.7), Inches(6.95), Inches(8.0), Inches(0.32), "Hackathon Pitch Deck  |  Built on Clinical Honesty, Security & Real-World Usability", font_size=10.5, color=RGBColor(0xA9, 0xBC, 0xCA))
add_textbox(s1, Inches(11.1), Inches(6.95), Inches(1.55), Inches(0.32), "Slide 01 / 07", font_size=10.5, bold=True, color=RGBColor(0xA9, 0xBC, 0xCA), align=PP_ALIGN.RIGHT)


# ==============================================================================
# SLIDE 2: PROBLEM STATEMENT
# ==============================================================================
s2 = prs.slides.add_slide(BLANK)
set_bg(s2, BG_WARM)
add_header_footer(s2, "Problem Statement", "Why Healthcare Navigation Fails Patients Today", 2, pill_bg=CORAL_SOFT, pill_fg=CORAL_DARK)

problems = [
    ("1. Fake Reviews & Paid Rankings", "Directories routinely display default 5-star scores, synthetic testimonials, and sponsored placements instead of verified clinical quality.", True),
    ("2. Specialty Confusion", "Everyday patients — especially Hindi speakers — often do not know whether symptoms require a General Physician, Cardiologist, Orthopedist, or ER.", True),
    ("3. Fragmented Care Journey", "Hospital search, facility checks (ICU, Emergency, MRI/CT), doctor credentials, booking, and telehealth are scattered across disconnected apps.", True),
    ("4. Double-Booking & Fake Slots", "Guessed or static appointment slots cause booking collisions, unconfirmed schedules, and wasted travel for patients.", False),
    ("5. Weak Telehealth Privacy", "Unauthenticated call links and unclear recording policies undermine patient trust during sensitive consultations.", False),
    ("6. Unverified Provider Claims", "Without strict role-based access control and audit trails, unverified accounts can misrepresent credentials or hospital status.", False),
]

for idx, (heading, desc, highlight) in enumerate(problems):
    col = idx % 3
    row = idx // 3
    x = Inches(0.65 + col * 4.1)
    y = Inches(1.78 + row * 2.45)
    add_rounded_rect(s2, x, y, Inches(3.85), Inches(2.15), CORAL_SOFT if highlight else WHITE, CORAL if highlight else BORDER, 1)
    add_textbox(s2, x + Inches(0.22), y + Inches(0.22), Inches(3.4), Inches(0.45), heading, font_size=15, bold=True, color=CORAL_DARK if highlight else INK, font_name="Manrope")
    add_textbox(s2, x + Inches(0.22), y + Inches(0.75), Inches(3.4), Inches(1.25), desc, font_size=12.5, color=INK_2)


# ==============================================================================
# SLIDE 3: JEEVAN PATH AI SOLUTION
# ==============================================================================
s3 = prs.slides.add_slide(BLANK)
set_bg(s3, BG_WARM)
add_header_footer(s3, "Our Solution", "How JEEVAN PATH AI Solves Each Challenge", 3, pill_bg=SAGE_SOFT, pill_fg=SAGE_DARK)

mappings = [
    ("Fake reviews & biased ratings", "Verified-Only Review Engine: Linked strictly to COMPLETED appointments (1 per visit), separate Hospital & Doctor averages, abuse moderation, zero default 5.0 scores."),
    ("Specialty & language confusion", "Bilingual Care Guide (English + Hindi): Flask + Gemini API assistant grounded strictly in verified DB records with emergency triage (112/108) and zero diagnosis hallucination."),
    ("Opaque hospital comparison", "4-Factor Recommendation Engine: Ranks hospitals by 1) Specialty match, 2) Required facilities, 3) Real distance/ETA (Google Maps Places & Routes API), 4) Verified info."),
    ("Double-booking & fake slots", "Atomic Transactional Booking: 9-step flow using only configured open slots, DB-level locking (409 Conflict on collision), PENDING -> CONFIRMED lifecycle, reschedule & cancel."),
    ("Telehealth privacy & RBAC gaps", "Private WebRTC Rooms & 3 Role Portals: Participant-only signaling, explicit non-recording consent, Patient/Doctor/Hospital dashboards, scrypt + HttpOnly cookies & audit logs."),
]

add_textbox(s3, Inches(0.8), Inches(1.62), Inches(3.6), Inches(0.3), "PATIENT CHALLENGE", font_size=10.5, bold=True, color=MUTED)
add_textbox(s3, Inches(4.55), Inches(1.62), Inches(7.8), Inches(0.3), "JEEVAN PATH AI SOLUTION", font_size=10.5, bold=True, color=MUTED)

for idx, (prob, sol) in enumerate(mappings):
    y = Inches(1.98 + idx * 0.94)
    add_rounded_rect(s3, Inches(0.65), y, Inches(3.7), Inches(0.82), CORAL_SOFT, BORDER)
    add_textbox(s3, Inches(0.82), y + Inches(0.18), Inches(3.4), Inches(0.5), prob, font_size=12.5, bold=True, color=CORAL_DARK)

    add_rounded_rect(s3, Inches(4.48), y, Inches(8.2), Inches(0.82), WHITE, BORDER)
    add_textbox(s3, Inches(4.68), y + Inches(0.12), Inches(7.85), Inches(0.62), sol, font_size=12, color=INK)


# ==============================================================================
# SLIDE 4: CORE PRODUCT MODULES
# ==============================================================================
s4 = prs.slides.add_slide(BLANK)
set_bg(s4, BG_WARM)
add_header_footer(s4, "Core Modules", "Complete End-to-End Healthcare Experience", 4)

modules = [
    ("22 Medical Specialties", "Searchable directory by name or symptom (including General Physician for fever, cold, cough, weakness) with direct Find Doctors & Find Hospitals actions."),
    ("Hospital & Doctor Discovery", "City, Area, PIN code & optional GPS search, facility & type filters, honest 'Information not available' states, and Google Maps Places/Routes integration."),
    ("9-Step Appointment System", "Select Hospital -> Doctor -> Mode -> Date -> Open Slot -> Patient Details -> Unique ID (JP-...) -> Status History & In-App Notifications."),
    ("Private WebRTC Telehealth", "Real RTCPeerConnection audio/video calls, authenticated signaling, mute/video/reconnect/end controls, zero default recording & Seek In-Person Care CTA."),
]

for idx, (title, body) in enumerate(modules):
    y = Inches(1.72 + idx * 1.24)
    add_rounded_rect(s4, Inches(0.65), y, Inches(7.45), Inches(1.08), WHITE, BORDER)
    add_textbox(s4, Inches(0.88), y + Inches(0.14), Inches(7.0), Inches(0.34), title, font_size=15, bold=True, color=NAVY, font_name="Manrope")
    add_textbox(s4, Inches(0.88), y + Inches(0.48), Inches(7.0), Inches(0.55), body, font_size=12, color=INK_2)

tele_img = IMG_DIR / "online-video-consultation.jpg"
if tele_img.exists():
    add_rounded_rect(s4, Inches(8.4), Inches(1.72), Inches(4.28), Inches(4.8), WHITE, BORDER)
    s4.shapes.add_picture(str(tele_img), Inches(8.52), Inches(1.84), width=Inches(4.04), height=Inches(3.25))
    add_textbox(s4, Inches(8.6), Inches(5.22), Inches(3.9), Inches(0.35), "Human, Calm, Agency-Grade UI", font_size=14, bold=True, color=INK, font_name="Manrope")
    add_textbox(s4, Inches(8.6), Inches(5.58), Inches(3.9), Inches(0.85), "15 locally stored authentic photographs, responsive desktop & mobile layouts, zero AI clichés, and shimmer loading skeletons.", font_size=11.5, color=INK_2)


# ==============================================================================
# SLIDE 5: SYSTEM ARCHITECTURE & TECH STACK
# ==============================================================================
s5 = prs.slides.add_slide(BLANK)
set_bg(s5, BG_WARM)
add_header_footer(s5, "Technical Architecture", "Modular Full-Stack System Design", 5)

# Tier 1: Frontend
add_rounded_rect(s5, Inches(0.65), Inches(1.85), Inches(3.55), Inches(4.55), WHITE, BORDER)
add_pill(s5, Inches(0.88), Inches(2.1), Inches(1.8), "FRONTEND", NAVY_SOFT, NAVY)
add_textbox(s5, Inches(0.88), Inches(2.6), Inches(3.1), Inches(0.45), "React 18 + TypeScript", font_size=17, bold=True, color=INK, font_name="Manrope")
add_textbox(
    s5,
    Inches(0.88),
    Inches(3.1),
    Inches(3.1),
    Inches(3.0),
    "- Vite 5 fast SPA build\n- React Router v6 (13 routes)\n- Custom CSS Design Tokens\n- 3 Role-Based Dashboards\n- WebRTC RTCPeerConnection\n- Care Guide Bilingual Drawer\n- Strict Client Validation",
    font_size=12.5,
    color=INK_2,
)

add_textbox(s5, Inches(4.25), Inches(3.85), Inches(0.45), Inches(0.5), "->", font_size=20, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

# Tier 2: Backend Services
add_rounded_rect(s5, Inches(4.75), Inches(1.85), Inches(4.05), Inches(2.2), SAGE_SOFT, SAGE)
add_pill(s5, Inches(4.98), Inches(2.05), Inches(2.3), "CORE API (NODE.JS 24)", WHITE, SAGE_DARK)
add_textbox(s5, Inches(4.98), Inches(2.5), Inches(3.6), Inches(0.35), "Transactional REST & Signaling", font_size=14.5, bold=True, color=INK, font_name="Manrope")
add_textbox(s5, Inches(4.98), Inches(2.88), Inches(3.6), Inches(1.05), "BEGIN IMMEDIATE slot locks, scrypt auth + HttpOnly cookies, RBAC (401/403), WebRTC signaling, review moderation & audit logs.", font_size=11.5, color=INK_2)

add_rounded_rect(s5, Inches(4.75), Inches(4.22), Inches(4.05), Inches(2.18), WHITE, BORDER)
add_pill(s5, Inches(4.98), Inches(4.42), Inches(2.4), "AI SERVICE (FLASK 3)", NAVY_SOFT, NAVY)
add_textbox(s5, Inches(4.98), Inches(4.86), Inches(3.6), Inches(0.35), "Bilingual Care Guide Engine", font_size=14.5, bold=True, color=INK, font_name="Manrope")
add_textbox(s5, Inches(4.98), Inches(5.24), Inches(3.6), Inches(1.05), "Server-side GEMINI_API_KEY isolation, verified-DB grounding, English/Hindi emergency red-flag triage & graceful fallback.", font_size=11.5, color=INK_2)

add_textbox(s5, Inches(8.85), Inches(3.85), Inches(0.45), Inches(0.5), "->", font_size=20, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

# Tier 3: Data & Cloud
add_rounded_rect(s5, Inches(9.35), Inches(1.85), Inches(3.33), Inches(4.55), WHITE, BORDER)
add_pill(s5, Inches(9.58), Inches(2.1), Inches(2.1), "DATA & CLOUD", CORAL_SOFT, CORAL_DARK)
add_textbox(s5, Inches(9.58), Inches(2.6), Inches(2.9), Inches(0.45), "SQLite + Adapters", font_size=17, bold=True, color=INK, font_name="Manrope")
add_textbox(
    s5,
    Inches(9.58),
    Inches(3.1),
    Inches(2.9),
    Inches(3.0),
    "- 16-table ACID SQLite DB\n- Firebase Auth Adapter\n- Firestore REST Transactions\n- Production firestore.rules\n- Google Maps Places (New)\n- Google Maps Routes API\n- WebRTC STUN / TURN Ready",
    font_size=12.5,
    color=INK_2,
)


# ==============================================================================
# SLIDE 6: SECURITY, RBAC & DATA INTEGRITY
# ==============================================================================
s6 = prs.slides.add_slide(BLANK)
set_bg(s6, BG_WARM)
add_header_footer(s6, "Security & Governance", "Production-Grade Security & Zero-Hallucination Controls", 6, pill_bg=SAGE_SOFT, pill_fg=SAGE_DARK)

sec_cards = [
    ("Atomic Double-Booking Prevention", "SQLite BEGIN IMMEDIATE & Firestore beginTransaction atomically verify is_booked = 0 before locking a slot, returning 409 Conflict on concurrent attempts."),
    ("Role-Based Access Control (RBAC)", "Strict separation of Patient (/dashboard), Doctor (/doctor-dashboard), and Hospital Admin (/hospital-dashboard) with backend 401/403 enforcement."),
    ("Cryptography & Secure Sessions", "Per-user 16-byte random salt + Node crypto.scryptSync password hashing, timingSafeEqual verification, and SHA-256 hashed HttpOnly; SameSite=Lax cookies."),
    ("Zero Self-Verification & Audit Logs", "Unverified hospital/doctor accounts cannot self-claim verified status (server ignores verified flags). Every critical mutation is recorded in immutable audit_logs."),
]

for idx, (t, d) in enumerate(sec_cards):
    col = idx % 2
    row = idx // 2
    x = Inches(0.65 + col * 6.18)
    y = Inches(1.8 + row * 2.38)
    add_rounded_rect(s6, x, y, Inches(5.85), Inches(2.12), WHITE, BORDER)
    add_textbox(s6, x + Inches(0.28), y + Inches(0.25), Inches(5.3), Inches(0.42), t, font_size=16, bold=True, color=NAVY, font_name="Manrope")
    add_textbox(s6, x + Inches(0.28), y + Inches(0.75), Inches(5.3), Inches(1.2), d, font_size=13, color=INK_2)


# ==============================================================================
# SLIDE 7: PATIENT JOURNEY, ROADMAP & Q&A
# ==============================================================================
s7 = prs.slides.add_slide(BLANK)
set_bg(s7, BG_WARM)
add_header_footer(s7, "Journey & Roadmap", "Four Calm Steps From Symptom to Verified Care", 7)

steps = [
    ("01", "Guided Discovery", "Search by city/PIN, 22 specialties, or ask the bilingual English/Hindi Care Guide with emergency triage."),
    ("02", "Transparent Compare", "Rank hospitals by specialty match, ICU/emergency facilities, real distance, and verified profiles."),
    ("03", "Conflict-Free Booking", "Lock an open In-Clinic or Online slot with unique ID and honest PENDING -> CONFIRMED tracking."),
    ("04", "Care & Verified Review", "Attend private non-recorded WebRTC call or in-person visit, then publish a verified review."),
]

for idx, (num, st, sd) in enumerate(steps):
    x = Inches(0.65 + idx * 3.08)
    add_rounded_rect(s7, x, Inches(1.78), Inches(2.85), Inches(2.65), WHITE if idx < 3 else SAGE_SOFT, BORDER if idx < 3 else SAGE)
    add_textbox(s7, x + Inches(0.22), Inches(1.98), Inches(1.0), Inches(0.55), num, font_size=26, bold=True, color=NAVY, font_name="Manrope")
    add_textbox(s7, x + Inches(0.22), Inches(2.58), Inches(2.4), Inches(0.4), st, font_size=14.5, bold=True, color=INK, font_name="Manrope")
    add_textbox(s7, x + Inches(0.22), Inches(3.02), Inches(2.4), Inches(1.25), sd, font_size=12, color=INK_2)

# Bottom Roadmap & Thank You Banner
add_rounded_rect(s7, Inches(0.65), Inches(4.78), Inches(12.03), Inches(1.82), NAVY)
add_textbox(s7, Inches(0.95), Inches(5.0), Inches(7.8), Inches(0.4), "Future Roadmap for Real-World Scale", font_size=17, bold=True, color=BG_WARM, font_name="Manrope")
add_textbox(
    s7,
    Inches(0.95),
    Inches(5.45),
    Inches(8.2),
    Inches(0.95),
    "1. ABDM / ABHA Digital Health Record Integration   |   2. Automated NMC & NABH Provider Verification\n3. Regional Indian Languages (Tamil, Telugu, Marathi, Bengali)   |   4. SMS & WhatsApp Notifications",
    font_size=12.5,
    color=RGBColor(0xD8, 0xE3, 0xEC),
)
add_pill(s7, Inches(9.65), Inches(5.48), Inches(2.7), "THANK YOU  |  Q & A", SAGE, INK)

prs.save(str(OUT_PATH))
print(f"Generated PowerPoint successfully: {OUT_PATH}")
