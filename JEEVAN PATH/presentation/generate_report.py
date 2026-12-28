from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

ROOT = Path(__file__).resolve().parent.parent
IMG_DIR = ROOT / "public" / "images"
OUT_PATH = Path(__file__).resolve().parent / "JEEVAN_PATH_AI_Project_Report.docx"

NAVY = RGBColor(0x24, 0x4B, 0x68)
SAGE = RGBColor(0x4F, 0x6F, 0x54)
INK = RGBColor(0x25, 0x2B, 0x30)
MUTED = RGBColor(0x74, 0x7C, 0x80)

doc = Document()

# Page margins
for section in doc.sections:
    section.top_margin = Inches(0.85)
    section.bottom_margin = Inches(0.85)
    section.left_margin = Inches(0.9)
    section.right_margin = Inches(0.9)
    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("JEEVAN PATH AI — Technical Project Report")
    hr.font.name = "Calibri"
    hr.font.size = Pt(9)
    hr.font.color.rgb = MUTED

    footer = section.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = fp.add_run("JEEVAN PATH AI  |  Smart Healthcare Navigation Platform")
    fr.font.name = "Calibri"
    fr.font.size = Pt(9)
    fr.font.color.rgb = MUTED

# Base Normal Style
normal_style = doc.styles["Normal"]
normal_style.font.name = "Calibri"
normal_style.font.size = Pt(11)
normal_style.font.color.rgb = INK
normal_style.paragraph_format.space_after = Pt(6)
normal_style.paragraph_format.line_spacing = 1.25


def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_table_borders(table, border_color="D9DDD6"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_h1(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(18)
    r.font.bold = True
    r.font.color.rgb = NAVY
    # Subtle bottom border under H1
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), "8DAA91")
    pBdr.append(bottom)
    p._p.get_or_add_pPr().append(pBdr)
    return p


def add_h2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(13.5)
    r.font.bold = True
    r.font.color.rgb = SAGE
    return p


def add_bullet(lead, body):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(4)
    r1 = p.add_run(lead)
    r1.bold = True
    r1.font.color.rgb = INK
    r2 = p.add_run(body)
    r2.font.color.rgb = INK
    return p


def add_styled_table(headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        set_cell_shading(hdr_cells[i], "244B68")
        p = hdr_cells[i].paragraphs[0]
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for r_idx, row_data in enumerate(rows):
        cells = table.rows[r_idx + 1].cells
        bg = "FAFAF7" if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            set_cell_shading(cells[c_idx], bg)
            p = cells[c_idx].paragraphs[0]
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            r = p.add_run(val)
            r.font.size = Pt(9.8)
            r.font.color.rgb = INK
    doc.add_paragraph()
    return table


# ==============================================================================
# COVER PAGE
# ==============================================================================
p_tag = doc.add_paragraph()
p_tag.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_tag.paragraph_format.space_before = Pt(36)
r_tag = p_tag.add_run("PROJECT TECHNICAL REPORT")
r_tag.font.size = Pt(12)
r_tag.font.bold = True
r_tag.font.color.rgb = SAGE

p_title = doc.add_paragraph()
p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_title.paragraph_format.space_before = Pt(8)
r_title = p_title.add_run("JEEVAN PATH AI")
r_title.font.size = Pt(34)
r_title.font.bold = True
r_title.font.color.rgb = NAVY

p_sub = doc.add_paragraph()
p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
r_sub = p_sub.add_run("Smart Healthcare Navigation, Hospital Discovery, Transactional Booking & Teleconsultation Platform")
r_sub.font.size = Pt(14)
r_sub.font.color.rgb = INK

hero_img = IMG_DIR / "hero-doctor-patient-consultation.jpg"
if hero_img.exists():
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(16)
    p_img.paragraph_format.space_after = Pt(16)
    p_img.add_run().add_picture(str(hero_img), width=Inches(4.6))

add_styled_table(
    ["Document Metadata", "Details"],
    [
        ["Project Name", "JEEVAN PATH AI — Smart Healthcare Platform"],
        ["Category", "Healthcare Technology / Full-Stack Web Application + AI Microservice"],
        ["Frontend Stack", "React 18, TypeScript, Vite 5, React Router v6, Custom Design System"],
        ["Backend Stack", "Node.js v24 (HTTP + built-in SQLite) & Python 3 + Flask 3"],
        ["Integrations", "Firebase Auth, Cloud Firestore, Google Maps Places & Routes, Gemini API, WebRTC"],
        ["Design Philosophy", "Strict Data Integrity (Zero Fake Reviews, Zero Invented Providers, RBAC + Audit Logs)"],
    ],
)

doc.add_page_break()

# ==============================================================================
# ABSTRACT & CHAPTER 1
# ==============================================================================
add_h1("Executive Abstract")
doc.add_paragraph(
    "JEEVAN PATH AI is an independent, full-stack smart healthcare navigation platform designed to help patients "
    "make informed medical decisions with clarity and trust. Unlike traditional medical directories cluttered with "
    "sponsored rankings, synthetic 5-star scores, and unverified schedules, JEEVAN PATH AI enforces strict data "
    "integrity at both the database and API layers. The platform combines a 22-category medical specialties directory, "
    "a 4-factor hospital discovery and recommendation engine, atomic transactional appointment booking with "
    "double-booking prevention, private participant-only WebRTC audio/video consultations, a verified-visit review "
    "system with abusive content moderation, role-based Patient/Doctor/Hospital dashboards with immutable audit logs, "
    "and a bilingual (English and Hindi) Flask + Gemini API Care Guide assistant with emergency symptom triage."
)

add_h1("1. Introduction & Problem Statement")
doc.add_paragraph(
    "Navigating healthcare in India remains fragmented and opaque for patients and families. Patients seeking "
    "timely medical attention frequently encounter five systemic challenges:"
)
add_bullet("Unreliable Reviews & Sponsored Rankings: ", "Existing platforms commonly display default 5.0 ratings, unverified testimonials, and paid placements that obscure real clinical quality.")
add_bullet("Specialty & Language Confusion: ", "Patients — particularly Hindi-speaking households — often struggle to determine which medical specialist fits their symptoms or when symptoms require immediate emergency care.")
add_bullet("Disconnected Healthcare Workflows: ", "Hospital comparison, facility verification (ICU, 24/7 Emergency, MRI/CT), doctor discovery, appointment scheduling, and online consultations operate in separate silos.")
add_bullet("Booking Collisions & Guessed Availability: ", "Static or non-transactional schedules result in double-booked slots, missed confirmations, and wasted patient travel.")
add_bullet("Weak Privacy & Accountability Controls: ", "Lack of strict role-based access control (RBAC), self-verification loopholes, and unencrypted or poorly gated video calls compromise patient trust.")

add_h1("2. Objectives & Strict Data Integrity Principles")
doc.add_paragraph(
    "The core engineering objective of JEEVAN PATH AI is to deliver a calm, startup-grade healthcare product "
    "governed by non-negotiable truthfulness and security rules:"
)
add_bullet("No Fake Reviews or Default 5.0 Ratings: ", "Ratings are dynamically computed solely from verified completed appointments. When no reviews exist, the UI honestly states 'No patient reviews yet.'")
add_bullet("No Invented Provider Information: ", "Missing addresses, phone numbers, degrees, experience, or appointment slots are never fabricated; unavailable fields display 'Information not available.'")
add_bullet("Zero Self-Verification: ", "Hospital administrators and doctors cannot self-claim verified badges; backend PATCH handlers strictly ignore verified flags.")
add_bullet("No Premature Booking Confirmation: ", "Submitted bookings start strictly as PENDING until confirmed by the backend scheduling workflow.")
add_bullet("Zero AI Medical Diagnosis or Prescriptions: ", "The Care Guide assistant provides specialty navigation and urgent-symptom escalation only, strictly grounded in verified database records.")

# ==============================================================================
# CHAPTER 3: SYSTEM ARCHITECTURE & TECH STACK
# ==============================================================================
add_h1("3. System Architecture & Technology Stack")
doc.add_paragraph(
    "JEEVAN PATH AI follows a clean, modular multi-service architecture separating the TypeScript Single-Page "
    "Application, the Node.js v24 transactional core API, and the Python Flask AI microservice."
)

add_styled_table(
    ["Layer", "Technology", "Responsibility"],
    [
        ["Frontend SPA", "React 18, TypeScript, Vite 5, React Router v6", "Responsive UI across 13 routes, form validation, WebRTC peer client, Care Guide drawer, shimmer skeletons"],
        ["Design System", "CSS Custom Properties (tokens.css, components.css), Lucide Icons", "Warm white (#FAFAF7), deep navy (#244B68), sage (#8DAA91), coral (#E89A83), Manrope + Inter typography"],
        ["Core API Server", "Node.js v24 (node:http, node:sqlite, node:crypto)", "REST endpoints, ACID BEGIN IMMEDIATE transactions, scrypt auth, HttpOnly cookies, RBAC, WebRTC signaling, audit logs"],
        ["AI Microservice", "Python 3.14 + Flask 3 (backend_flask/)", "Server-side Gemini API integration (GEMINI_API_KEY isolated), verified-DB grounding, English/Hindi emergency triage & fallback"],
        ["Database & Cloud", "SQLite (17 tables) + Firebase / Firestore / Google Maps Adapters", "Local ACID persistence in server/data/jeevan-path.db; cloud adapters ready for Firebase Auth, Firestore, and Google Maps Places & Routes"],
    ],
)

# ==============================================================================
# CHAPTER 4: DESIGN SYSTEM & UI/UX
# ==============================================================================
add_h1("4. Design System & UI/UX Engineering")
doc.add_paragraph(
    "The user interface was crafted to feel like an independently funded modern healthcare startup rather than "
    "a generic template or government portal. Key design decisions include:"
)
add_bullet("Refined Palette: ", "Warm white canvas (#FAFAF7), crisp white surfaces (#FFFFFF), primary deep navy (#244B68), calm sage green (#8DAA91), muted coral (#E89A83), deep charcoal ink (#252B30), muted grey (#747C80), and subtle light borders (#E8EAE6).")
add_bullet("Editorial Layout Variety: ", "Distinct section compositions across the homepage — editorial split hero, photographic specialty spotlights, asymmetric magazine hospital layout, hairline doctor pathway list, full-bleed deep-navy telehealth band, 4-step hairline timeline, and split healthcare team showcase.")
add_bullet("Authentic Local Photography: ", "15 properly licensed, locally stored high-resolution photographs in public/images/ with descriptive filenames, object-position portrait framing, and zero unstable external hotlinks.")
add_bullet("Responsive & Accessible: ", "Verified zero horizontal overflow on Desktop (1440x900) and Mobile (390x844), accessible mobile drawer menu, ARIA roles, keyboard-dismissible modals, and shimmer loading skeletons.")

# ==============================================================================
# CHAPTER 5: CORE FUNCTIONAL MODULES
# ==============================================================================
add_h1("5. Core Functional Modules")

add_h2("5.1 22-Category Medical Specialties Directory (/specialties)")
doc.add_paragraph(
    "Covers all 22 unique clinical specialties without omission or duplication: Cardiology, Dermatology, Orthopedics, "
    "Neurology, Pediatrics, Gynecology, Dentistry, Ophthalmology, Gastroenterology, General Medicine, General Physician "
    "(explicitly covering fever, cold, cough, and weakness), Diabetology, ENT, Pulmonology, Urology, Nephrology, "
    "Psychiatry, Oncology, Endocrinology, Physiotherapy, Nutrition & Dietetics, and General Surgery. Includes instant "
    "symptom/name search, 5 clinical group filters, custom icons, and direct Find Doctors / Find Hospitals navigation."
)

add_h2("5.2 Hospital Discovery & 4-Factor Recommendation Engine (/hospitals, /hospitals/:id)")
doc.add_paragraph(
    "Accepts City, Area, PIN code, optional browser GPS coordinates, and required specialty. When VITE_GOOGLE_MAPS_API_KEY "
    "is configured, it queries Google Maps Places API (New) and Routes API for real addresses, driving distances, ETAs, "
    "and genuine Google ratings; otherwise, it transparently runs in clearly labeled Demonstration Mode. "
    "Hospitals are ranked deterministically in priority order: (1) Specialty Match (+100), (2) Required Facilities (+60), "
    "(3) Genuine Distance (+40), and (4) Verified Information (+20)."
)

add_h2("5.3 Doctor Discovery & Profiles (/doctors, /doctors/:id)")
doc.add_paragraph(
    "Database-backed specialist directory supporting search, specialization, hospital, and consultation mode filters. "
    "Displays actual name, photo (or clean neutral avatar), qualification, experience, specialization, linked hospital "
    "affiliation, consultation modes, timings, open slots, and Book Appointment / View Profile actions."
)

add_h2("5.4 Transactional 9-Step Appointment System (/appointments)")
doc.add_paragraph(
    "Implements a guided 9-step booking flow: Select Hospital -> Select Doctor -> Select Consultation Type -> "
    "Select Future Date -> Select Configured Open Slot -> Confirm Patient Details -> Submit Booking -> Generate "
    "Unique ID (JP-YYYYMMDD-XXXXXX) -> Display PENDING Confirmation. Bookings execute inside SQLite BEGIN IMMEDIATE "
    "transactions (and optional Cloud Firestore beginTransaction/commit) locking doctor_slots atomically (409 Conflict "
    "on concurrent collision). Supports backend confirmation (PENDING -> CONFIRMED), rule-enforced rescheduling "
    "(up to 2 times with atomic slot swap -> RESCHEDULED), cancellation (releasing slot -> CANCELLED), completion "
    "(COMPLETED), full status history, and in-app notifications."
)

add_h2("5.5 Secure WebRTC Online Consultation (/consultation-room/:appointmentId)")
doc.add_paragraph(
    "Provides private audio/video consultations using browser WebRTC (RTCPeerConnection + getUserMedia) with "
    "authenticated participant-only backend signaling (/api/consultations/rooms/*). Enforces explicit patient consent, "
    "disables recording by default (recording_enabled = 0), provides mute/unmute, video on/off, reconnect, end call, "
    "live connection status, honest 'Waiting for Doctor to Join' state (never simulated video), and a persistent "
    "Seek In-Person Care button."
)

add_h2("5.6 Verified Hospital & Doctor Review System")
doc.add_paragraph(
    "Strictly enforces authenticated patient eligibility tied to COMPLETED appointments with a database UNIQUE "
    "constraint on appointment_id (one review per completed visit). Collects separate Hospital Rating (1-5) and "
    "Doctor Rating (1-5) with no default 5.0 value, aggregates hospital and doctor averages independently, blocks "
    "abusive language or spam links without altering original patient meaning, and supports authenticated review "
    "reporting (/api/reviews/:id/report) with automatic FLAGGED/HIDDEN moderation."
)

add_h2("5.7 Bilingual Care Guide Assistant (Flask + Gemini API)")
doc.add_paragraph(
    "Implemented in backend_flask/app.py and assistant_engine.py. Calls Google Gemini API (gemini-2.5-flash) strictly "
    "from the Flask backend using server-side GEMINI_API_KEY, grounded solely in verified SQLite provider records. "
    "Supports English and Hindi (auto-detecting Devanagari script + manual toggle), performs red-flag emergency "
    "symptom detection (advising 112/108 or nearest ER), validates JSON responses, and falls back gracefully when "
    "the API key is unset or unavailable."
)

add_h2("5.8 Role-Based Dashboards (/dashboard, /doctor-dashboard, /hospital-dashboard)")
doc.add_paragraph(
    "Provides three dedicated, role-gated portals: (1) Patient Dashboard (profile, upcoming/past appointments, status "
    "summary, saved hospitals/doctors, online consultations, verified review submission, notifications), "
    "(2) Doctor Dashboard (qualifications, specialization, hospital affiliation, timings, online availability toggle, "
    "slots, authorized appointments, audit logs), and (3) Hospital Administrator Dashboard (hospital profile, facilities, "
    "departments, specialties, doctor affiliations, availability slots, appointments, genuine feedback, audit logs)."
)

# ==============================================================================
# CHAPTER 6: DATABASE SCHEMA
# ==============================================================================
add_h1("6. Database Schema Design (17 Relational Tables)")
doc.add_paragraph(
    "The relational SQLite database (server/data/jeevan-path.db) enforces referential integrity with "
    "PRAGMA foreign_keys = ON and mirrors the Cloud Firestore security model defined in firestore.rules."
)

add_styled_table(
    ["Table Name", "Primary Key / Constraints", "Role in System"],
    [
        ["users", "id (PK), email (UNIQUE)", "Stores patient, doctor, and hospital_admin accounts with salted scrypt password_hash"],
        ["sessions", "token_hash (PK), user_id (FK)", "Stores SHA-256 hashed session tokens with 7-day expiry for HttpOnly cookies"],
        ["password_resets", "token_hash (PK), user_id (FK)", "Single-use expiring password reset tokens"],
        ["hospitals", "id (PK), owner_user_id", "Hospital profiles, departments, specialties, facilities, photos, verified_info flag"],
        ["doctors", "id (PK), user_id, hospital_id (FK)", "Doctor profiles, qualifications, experience, timings, online_available, verified_provider"],
        ["doctor_slots", "id (PK), doctor_id (FK)", "Configured appointment time slots with atomic is_booked lock"],
        ["appointments", "id (PK), hospital_id, doctor_id, slot_id", "Booking records (JP-...) with status, reschedule_count, and user_id ownership"],
        ["appointment_history", "id (PK), appointment_id (FK)", "Immutable chronological log of every appointment status transition"],
        ["notifications", "id (PK), user_id, appointment_id", "Patient-scoped in-app notification fallback feed"],
        ["reviews", "id (PK), appointment_id (UNIQUE)", "Verified completed-visit reviews with separate hospital_rating & doctor_rating"],
        ["review_reports", "id (PK), UNIQUE(review_id, reporter_user_id)", "Deduplicated abuse/spam reports driving moderation_status"],
        ["saved_hospitals / saved_doctors", "Composite PK (user_id, entity_id)", "Patient bookmarks for quick dashboard access"],
        ["online_consultations", "id (PK), user_id (FK)", "Patient online audio/video consultation requests"],
        ["consultation_rooms", "id (PK), appointment_id (UNIQUE)", "Private WebRTC rooms with recording_enabled = 0 and patient_consent_at"],
        ["signaling_messages", "id (PK), room_id (FK)", "Authenticated WebRTC SDP offer/answer and ICE candidate exchange"],
        ["audit_logs", "id (PK), actor_user_id", "Immutable security audit trail for hospital and doctor administrative actions"],
    ],
)

# ==============================================================================
# CHAPTER 7: REST API SPECIFICATION
# ==============================================================================
add_h1("7. REST API Specification")
add_styled_table(
    ["Endpoint", "Method", "Access Level", "Description"],
    [
        ["/api/auth/register, /login, /logout, /me", "POST / GET", "Public / Session", "Role-based registration, scrypt/Firebase login, HttpOnly cookie lifecycle"],
        ["/api/auth/forgot-password, /reset-password", "POST", "Public", "Password reset request and token-verified password update"],
        ["/api/hospitals, /api/hospitals/:id", "GET", "Public", "Hospital search/filtering and full details with affiliated doctors & reviews"],
        ["/api/doctors, /api/doctors/:id, /:id/slots", "GET", "Public", "Doctor directory, full profile, and configured unbooked time slots"],
        ["/api/appointments", "GET / POST", "Authenticated / Scoped", "Patient-scoped booking list and atomic slot-locking booking creation"],
        ["/api/appointments/:id/confirm|reschedule|cancel|complete", "POST", "Owner Only", "Lifecycle transitions with atomic slot swap/release and history logging"],
        ["/api/patient/dashboard, /profile, /saved-*, /consultations, /reviews", "GET / POST / PATCH / DELETE", "Patient (401/403)", "Strictly owner-scoped patient portal data and verified review submission"],
        ["/api/reviews/:id/report", "POST", "Authenticated", "Report abusive/spam review with deduplication and auto-flagging"],
        ["/api/consultations/rooms/start, /:id/signal, /:id/signals, /:id/end", "POST / GET", "Participants Only", "Authenticated WebRTC room creation, signaling exchange, and teardown"],
        ["/api/hospital-admin/dashboard, /profile, /affiliations, /slots", "GET / PATCH / POST / DELETE", "hospital_admin Only", "Owner-scoped hospital management and immutable audit logging"],
        ["/api/doctor-portal/dashboard, /profile, /slots, /appointments/:id/status", "GET / PATCH / POST / DELETE", "doctor Only", "Own doctor profile, slot config, authorized appointment updates & audit logs"],
        ["/api/assistant/health, /api/assistant/chat", "GET / POST", "Public (Flask)", "Bilingual Care Guide powered by Flask + Gemini API + verified DB grounding"],
    ],
)

# ==============================================================================
# CHAPTER 8: SECURITY & RBAC
# ==============================================================================
add_h1("8. Security, Authentication & RBAC Implementation")
add_bullet("Password Hashing: ", "Unique 16-byte random salt per user with Node.js crypto.scryptSync (64-byte derived key) and constant-time crypto.timingSafeEqual comparison. Zero plain-text passwords exist anywhere.")
add_bullet("Session Protection: ", "32-byte random tokens stored as SHA-256 hashes in SQLite and issued strictly via HttpOnly; SameSite=Lax cookies, mitigating XSS token theft.")
add_bullet("RBAC & Ownership Isolation: ", "Backend enforces 401 Unauthorized on unauthenticated requests and 403 Forbidden on cross-role or cross-patient access. Verified in both Node API and firestore.rules.")
add_bullet("Security Headers & Secret Isolation: ", "API responses include X-Content-Type-Options: nosniff, X-Frame-Options: SAMEORIGIN, and Referrer-Policy. Private keys (GEMINI_API_KEY, FIREBASE_API_KEY) remain strictly server-side and excluded via .gitignore.")

# ==============================================================================
# CHAPTER 9: TESTING & VERIFICATION
# ==============================================================================
add_h1("9. Testing, Verification & Audit Results")
add_styled_table(
    ["Verification Suite", "Scope Tested", "Result"],
    [
        ["TypeScript & Production Build", "tsc && vite build across all 13 pages & 35+ components", "PASS (0 errors, ~1.2s build)"],
        ["Flask Assistant Automated Tests", "Health, empty 400 validation, Orthopedic DB grounding, Urgent chest-pain alert, Hindi General Physician query", "PASS (5 / 5 checks)"],
        ["Node Security & RBAC Audit", "401 unauthenticated guards, 403 cross-role guards, scrypt hash check, self-verification bypass block, unreviewed null ratings", "PASS (5 / 5 suites)"],
        ["End-to-End Browser Testing (1440x900 & 390x844)", "Homepage, 22 Specialties, Hospital filters, 9-step booking + double-booking block, Auth + Forgot Password, Patient/Hospital/Doctor Dashboards, WebRTC room, Verified Reviews + moderation, Care Guide EN/HI", "PASS (Zero console errors, zero overflow)"],
    ],
)

# ==============================================================================
# CHAPTER 10: INSTALLATION & DEPLOYMENT
# ==============================================================================
add_h1("10. Installation, Environment Setup & Deployment")
doc.add_paragraph("Prerequisites: Node.js 24+, Python 3.10+, and pip3.")
add_bullet("1. Install Dependencies: ", "Run 'npm install' and 'pip3 install -r backend_flask/requirements.txt'.")
add_bullet("2. Configure Environment (.env): ", "Copy .env.example to .env and optionally populate VITE_GOOGLE_MAPS_API_KEY, FIREBASE_PROJECT_ID, FIREBASE_API_KEY, and GEMINI_API_KEY. Automatic .env loading is built into Vite, Node, and Flask.")
add_bullet("3. Local Development: ", "Run 'npm run dev' (serves frontend + integrated SQLite & Python Care Guide middleware at http://127.0.0.1:5173). Standalone servers are available via 'npm run server' (port 4000) and 'npm run flask' (port 5001).")
add_bullet("4. Production Deployment: ", "Deploy dist/ to static hosting (Vercel/Netlify/Nginx), run server/index.mjs behind HTTPS, run backend_flask/app.py with Gunicorn, deploy firestore.rules to Firebase, and configure a TURN server for production WebRTC.")

# ==============================================================================
# CHAPTER 11: ROADMAP & CONCLUSION
# ==============================================================================
add_h1("11. Future Roadmap & Conclusion")
add_bullet("ABDM / ABHA Integration: ", "Consent-driven digital health records, prescriptions, and diagnostic report exchange.")
add_bullet("Automated NMC & NABH Verification: ", "Direct registry verification pipelines for doctor credentials and hospital accreditations.")
add_bullet("Regional Indian Languages & SMS/WhatsApp Alerts: ", "Expanding Care Guide beyond English and Hindi into Tamil, Telugu, Marathi, and Bengali alongside Twilio/Gupshup notifications.")
doc.add_paragraph(
    "Conclusion: JEEVAN PATH AI demonstrates that modern healthcare software can combine an inviting, calm "
    "design language with rigorous engineering — atomic booking transactions, verifiable clinical honesty, "
    "private WebRTC consultations, strict role-based security, and responsible bilingual AI navigation."
)

doc.save(str(OUT_PATH))
print(f"Generated Word report successfully: {OUT_PATH}")
