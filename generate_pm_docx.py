"""
Build an editable Project Manager resume as a .docx file.
Run: python generate_pm_docx.py
"""
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HERE = os.path.dirname(os.path.abspath(__file__))
OUT  = os.path.join(HERE, "Ameya_Pathade_Resume_PM_v2.docx")

NAVY = RGBColor(0x1A, 0x3A, 0x6C)
DARK = RGBColor(0x1F, 0x28, 0x37)
GREY = RGBColor(0x55, 0x55, 0x55)

doc = Document()

# Base style
style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10)
style.paragraph_format.space_after = Pt(2)
style.paragraph_format.line_spacing = 1.1

# Narrow margins
for s in doc.sections:
    s.top_margin = Inches(0.5)
    s.bottom_margin = Inches(0.5)
    s.left_margin = Inches(0.55)
    s.right_margin = Inches(0.55)


def set_bottom_border(paragraph):
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "10")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "1A3A6C")
    pbdr.append(bottom)
    pPr.append(pbdr)


def heading(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(text.upper())
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = NAVY
    set_bottom_border(p)
    return p


def add_runs(paragraph, segments):
    """segments: list of (text, bold) tuples."""
    for text, bold in segments:
        r = paragraph.add_run(text)
        r.bold = bold


def bullet(segments, space_after=2):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.1
    add_runs(p, segments)
    return p


# ---- Header ----
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(0)
r = p.add_run("AMEYA MOHAN PATHADE")
r.bold = True
r.font.size = Pt(22)
r.font.color.rgb = NAVY

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run("Project Manager  ·  Delivery Manager  ·  Technical Program Manager")
r.bold = True
r.font.size = Pt(11)
r.font.color.rgb = NAVY

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(4)
r = p.add_run("Pune, Maharashtra  |  +91 81492 01566  |  ameya.m.pathade@gmail.com  |  "
              "linkedin.com/in/ameya-pathade-04161b3b  |  github.com/ameya-pathade  |  Notice: 2 months")
r.font.size = Pt(9.5)
r.font.color.rgb = GREY

# ---- Summary ----
heading("Professional Summary")
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
add_runs(p, [
    ("Project & Delivery Manager with ", False), ("13+ years", True),
    (" in IT and ", False), ("8+ years", True),
    (" leading cross-functional teams that deliver enterprise software for global clients across Finance, "
     "MarTech, SaaS, Healthcare, and Telecom. I've grown teams from ", False), ("3 to 12+", True),
    (", owned ", False), ("end-to-end delivery of 15+ projects", True),
    (", and built the kind of stakeholder relationships that turn a single project into a long-term account — "
     "working day-to-day with clients across the ", False), ("UK, US, and APAC", True),
    (". I run ", False), ("Agile / Scrum", True),
    (" delivery hands-on: planning scope, timelines, budgets and risk, keeping engineering quality high, and "
     "shipping ", False), ("5+ major releases with zero critical defects", True),
    (" on my current account. ", False), ("Certified Scrum Master", True),
    (", FALCON Project Management Program, and ", False), ("Top Talent Award", True),
    (" winner.", False),
])

# ---- Core Competencies (2-col table) ----
heading("Core Competencies")
comp = [
    ("Project & Program Mgmt", "Project Management · Program Management · Delivery Management · End-to-End Delivery · Project Planning & Scheduling · Scope Management · Budget & Cost Tracking · Estimation · Risk & Issue Management"),
    ("Agile & Delivery", "Agile · Scrum · Sprint Planning · Backlog Grooming · Kanban · SDLC · Release Management · Roadmap Planning · Capacity & Resource Planning"),
    ("Stakeholder & Client", "Client / Account Management · Stakeholder Management (UK / US / APAC) · Executive & Status Reporting · Escalation Management · Cross-functional Collaboration"),
    ("Team Leadership", "People Management · Hiring & Talent Acquisition · Mentoring & Coaching · Performance Reviews · Team Building · Retention"),
    ("Quality & Process", "Test Strategy · Quality Assurance · Process Improvement · SLA & KPI Tracking · Change Management · Operational Excellence"),
    ("Tools & Tech", "Jira · Azure DevOps · Confluence · Playwright · Python · TypeScript · AI / LLM-assisted workflows"),
    ("Domains", "Finance · MarTech · SaaS · Healthcare · Telecom · E-commerce"),
]
table = doc.add_table(rows=0, cols=2)
table.alignment = WD_TABLE_ALIGNMENT.LEFT
table.autofit = False
for label, val in comp:
    cells = table.add_row().cells
    cells[0].width = Inches(1.7)
    cells[1].width = Inches(5.4)
    lp = cells[0].paragraphs[0]
    lp.paragraph_format.space_after = Pt(2)
    lr = lp.add_run(label)
    lr.bold = True
    lr.font.size = Pt(9.8)
    lr.font.color.rgb = NAVY
    vp = cells[1].paragraphs[0]
    vp.paragraph_format.space_after = Pt(2)
    vr = vp.add_run(val)
    vr.font.size = Pt(9.8)

# ---- Experience ----
heading("Professional Experience")

def job_header(title, dates):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(0)
    # use a tab stop to push dates right
    from docx.enum.text import WD_TAB_ALIGNMENT
    from docx.shared import Inches as _In
    tabs = p.paragraph_format.tab_stops
    tabs.add_tab_stop(_In(7.0), WD_TAB_ALIGNMENT.RIGHT)
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(10.5)
    r.font.color.rgb = DARK
    r2 = p.add_run("\t" + dates)
    r2.italic = True
    r2.font.size = Pt(9.5)
    r2.font.color.rgb = GREY
    return p

job_header("Persistent Systems — Project Lead / Delivery Manager", "Apr 2013 – Present (13+ yrs)")
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run("Pune, India  |  Recognition: Top Talent Award Winner")
r.italic = True
r.font.size = Pt(9.5)
r.font.color.rgb = GREY

p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(1)
r = p.add_run("What I've delivered as a leader")
r.bold = True
bullet([("Grew teams from ", False), ("3 to 12+ members", True), (" and ran delivery for ", False), ("15+ enterprise projects", True), (" with consistent on-time delivery and ", False), ("99.5%+ SLA compliance", True), (".", False)])
bullet([("Owned project planning, estimation, scheduling, risk and scope management end-to-end — and the client communication that keeps everyone aligned.", False)])
bullet([("Led Agile transformation across ", False), ("5 teams", True), (", lifting delivery velocity by ", False), ("~25%", True), (" and cutting release cycle time by ", False), ("35–40%", True), (".", False)])
bullet([("Hired and mentored the team: ", False), ("50+ interviews", True), (", ", False), ("8+ engineers", True), (" promoted to senior/lead, and ", False), ("95%+ retention", True), (".", False)])
bullet([("Brought down production defects by ", False), ("~30%", True), (" by tightening process, quality gates, and release governance.", False)])

# ---- Key Projects ----
heading("Key Projects")

def project(name, meta):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(name + "  ")
    r.bold = True
    r.font.size = Pt(10)
    r2 = p.add_run(meta)
    r2.italic = True
    r2.font.size = Pt(9.3)
    r2.font.color.rgb = GREY

project("Marigold — Vuture (MarTech for Finance & Legal)", "Project Lead / Delivery Manager · Jul 2023 – Present")
bullet([("Own end-to-end delivery for the account — planning, scope, timelines, risk and reporting for a ", False), ("10+ member", True), (" offshore team building an enterprise email-marketing platform.", False)])
bullet([("Partner daily with ", False), ("UK product and client stakeholders", True), ("; rebuilt delivery confidence and shipped ", False), ("5+ major releases with zero critical production defects", True), (".", False)])
bullet([("Run all Agile ceremonies — sprint planning, backlog grooming, stand-ups, retrospectives — and report progress, risks and metrics to leadership.", False)])
bullet([("Introduced an automation framework and ", False), ("AI-assisted workflows", True), (" that cut regression cycle time by ", False), ("~30%", True), (".", False)])

project("Akumina — Employee Experience Platform", "Engineering / Delivery Manager · Sep 2018 – Sep 2023")
bullet([("Ran delivery for a SharePoint-based platform serving ", False), ("50K+ users", True), (", managing a ", False), ("8–12 member", True), (" team across Web, iOS and Android.", False)])
bullet([("Delivered ", False), ("40+ releases", True), (" on schedule; drove Agile and DevOps adoption that reduced delivery effort by ", False), ("~40%", True), (".", False)])
bullet([("Earned multiple client appreciation awards for delivery quality and dependability.", False)])

project("PayPal — Identity Hub", "QA Lead · Aug 2017 – Sep 2018")
bullet([("Led delivery and quality for PayPal's mission-critical identity-management platform, coordinating teams across ", False), ("USA, Singapore and India", True), (".", False)])
bullet([("Shipped ", False), ("12 major releases", True), (" with zero P1 defects in scope across web and mobile.", False)])

project("Earlier Projects", "")
bullet([("OpenWave", True), (" (Telecom) — led server-side and performance delivery for an email-management product.", False)])
bullet([("Capita", True), (" — ETL/analytics delivery for the SIMS school information-management system.", False)])
bullet([("PSL ChemLMS", True), (" (Healthcare) — set up delivery and QA processes for a laboratory information system.", False)])

job_header("Agile Technologies India — Test Engineer", "Aug 2012 – Apr 2013")
bullet([("Led testing and UAT coordination for the ", False), ("AOS Ware", True), (" e-commerce platform.", False)])

job_header("Jabil Circuit India — Assistant Test Engineer (Test Lead, CISCO IP Phone)", "Apr 2011 – Aug 2012")
bullet([("Test Lead for CISCO IP-Phone repair operations and CAT4K switch software; ", False), ("99.5% first-pass yield", True), (".", False)])

# ---- Certifications ----
heading("Certifications")
certs = [
    "Certified Scrum Master (CSM) — Persistent Systems",
    "FALCON Project Management Program",
    "Google Cloud — Generative AI Leader (2025)",
    "AI Prompt Specialist — Persistent Systems",
    "People Manager Essentials",
    "CCNA Training — SEED InfoTech",
]
ctable = doc.add_table(rows=0, cols=2)
for i in range(0, len(certs), 2):
    cells = ctable.add_row().cells
    for j in range(2):
        if i + j < len(certs):
            cp = cells[j].paragraphs[0]
            cp.paragraph_format.space_after = Pt(1)
            cr = cp.add_run("• " + certs[i + j])
            cr.font.size = Pt(9.8)

# ---- Education ----
heading("Education")
bullet([("PG Diploma in Advanced Business Computing", True), (" — C-DAC, Hyderabad (2011) — 60.44%", False)])
bullet([("B.E. Electronics & Telecommunication", True), (" — University of Pune (2010) — 64.13%", False)])

# ---- Additional ----
heading("Additional Information")
p = doc.add_paragraph()
add_runs(p, [
    ("Target Roles: ", True),
    ("Project Manager · Delivery Manager · Program Manager · Technical Program Manager · IT Project Manager     ", False),
    ("Location: ", True), ("Pune (open to relocation)     ", False),
    ("Languages: ", True), ("English, Hindi, Marathi", False),
])

doc.save(OUT)
print(f"DOCX created: {OUT}")
