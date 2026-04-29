from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parent
OUT = ROOT / "School-Management-Software-Documentation.docx"
IMAGE = ROOT / "doc-assets" / "school-management-dashboard.png"

NAVY = "151B4F"
BLUE = "2848B9"
TEAL = "0F9F8D"
GOLD = "D99124"
INK = "172033"
MUTED = "5D6880"
LIGHT = "F4F7FB"


def set_para_shading(paragraph, fill):
    p_pr = paragraph._p.get_or_add_pPr()
    shd = p_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        p_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_para_left_border(paragraph, color):
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = p_pr.find(qn("w:pBdr"))
    if p_bdr is None:
        p_bdr = OxmlElement("w:pBdr")
        p_pr.append(p_bdr)
    left = p_bdr.find(qn("w:left"))
    if left is None:
        left = OxmlElement("w:left")
        p_bdr.append(left)
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), "18")
    left.set(qn("w:space"), "8")
    left.set(qn("w:color"), color)


def configure_styles(doc):
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Arial"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(INK)
    normal.paragraph_format.line_spacing = 1.08
    normal.paragraph_format.space_after = Pt(7)

    for name, size, color in (
        ("Heading 1", 19, BLUE),
        ("Heading 2", 14, NAVY),
        ("Heading 3", 11.5, INK),
    ):
        style = styles[name]
        style.font.name = "Arial"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(12 if name == "Heading 1" else 7)
        style.paragraph_format.space_after = Pt(5)
        style.paragraph_format.keep_with_next = True


def add_heading(doc, text, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    p.add_run(text)
    return p


def add_body(doc, text, space_after=7):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.font.size = Pt(10.3)
    run.font.color.rgb = RGBColor.from_string(INK)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Inches(0.24)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    run.font.size = Pt(10)
    return p


def add_numbered(doc, title, text):
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.left_indent = Inches(0.24)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(10.2)
    r2 = p.add_run(f" - {text}")
    r2.font.size = Pt(10.2)


def add_callout(doc, title, body, fill="EAF8F5", color=TEAL):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.12)
    p.paragraph_format.right_indent = Inches(0.12)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(10)
    set_para_shading(p, fill)
    set_para_left_border(p, color)
    r = p.add_run(f"{title}: ")
    r.bold = True
    r.font.color.rgb = RGBColor.from_string(color)
    r.font.size = Pt(10.5)
    b = p.add_run(body)
    b.font.size = Pt(10)
    return p


def add_metric_line(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(14)
    set_para_shading(p, LIGHT)
    items = [
        ("18+", "Core modules"),
        ("24/7", "Parent access"),
        ("100%", "Digital records"),
        ("India-ready", "Fees, UPI, WhatsApp, reports"),
    ]
    for idx, (value, label) in enumerate(items):
        r = p.add_run(value)
        r.bold = True
        r.font.size = Pt(12.5)
        r.font.color.rgb = RGBColor.from_string(BLUE)
        p.add_run(f" {label}")
        if idx < len(items) - 1:
            sep = p.add_run("   |   ")
            sep.font.color.rgb = RGBColor.from_string(MUTED)


def add_image_alt_text(doc, alt_text):
    for inline in doc.inline_shapes:
        doc_pr = inline._inline.docPr
        doc_pr.set("descr", alt_text)
        doc_pr.set("title", "School management dashboard illustration")


def build_doc():
    doc = Document()
    configure_styles(doc)

    section = doc.sections[0]
    section.top_margin = Inches(0.68)
    section.bottom_margin = Inches(0.68)
    section.left_margin = Inches(0.78)
    section.right_margin = Inches(0.78)

    header = section.header.paragraphs[0]
    header.text = "School Management Software Documentation"
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    header.runs[0].font.size = Pt(8.5)
    header.runs[0].font.color.rgb = RGBColor.from_string(MUTED)

    footer = section.footer.paragraphs[0]
    footer.text = "Prepared for school ERP planning and implementation"
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.runs[0].font.size = Pt(8.5)
    footer.runs[0].font.color.rgb = RGBColor.from_string(MUTED)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(18)
    title.paragraph_format.space_after = Pt(8)
    run = title.add_run("School Management Software\nin India")
    run.bold = True
    run.font.size = Pt(30)
    run.font.color.rgb = RGBColor.from_string(NAVY)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_after = Pt(14)
    run = subtitle.add_run(
        "Complete documentation for admissions, fees, academics, staff, parents, transport, library, inventory, and daily school operations."
    )
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor.from_string(MUTED)

    if IMAGE.exists():
        image_para = doc.add_paragraph()
        image_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        image_para.add_run().add_picture(str(IMAGE), width=Inches(5.8))

    add_metric_line(doc)
    doc.add_page_break()

    add_heading(doc, "Contents", 1)
    for item in [
        "Product overview",
        "Key users and permissions",
        "Complete module catalogue",
        "Operational workflows",
        "Implementation plan",
        "Reports, security, and India readiness",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "Product Overview", 1)
    add_body(
        doc,
        "School Management Software is an all-in-one system that helps schools replace paper registers, manual fee records, disconnected spreadsheets, and scattered communication channels with a single secure platform. It supports school administrators, principals, teachers, accountants, transport managers, librarians, front desk teams, parents, and students.",
    )
    add_body(
        doc,
        "The platform is suitable for pre-schools, CBSE schools, ICSE schools, state-board schools, coaching institutes, colleges, and multi-branch education groups. It brings academic, administrative, financial, and parent-facing processes into one connected school ERP.",
    )
    add_callout(
        doc,
        "Primary outcome",
        "The school gets one accurate source of truth for student information, fee status, attendance, exam performance, staff activity, transport routes, inventory, and parent communication.",
    )

    add_heading(doc, "Key Users and Access", 1)
    users = [
        ("Management", "Review admissions, fee collection, attendance, payroll, transport, and MIS reports."),
        ("Administration", "Configure academic year, classes, sections, roles, notices, documents, and daily operations."),
        ("Teachers", "Mark attendance, assign homework, enter marks, share learning material, and communicate remarks."),
        ("Parents and Students", "View fees, homework, attendance, results, notices, transport updates, and learning resources."),
        ("Accounts Team", "Collect fees, print receipts, track concessions and dues, reconcile collections, and prepare financial reports."),
        ("Transport Team", "Manage routes, stops, vehicles, drivers, pickup-drop records, transport fees, and GPS visibility."),
    ]
    for name, desc in users:
        add_heading(doc, name, 3)
        add_body(doc, desc, space_after=5)

    doc.add_page_break()

    add_heading(doc, "Complete Module Catalogue", 1)
    modules = [
        ("Online Registration & Admission", "Capture enquiries, application forms, admission documents, interview status, fee confirmation, and student profile creation."),
        ("Fee Management", "Create fee structures, collect instalments, apply concessions, track dues, print receipts, and send payment reminders."),
        ("Library Management", "Manage book catalogues, issue-return records, fines, stock availability, barcode labels, and reading history."),
        ("Learning Management System", "Share study material, video lessons, assignments, online tests, notes, question banks, and academic resources."),
        ("ID Card Printing", "Generate student and staff ID cards with photos, admission numbers, class details, QR codes, and emergency contacts."),
        ("Accounting", "Record income, expenses, fee collections, vendor payments, ledgers, day books, cash books, and financial summaries."),
        ("Staff Information Management", "Maintain staff profiles, documents, qualifications, workload, attendance, leave records, and salary information."),
        ("WhatsApp Integration", "Send admission updates, fee reminders, homework alerts, circulars, exam notices, and emergency messages."),
        ("Student Information System", "Store personal details, guardian data, documents, medical notes, class history, attendance, and academic progress."),
        ("Front Desk Management", "Track enquiries, visitors, gate passes, appointments, complaints, callbacks, and admission follow-ups."),
        ("Daily Homework on App", "Teachers post homework, attachments, and remarks; parents and students view updates instantly on mobile."),
        ("Exam & Result Management", "Plan exams, enter marks, define grading systems, publish results, and analyze class performance."),
        ("Payroll & Leave Management", "Manage leave applications, salary calculation, allowances, deductions, payslips, and payroll reports."),
        ("Inventory & Tuck Shop Management", "Track uniforms, books, stationery, tuck shop stock, purchases, sales, suppliers, billing, and low-stock alerts."),
        ("Attendance Management", "Mark student and staff attendance manually, by biometric device, RFID, QR code, or mobile app, with absence alerts."),
        ("Transport Management & GPS", "Manage routes, stops, vehicles, drivers, transport fees, pickup-drop mapping, and live GPS tracking."),
        ("All-in-One School ERP", "Connect academic, administrative, communication, accounting, and reporting workflows in one platform."),
        ("Mobile App Access", "Provide separate app access for parents, students, teachers, and management with role-based permissions."),
    ]
    for name, purpose in modules:
        add_heading(doc, name, 3)
        add_body(doc, purpose, space_after=4)

    add_heading(doc, "Operational Workflows", 1)
    workflows = [
        ("Admission", "Enquiry, application, document upload, interview, fee payment, student profile creation.", "Confirmed admission record and student ID."),
        ("Fees", "Fee structure setup, payment collection, receipt generation, concession, dues tracking.", "Daily collection report, pending dues report, parent receipt."),
        ("Attendance", "Daily class attendance, late mark, leave entry, absence notification.", "Class-wise, student-wise, and monthly attendance reports."),
        ("Exams", "Exam schedule, marks entry, grade setup, result review, report card publishing.", "Report cards, topper lists, subject analysis, performance charts."),
        ("Transport", "Route creation, vehicle assignment, GPS tracking, pickup-drop point mapping.", "Route sheet, vehicle report, parent live-tracking view."),
    ]
    for name, process, output in workflows:
        add_heading(doc, name, 3)
        add_body(doc, f"Process: {process}", space_after=2)
        add_body(doc, f"Output: {output}", space_after=7)

    add_heading(doc, "Implementation Plan", 1)
    for title, text in [
        ("Requirement Study", "Collect school structure, class details, fee plans, existing student data, staff records, and reporting needs."),
        ("Data Migration", "Import students, parents, staff, fee balances, transport routes, library inventory, and academic setup."),
        ("Configuration", "Configure roles, permissions, academic year, SMS or WhatsApp templates, receipt formats, ID card design, and app access."),
        ("Training", "Train admin, accounts team, teachers, front desk, transport staff, and management users with real school workflows."),
        ("Go Live and Support", "Run live operations, verify reports, support daily users, and improve workflow adoption across departments."),
    ]:
        add_numbered(doc, title, text)

    doc.add_page_break()

    add_heading(doc, "Reports, Benefits, and Security", 1)
    add_heading(doc, "Reports", 2)
    for item in [
        "Admission enquiry and conversion report",
        "Fee collection and pending dues report",
        "Attendance and leave report",
        "Exam analysis and report cards",
        "Transport, library, inventory, and payroll reports",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "School Benefits", 2)
    for item in [
        "Less paperwork and fewer manual errors",
        "Better parent communication",
        "Faster fee collection and transparent accounting",
        "Centralized data for management decisions",
        "Improved staff productivity",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "Security", 2)
    for item in [
        "Role-based access control",
        "Data backup and recovery process",
        "Login history and activity tracking",
        "Secure parent and staff app access",
        "Controlled export permissions",
    ]:
        add_bullet(doc, item)

    add_heading(doc, "Indian School Readiness", 1)
    add_callout(
        doc,
        "Recommended platform capabilities",
        "Support Indian academic sessions, admission numbers, class-section structures, transport fee mapping, fee instalments, concession categories, receipt printing, WhatsApp updates, UPI payment support, multilingual templates, and board-specific report card formats.",
        fill="FFF6E6",
        color=GOLD,
    )

    add_heading(doc, "Suggested Success Metrics", 2)
    for metric in [
        "Admission enquiry follow-up time reduced by 50%.",
        "Monthly fee reconciliation completed within one working day.",
        "Daily attendance alerts sent before the first half of the school day.",
        "Report cards generated without manual spreadsheet consolidation.",
        "Parent communication moved from scattered calls to tracked app and WhatsApp updates.",
    ]:
        add_bullet(doc, metric)

    add_image_alt_text(doc, "Illustration of a school management software dashboard with school ERP modules.")

    doc.core_properties.title = "School Management Software in India - Full Documentation"
    doc.core_properties.subject = "School ERP documentation"
    doc.core_properties.author = "Codex"
    doc.core_properties.comments = "Generated documentation file with embedded dashboard illustration."
    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    print(build_doc())
