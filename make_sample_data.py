"""Creates demo files in ./sample_data  (fictional company: Apex Digital Solutions)."""
from pathlib import Path

from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

OUT = Path(__file__).parent / "sample_data"
OUT.mkdir(exist_ok=True)


def company_profile():
    d = Document()
    d.add_heading("Apex Digital Solutions - Company Profile", 0)
    d.add_heading("About Us", 1)
    d.add_paragraph(
        "Apex Digital Solutions was founded in 2012 and is headquartered in Kathmandu, Nepal, with delivery "
        "centres in Bangalore and Singapore. We employ over 450 professionals, including 60 certified cloud "
        "architects. We serve more than 120 enterprise customers in banking, telecom, healthcare and government.")
    d.add_heading("Products and Services", 1)
    d.add_paragraph(
        "Our flagship product, ApexFlow, is a cloud-based workflow and case-management platform. We also offer "
        "managed cloud services, custom software development, data analytics and 24x7 application support.")
    d.add_heading("Implementation Methodology", 1)
    d.add_paragraph(
        "We follow a phased delivery model: Discovery (2 weeks), Design (3 weeks), Build and Configure "
        "(4-6 weeks), User Acceptance Testing (2 weeks) and Go-Live with hypercare (4 weeks). A typical "
        "end-to-end ApexFlow implementation takes 8 to 12 weeks. Every project has a dedicated Project Manager, "
        "Solution Architect and Customer Success Manager.")
    d.add_heading("Support and SLA", 1)
    d.add_paragraph(
        "We provide 24x7x365 support through a follow-the-sun model. Severity 1 incidents receive a response "
        "within 15 minutes and a resolution target of 4 hours. Severity 2 incidents receive a response within "
        "1 hour. Platform availability is guaranteed at 99.95% per month, with service credits of up to 25% of "
        "the monthly fee if the SLA is missed.")
    d.add_heading("Pricing Model", 1)
    d.add_paragraph(
        "ApexFlow is priced per user per month on an annual subscription, with volume discounts above 500 users. "
        "One-time implementation fees are quoted as fixed price based on scope. Payment terms are net 30 days. "
        "Prices are held firm for 12 months.")
    d.add_heading("Customer References", 1)
    t = d.add_table(rows=1, cols=3)
    t.style = "Light Grid Accent 1"
    for i, h in enumerate(["Customer", "Industry", "Engagement"]):
        t.rows[0].cells[i].text = h
    for row in [
        ("Himal Bank", "Banking", "Loan-origination workflow, 3,000 users, live since 2021"),
        ("Everest Telecom", "Telecom", "Customer-complaint case management, 1,200 users, live since 2022"),
        ("Ministry Digital Portal", "Government", "Citizen service request platform, 5 million citizens, live since 2023"),
    ]:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = v
    d.save(OUT / "Apex_Company_Profile.docx")


def security_pdf():
    ss = getSampleStyleSheet()
    doc = SimpleDocTemplate(str(OUT / "Apex_Security_Whitepaper.pdf"))
    s = [Paragraph("Apex Digital Solutions - Information Security Whitepaper", ss["Title"]), Spacer(1, 12)]
    sections = {
        "Certifications and Compliance": (
            "Apex holds ISO/IEC 27001:2022 certification and a SOC 2 Type II attestation, both audited annually by "
            "independent third parties. We are GDPR compliant and act as a data processor under signed Data "
            "Processing Agreements. ISO 9001:2015 covers our delivery processes."),
        "Data Protection": (
            "All customer data is encrypted at rest using AES-256 and in transit using TLS 1.2 or higher. "
            "Encryption keys are managed in a hardware-backed key management service and rotated every 12 months. "
            "Customer data is logically isolated per tenant. Data is hosted in AWS regions Mumbai and Singapore; "
            "customers can choose their data-residency region."),
        "Access Control": (
            "Multi-factor authentication is mandatory for all employees and for all administrative access. "
            "We follow the principle of least privilege with quarterly access reviews. Single sign-on via SAML 2.0 "
            "and OpenID Connect is supported for customers. Role-based access control is built into ApexFlow."),
        "Vulnerability and Penetration Testing": (
            "Independent penetration tests are performed at least annually and after every major release. "
            "Automated vulnerability scans run weekly. Critical vulnerabilities are patched within 72 hours and "
            "high-severity vulnerabilities within 14 days."),
        "Business Continuity and Disaster Recovery": (
            "Our disaster recovery plan targets a Recovery Point Objective (RPO) of 15 minutes and a Recovery Time "
            "Objective (RTO) of 4 hours. Backups are taken every 6 hours, encrypted, and stored in a secondary "
            "region. The DR plan is tested twice a year."),
        "Incident Response": (
            "We operate a 24x7 Security Operations Centre. Customers are notified of confirmed security incidents "
            "affecting their data within 24 hours. Post-incident reports are provided within 5 business days."),
        "Insurance": (
            "Apex maintains cyber liability insurance of USD 5 million and professional indemnity insurance of "
            "USD 3 million."),
    }
    for h, txt in sections.items():
        s += [Paragraph(h, ss["Heading2"]), Paragraph(txt, ss["BodyText"]), Spacer(1, 8)]
    doc.build(s)


def past_responses_xlsx():
    wb = Workbook()
    ws = wb.active
    ws.title = "Past RFP Answers"
    ws.append(["Question", "Approved Answer", "Category"])
    rows = [
        ("Do you support integration with third-party systems?",
         "Yes. ApexFlow exposes a documented REST API and webhooks, and offers pre-built connectors for SAP, "
         "Salesforce, Microsoft 365 and common core-banking systems.", "Technical"),
        ("Do you provide training to our staff?",
         "Yes. We provide role-based training (administrator, power user, end user) delivered on-site or virtually, "
         "plus recorded videos and a searchable knowledge base. Training for up to 50 users is included in the "
         "implementation fee.", "Delivery"),
        ("Do you offer a mobile application?",
         "Yes. ApexFlow provides native iOS and Android apps with offline mode and biometric login.", "Product"),
        ("What is your uptime history?",
         "Measured availability for the last 12 months was 99.98%.", "Operations"),
    ]
    for r in rows:
        ws.append(r)
    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 90
    wb.save(OUT / "Past_RFP_Answers.xlsx")


def sample_rfp():
    wb = Workbook()
    ws = wb.active
    ws.title = "Vendor Questionnaire"
    ws["A1"] = "Request for Proposal - Workflow Platform - Vendor Questionnaire"
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([])
    ws.append(["Ref", "Section", "Question", "Vendor Response"])
    for c in ws[3]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    qs = [
        ("1.1", "Company", "Provide a brief overview of your company, including year founded, headquarters and number of employees."),
        ("1.2", "Company", "List three customer references with similar scope and scale."),
        ("2.1", "Security", "Do you hold ISO 27001 or SOC 2 certifications? Please provide details."),
        ("2.2", "Security", "Describe how customer data is encrypted at rest and in transit."),
        ("2.3", "Security", "Is multi-factor authentication enforced for administrative access?"),
        ("2.4", "Security", "How often do you conduct independent penetration testing and how quickly are critical vulnerabilities remediated?"),
        ("2.5", "Security", "Within what time frame will you notify us of a security incident affecting our data?"),
        ("3.1", "Continuity", "What are your RPO and RTO targets and how often is the DR plan tested?"),
        ("3.2", "Continuity", "What availability SLA do you offer and what remedies apply if it is missed?"),
        ("4.1", "Delivery", "Describe your implementation methodology and typical timeline."),
        ("4.2", "Delivery", "What training will you provide to our staff?"),
        ("5.1", "Commercial", "Describe your pricing model and payment terms."),
        ("5.2", "Commercial", "What level of cyber liability insurance do you carry?"),
        ("6.1", "Compliance", "Do you hold FedRAMP authorization?"),
        ("6.2", "Compliance", "Please attach audited financial statements for the last three fiscal years."),
    ]
    for q in qs:
        ws.append([q[0], q[1], q[2], None])
    for row in ws.iter_rows(min_row=4):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 65
    ws.column_dimensions["D"].width = 60
    wb.save(OUT / "Sample_RFP_Questionnaire.xlsx")


if __name__ == "__main__":
    company_profile()
    security_pdf()
    past_responses_xlsx()
    sample_rfp()
    print("Sample data written to", OUT)
