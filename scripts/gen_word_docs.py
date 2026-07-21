#!/usr/bin/env python3
"""Generate Word documents for the IT Transition suite."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__)))
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
from config import *

PROJECT_DIR = Path(__file__).parent.parent
OUT = PROJECT_DIR / WORD_OUTPUT
OUT.mkdir(parents=True, exist_ok=True)

NAVY_HEX = "1F3864"
BLUE_HEX = "4472C4"


def set_cell_shading(cell, color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def styled_doc(title_text):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)
    style.paragraph_format.space_after = Pt(4)
    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
    h = doc.add_heading(title_text, level=0)
    h.runs[0].font.color.rgb = RGBColor.from_string(NAVY_HEX)
    p = doc.add_paragraph()
    p.add_run(PROJECT_NAME).bold = True
    p.add_run(f"\n{CUSTOMER}")
    p.add_run(f"\nPrepared: {START_DATE.strftime('%B %Y')}")
    p.add_run(f"\nDuration: {TRANSITION_DURATION_WEEKS} Weeks")
    p.add_run(f"\nService: {SERVICE}")
    doc.add_paragraph()
    return doc


def add_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(9)
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_cell_shading(cell, BLUE_HEX)
    for r_idx, row_data in enumerate(rows):
        for c_idx, val in enumerate(row_data):
            cell = table.rows[r_idx + 1].cells[c_idx]
            cell.text = str(val)
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)
            if r_idx % 2 == 1:
                set_cell_shading(cell, "F2F2F2")
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Inches(w)
    return table


def h2(doc, text):
    h = doc.add_heading(text, level=2)
    h.runs[0].font.color.rgb = RGBColor.from_string(BLUE_HEX)

def h3(doc, text):
    h = doc.add_heading(text, level=3)
    h.runs[0].font.color.rgb = RGBColor.from_string(NAVY_HEX)

def bullets(doc, items):
    for item in items:
        doc.add_paragraph(item, style="List Bullet")


# ═══════════════════════════════════════════════════════════════
# 1. Transition Plan Document
# ═══════════════════════════════════════════════════════════════
def gen_transition_plan():
    doc = styled_doc("Transition Plan Document")

    doc.add_heading("Table of Contents", level=1).runs[0].font.color.rgb = RGBColor.from_string(NAVY_HEX)
    for item in ["1. Executive Summary", "2. Scope & Objectives", "3. Transition Approach",
                 "4. Application Portfolio", "5. Team Structure",
                 "6. Knowledge Transfer Strategy", "7. Risk Management",
                 "8. Governance Framework", "9. Communication Plan",
                 "10. Quality Assurance", "11. Success Criteria & Exit Gates",
                 "12. Assumptions & Constraints", "13. Appendices", "14. Document Sign-Off"]:
        doc.add_paragraph(item, style="List Number")

    h2(doc, "1. Executive Summary")
    doc.add_paragraph(
        f"This document outlines the transition plan for {SERVICE} from the incumbent vendor "
        f"to the new support team at {CUSTOMER}. The transition spans {TRANSITION_DURATION_WEEKS} weeks "
        f"({START_DATE.strftime('%d %B %Y')} to {week_end(10).strftime('%d %B %Y')}) across "
        f"{len(APPLICATIONS)} critical banking applications, involving {len(INCUMBENT_TEAM)} incumbent "
        f"resources and {len(NEW_TEAM)} new team members operating across India, UK, and US time zones.")
    doc.add_paragraph(
        "The transition follows a three-phase methodology: Transition Preparation (Weeks 1-3), "
        "Knowledge Acquisition (Weeks 4-7), and Transition Closure & Hypercare (Weeks 8-10). "
        "This approach ensures structured knowledge transfer, validated competency, and "
        "uninterrupted service continuity for all production systems.")

    h2(doc, "2. Scope & Objectives")
    h3(doc, "2.1 In Scope")
    bullets(doc, [
        "Application support (L1/L2/L3) for all 8 applications",
        "Incident, Problem, Change, and Release management processes",
        "Minor enhancements and BAU change requests",
        "Batch operations (EOD/BOD), monitoring, and alerting",
        "Stakeholder communication and escalation management",
        "SLA adherence and service-level reporting",
        "Documentation: SOPs, Runbooks, Architecture diagrams",
    ])
    h3(doc, "2.2 Out of Scope")
    bullets(doc, [
        "Major application re-architecture or replatforming",
        "Infrastructure migration (servers, networks, data centers)",
        "Licensing renegotiation or vendor contract changes",
        "End-user training for business stakeholders",
    ])
    h3(doc, "2.3 Objectives")
    bullets(doc, [
        "Zero unplanned outages during transition period",
        "100% knowledge transfer completion across all applications",
        "All new team members pass competency assessment (≥70% score)",
        "SLA adherence maintained at ≥99% throughout transition",
        "Complete documentation handover with sign-off",
    ])

    h2(doc, "3. Transition Approach")
    doc.add_paragraph(
        "The transition follows an industry-standard three-phase methodology aligned with "
        "ITIL best practices and proven frameworks from large-scale IT transitions.")
    rows = [[p["short"], f"Weeks {p['weeks'][0]}-{p['weeks'][1]}",
             p["start"].strftime("%d-%b-%Y"), p["end"].strftime("%d-%b-%Y")] for p in PHASES]
    add_table(doc, ["Phase", "Weeks", "Start", "End"], rows, [2.5, 1.2, 1.5, 1.5])

    doc.add_paragraph()
    h3(doc, "3.1 Phase 1 — Transition Preparation (Weeks 1-3)")
    bullets(doc, [
        "Onboarding and access provisioning for all new team members",
        "Documentation inventory and baseline assessment",
        "Application landscape walkthrough and architecture overview",
        "Transition governance setup (meetings, RACI, escalation paths)",
        "Tool setup: ITSM, monitoring, CI/CD, knowledge base access",
        "Phase 1 Gate Review: readiness checklist sign-off",
    ])
    h3(doc, "3.2 Phase 2 — Knowledge Acquisition (Weeks 4-7)")
    bullets(doc, [
        "Structured KT sessions (classroom, walkthrough, hands-on labs)",
        "Application-specific deep dives per the KT curriculum",
        "Shadow support: new team observes incumbent handling live tickets",
        "Reverse shadow: new team handles tickets under incumbent supervision",
        "Knowledge assessments (written, practical, scenario-based)",
        "Phase 2 Gate Review: competency threshold validation (≥70%)",
    ])
    h3(doc, "3.3 Phase 3 — Transition Closure & Hypercare (Weeks 8-10)")
    bullets(doc, [
        "New team operates independently with incumbent on standby",
        "Hypercare monitoring: MTTR, MTTA, FCR, SLA adherence",
        "Reverse KT validation sessions",
        "Exit criteria sign-off across all domains",
        "Formal transition closure and handover documentation",
        "Lessons learned and transition completion report",
    ])

    h2(doc, "4. Application Portfolio")
    add_table(doc, ["ID", "Application", "Complexity", "Priority"],
              [[a["id"], a["name"], a["complexity"], a["priority"]] for a in APPLICATIONS],
              [0.7, 2.5, 1.2, 1.0])

    h2(doc, "5. Team Structure")
    h3(doc, "5.1 Incumbent Team")
    add_table(doc, ["Name", "Role", "TZ", "Apps"],
              [[m["name"], m["role"], m["tz"], ", ".join(m["apps"])] for m in INCUMBENT_TEAM],
              [1.8, 2.0, 1.0, 1.8])
    doc.add_paragraph()
    h3(doc, "5.2 New Team")
    add_table(doc, ["Name", "Role", "TZ", "Apps"],
              [[m["name"], m["role"], m["tz"], ", ".join(m["apps"])] for m in NEW_TEAM],
              [1.8, 2.0, 1.0, 1.8])

    h2(doc, "6. Knowledge Transfer Strategy")
    doc.add_paragraph(
        "Knowledge transfer follows a progressive methodology: Learn → Observe → Practice → Validate.")
    add_table(doc, ["Method", "Content", "Timeline"], [
        ["Classroom / Presentation", "Architecture, process flows, business context", "Weeks 4-5"],
        ["Walkthrough / Demo", "Live system navigation, tool usage, config", "Weeks 4-6"],
        ["Hands-on Lab", "Guided exercises on non-prod environments", "Weeks 5-7"],
        ["Shadow Support", "Observe incumbent handling production tickets", "Weeks 5-7"],
        ["Reverse Shadow", "Handle tickets under incumbent supervision", "Weeks 7-9"],
        ["Documentation Review", "SOPs, runbooks, architecture docs", "Weeks 2-7"],
    ], [2.0, 3.0, 1.5])

    h2(doc, "7. Risk Management")
    doc.add_paragraph("Risks tracked in RAID Log (Excel), reviewed weekly. Key risk categories:")
    add_table(doc, ["Risk", "Impact", "Mitigation"], [
        ["Knowledge gaps in complex applications", "High", "Extended KT + supplementary sessions"],
        ["Incumbent resource availability", "High", "Contractual SLA for incumbent participation"],
        ["Access provisioning delays", "Medium", "Early submission; daily follow-up tracker"],
        ["Time zone overlap constraints", "Medium", "Optimized calendar with overlap windows"],
        ["Scope creep during transition", "Low", "Change control board; documented scope"],
    ], [2.5, 1.0, 3.0])

    h2(doc, "8. Governance Framework")
    add_table(doc, ["Meeting", "Frequency", "Day", "Time"],
              [[g["name"], g["freq"], g["day"], g["time"]] for g in GOVERNANCE_MEETINGS],
              [1.8, 1.0, 1.0, 2.8])

    h2(doc, "9. Communication Plan")
    add_table(doc, ["Communication", "Frequency", "Audience", "Channel"], [
        ["Daily Standup Notes", "Daily", "All Team", "Email / Teams"],
        ["Weekly Status Report", "Weekly (Fri)", "Stakeholders", "Email + PPT"],
        ["Steering Committee Deck", "Weekly (Thu)", "Exec Sponsors", "Presentation"],
        ["Risk Alert", "As needed", "Transition Lead", "Email"],
        ["Phase Gate Review", "End of Phase", "All Stakeholders", "Formal Meeting"],
        ["Transition Completion Report", "Once (W10)", "All", "Document"],
    ], [2.2, 1.3, 1.5, 1.5])

    h2(doc, "10. Quality Assurance")
    bullets(doc, [
        "Knowledge assessments at end of each KT phase (pass threshold: 70%)",
        "Shadow support observation scoring by incumbent SMEs",
        "Reverse shadow ticket resolution audit (accuracy, SLA adherence)",
        "Weekly quality reviews of documentation completeness",
        "Hypercare metrics monitoring against defined targets",
        "Post-transition satisfaction survey for customer stakeholders",
    ])

    h2(doc, "11. Success Criteria & Exit Gates")
    add_table(doc, ["Gate", "Criteria"], [
        ["Phase 1 Gate", "All access provisioned, baseline assessment done, governance established"],
        ["Phase 2 Gate", "All KT sessions complete, assessments passed (≥70%), shadow support signed off"],
        ["Phase 3 Gate", "Hypercare metrics within target, all exit criteria met, formal sign-off"],
    ], [1.5, 5.0])

    h2(doc, "12. Assumptions & Constraints")
    h3(doc, "Assumptions")
    bullets(doc, [
        "Incumbent team available for full 10-week transition period",
        "Customer provides timely access and environment provisioning",
        "No major application changes during transition window",
        "All KT sessions conducted remotely via approved collaboration tools",
        "Customer SPOC available for escalation within 4 business hours",
    ])
    h3(doc, "Constraints")
    bullets(doc, [
        "Remote-only KT (no on-site visits)",
        "Three time zones with limited overlap windows",
        "Incumbent contractual obligation ends at Week 10",
        "No dedicated test environment for certain legacy modules",
    ])

    h2(doc, "13. Appendices")
    doc.add_paragraph("A. Detailed KT Curriculum — see KT_Tracker.xlsx")
    doc.add_paragraph("B. RACI Matrix — see RAID_Log.xlsx (RACI Matrix sheet)")
    doc.add_paragraph("C. Full Risk Register — see RAID_Log.xlsx")
    doc.add_paragraph("D. Application Architecture Diagrams — to be provided by incumbent")
    doc.add_paragraph("E. Environment Details — see Operational_Trackers.xlsx")

    h2(doc, "14. Document Sign-Off")
    add_table(doc, ["Role", "Name", "Signature", "Date"], [
        ["Transition Lead (New)", "", "", ""],
        ["Incumbent Lead", "", "", ""],
        ["Customer SPOC", "", "", ""],
        ["Program Director", "", "", ""],
        ["Account Manager", "", "", ""],
    ], [2.0, 2.0, 1.5, 1.5])

    doc.save(str(OUT / "Transition_Plan_Document.docx"))
    print("  ✓ Transition_Plan_Document.docx")


# ═══════════════════════════════════════════════════════════════
# 2. SOP Template
# ═══════════════════════════════════════════════════════════════
def gen_sop_template():
    doc = styled_doc("Standard Operating Procedure — Template")

    h2(doc, "Document Control")
    add_table(doc, ["Field", "Value"], [
        ["SOP ID", "SOP-[APP]-[NNN]"], ["Title", "[Procedure Title]"],
        ["Application", "[Application Name]"], ["Version", "1.0"],
        ["Author", "[Author Name]"], ["Reviewer", "[Reviewer Name]"],
        ["Approver", "[Approver Name]"], ["Effective Date", "[DD-MMM-YYYY]"],
        ["Review Frequency", "Quarterly"], ["Classification", "Internal / Confidential"],
    ], [2.0, 5.0])

    h2(doc, "1. Purpose")
    doc.add_paragraph("[Describe the purpose of this SOP and the process it governs.]")

    h2(doc, "2. Scope")
    doc.add_paragraph("[Define what is in scope and out of scope for this procedure.]")

    h2(doc, "3. Roles & Responsibilities")
    add_table(doc, ["Role", "Responsibility"], [
        ["[Role 1]", "[Responsibilities]"], ["[Role 2]", "[Responsibilities]"],
    ], [2.0, 5.0])

    h2(doc, "4. Prerequisites")
    bullets(doc, ["[Access requirement 1]", "[Tool/system requirement]", "[Approval needed]"])

    h2(doc, "5. Procedure Steps")
    add_table(doc, ["Step #", "Action", "Expected Result", "Tool/Screen", "Notes"], [
        [str(i), "[Step description]", "[Expected outcome]", "[Tool/screen]", "[Notes]"]
        for i in range(1, 6)
    ], [0.6, 2.5, 1.8, 1.3, 1.3])

    h2(doc, "6. Exception Handling")
    add_table(doc, ["Scenario", "Resolution", "Escalation"], [
        ["[Exception scenario 1]", "[Resolution steps]", "[Escalation path]"],
        ["[Exception scenario 2]", "[Resolution steps]", "[Escalation path]"],
    ], [2.5, 2.5, 2.0])

    h2(doc, "7. Verification & Validation")
    doc.add_paragraph("[Describe how to verify the procedure was executed correctly.]")

    h2(doc, "8. Related Documents")
    bullets(doc, ["[Runbook reference]", "[Architecture diagram]", "[Other SOP references]"])

    h2(doc, "9. Revision History")
    add_table(doc, ["Version", "Date", "Author", "Change Description"], [
        ["1.0", START_DATE.strftime("%d-%b-%Y"), "[Author]", "Initial version"],
    ], [0.8, 1.5, 1.5, 3.5])

    doc.save(str(OUT / "SOP_Template.docx"))
    print("  ✓ SOP_Template.docx")


# ═══════════════════════════════════════════════════════════════
# 3. Runbook Template
# ═══════════════════════════════════════════════════════════════
def gen_runbook_template():
    doc = styled_doc("Runbook — Template")

    h2(doc, "Document Control")
    add_table(doc, ["Field", "Value"], [
        ["Runbook ID", "RB-[APP]-[NNN]"], ["Title", "[Runbook Title]"],
        ["Application", "[Application Name]"], ["Environment", "DEV / SIT / UAT / Pre-PROD / PROD"],
        ["Version", "1.0"], ["Author", "[Author Name]"],
        ["Last Tested", "[DD-MMM-YYYY]"], ["Classification", "Confidential"],
    ], [2.0, 5.0])

    h2(doc, "1. Overview")
    doc.add_paragraph("[Describe what this runbook covers and when to use it.]")

    h2(doc, "2. Trigger Conditions")
    add_table(doc, ["Trigger", "Source", "Severity"], [
        ["[Alert name / threshold]", "[Monitoring tool]", "[Severity]"],
        ["[Manual trigger condition]", "[Observation]", "[Severity]"],
    ], [3.0, 2.0, 1.5])

    h2(doc, "3. Pre-Execution Checks")
    bullets(doc, [
        "Verify alert is genuine (not false positive)",
        "Check current change calendar for related deployments",
        "Confirm environment access and credentials",
        "Notify on-call lead before executing in PROD",
    ])

    h2(doc, "4. Execution Steps")
    add_table(doc, ["Step", "Action / Command", "Expected Result", "Rollback"], [
        ["1", "[Command / action]", "[Expected output]", "[Rollback if fails]"],
        ["2", "[Command / action]", "[Expected output]", "[Rollback if fails]"],
        ["3", "[Command / action]", "[Expected output]", "[Rollback if fails]"],
        ["4", "[Verification step]", "[Expected state]", "N/A"],
    ], [0.5, 2.8, 2.0, 2.0])

    h2(doc, "5. Post-Execution Verification")
    bullets(doc, [
        "Verify application health checks pass",
        "Confirm monitoring alerts have cleared",
        "Validate end-to-end transaction flow",
        "Update incident ticket with resolution details",
    ])

    h2(doc, "6. Rollback Procedure")
    doc.add_paragraph("[Full rollback steps if execution causes degradation.]")

    h2(doc, "7. Escalation Matrix")
    add_table(doc, ["Level", "Contact", "Channel", "When"], [
        ["L1 — On-call Analyst", "[Name / rotation]", "[Phone / Teams]", "Immediate"],
        ["L2 — Application SME", "[Name]", "[Phone / Teams]", "Within 15 min"],
        ["L3 — Vendor / DBA", "[Name / team]", "[Phone / Teams]", "Within 30 min"],
        ["Management", "[Transition Lead]", "[Phone / Teams]", "P1 incidents only"],
    ], [1.8, 1.8, 1.5, 1.5])

    h2(doc, "8. Revision History")
    add_table(doc, ["Version", "Date", "Author", "Change Description"], [
        ["1.0", START_DATE.strftime("%d-%b-%Y"), "[Author]", "Initial version"],
    ], [0.8, 1.5, 1.5, 3.5])

    doc.save(str(OUT / "Runbook_Template.docx"))
    print("  ✓ Runbook_Template.docx")


# ═══════════════════════════════════════════════════════════════
# 4. Governance Deck Summary
# ═══════════════════════════════════════════════════════════════
def gen_governance_deck():
    doc = styled_doc("Governance Deck — Weekly Status Summary")

    h2(doc, "1. Executive Summary")
    add_table(doc, ["Item", "Detail"], [
        ["Overall RAG", "Green / Amber / Red"],
        ["Reporting Period", f"Week [N] ({START_DATE.strftime('%d %b')} — [end date])"],
        ["Phase", "[Current Phase]"],
        ["Key Highlights", "[2-3 bullet points]"],
        ["Escalations", "[Items requiring leadership attention]"],
    ], [2.0, 5.0])

    h2(doc, "2. Phase Progress")
    add_table(doc, ["Phase", "Weeks", "% Complete", "RAG", "Key Update"],
              [[p["short"], f"W{p['weeks'][0]}-W{p['weeks'][1]}", "[%]", "[G/A/R]", "[Key update]"]
               for p in PHASES], [1.8, 1.0, 1.0, 1.2, 2.5])

    h2(doc, "3. Application KT Status")
    add_table(doc, ["ID", "Application", "KT %", "RAG", "Notes"],
              [[a["id"], a["name"], "[%]", "[G/A/R]", "[status note]"] for a in APPLICATIONS],
              [0.7, 2.2, 0.8, 0.8, 3.0])

    h2(doc, "4. Key Milestones This Week")
    add_table(doc, ["Milestone", "Target Date", "Status", "Owner"], [
        ["[Milestone 1]", "[Date]", "[On Track / Delayed]", "[Owner]"],
        ["[Milestone 2]", "[Date]", "[On Track / Delayed]", "[Owner]"],
        ["[Milestone 3]", "[Date]", "[On Track / Delayed]", "[Owner]"],
    ], [2.5, 1.3, 1.3, 1.5])

    h2(doc, "5. Risks & Issues")
    add_table(doc, ["Type", "Description", "Severity", "Action", "Owner"], [
        ["Risk", "[R-001] [Description]", "High", "[Mitigation]", "[Owner]"],
        ["Issue", "[I-001] [Description]", "Medium", "[Resolution]", "[Owner]"],
    ], [0.7, 2.5, 0.8, 2.0, 1.0])

    h2(doc, "6. Resource Summary")
    add_table(doc, ["Team", "Total", "Active", "Notes"], [
        ["Incumbent Team", str(len(INCUMBENT_TEAM)), "[active count]", "[notes]"],
        ["New Team", str(len(NEW_TEAM)), "[active count]", "[notes]"],
    ], [1.8, 1.0, 1.0, 3.5])

    h2(doc, "7. Decisions Required")
    doc.add_paragraph("[List any decisions pending from leadership / customer]", style="List Bullet")

    h2(doc, "8. Plan for Next Week")
    doc.add_paragraph("[Key activities and focus areas for the coming week]", style="List Bullet")

    doc.save(str(OUT / "Governance_Deck_Summary.docx"))
    print("  ✓ Governance_Deck_Summary.docx")


# ═══════════════════════════════════════════════════════════════
# 5. Go-Live Checklist
# ═══════════════════════════════════════════════════════════════
def gen_go_live_checklist():
    doc = styled_doc("Go-Live Checklist")
    doc.add_paragraph(
        "This checklist must be completed on Go-Live day (start of Hypercare, Week 8). "
        "Each item requires sign-off from the designated owner before Go-Live declaration.")

    sections = [
        ("Pre Go-Live (T-1 Day)", [
            ("Confirm all access provisioned and tested for new team", "Transition Lead"),
            ("Verify monitoring dashboards accessible by new team", "DBA / Infra Lead"),
            ("Confirm escalation matrix distributed to all stakeholders", "Transition Lead"),
            ("Validate on-call rotation schedule published", "Operations Manager"),
            ("Confirm ITSM tool handover (queue routing, templates)", "Process Lead"),
            ("Final KT assessment results reviewed and approved", "KT Coordinator"),
            ("Backup communication channels tested (phone tree, Teams)", "Transition Lead"),
        ]),
        ("Go-Live Morning (Day 0)", [
            ("06:00 — Verify all batch jobs (EOD/BOD) completed", "DBA / Infra Lead"),
            ("07:00 — Confirm all application health checks green", "Application SME"),
            ("08:00 — New team logs into all production monitoring tools", "New Team Lead"),
            ("08:30 — Verify ticket queue routing to new team", "ITSM Admin"),
            ("09:00 — Formal Go-Live announcement to stakeholders", "Transition Lead"),
            ("09:00 — Incumbent team moves to standby / shadow mode", "Incumbent Lead"),
            ("09:30 — First live ticket assigned to new team", "Service Desk"),
        ]),
        ("Go-Live Day Monitoring", [
            ("Monitor first 5 tickets handled by new team", "Incumbent SME"),
            ("Hourly SLA adherence check for first 8 hours", "Quality Lead"),
            ("Verify no P1/P2 incidents within first 4 hours", "Operations Manager"),
            ("Confirm batch processing schedule for tonight's EOD", "DBA / Infra Lead"),
            ("End-of-day status call with all stakeholders", "Transition Lead"),
        ]),
        ("Post Go-Live (Day 1-3)", [
            ("Daily hypercare review meeting", "Transition Lead"),
            ("Review MTTR and MTTA for all resolved tickets", "Quality Lead"),
            ("Customer satisfaction pulse check", "Account Manager"),
            ("Update transition dashboard with Go-Live metrics", "PMO"),
            ("Confirm incumbent availability for escalation support", "Incumbent Lead"),
        ]),
    ]

    for section_name, items in sections:
        h2(doc, section_name)
        rows = [[it[0], it[1], "☐", "", ""] for it in items]
        add_table(doc, ["Item", "Owner", "Done", "Sign-Off", "Remarks"], rows,
                  [3.2, 1.3, 0.5, 1.0, 1.5])
        doc.add_paragraph()

    h2(doc, "Sign-Off")
    add_table(doc, ["Role", "Name", "Signature", "Date"], [
        ["Transition Lead", "", "", ""],
        ["Customer SPOC", "", "", ""],
        ["Operations Manager", "", "", ""],
    ], [2.0, 2.0, 1.5, 1.5])

    doc.save(str(OUT / "Go_Live_Checklist.docx"))
    print("  ✓ Go_Live_Checklist.docx")


# ═══════════════════════════════════════════════════════════════
# 6. Readiness Checklist
# ═══════════════════════════════════════════════════════════════
def gen_readiness_checklist():
    doc = styled_doc("Transition Readiness Checklist")
    doc.add_paragraph(
        "Validates end-of-Phase-2 readiness before entering Hypercare. "
        "All items must be Green or have an approved exception before Go-Live.")

    categories = [
        ("People Readiness", [
            "All new team members onboarded and active",
            "KT assessments passed (≥70%) for all assigned applications",
            "Shadow support completed for all P1/P2 applications",
            "Reverse shadow completed with satisfactory scores",
            "On-call rotation defined and published",
            "Escalation matrix finalized and communicated",
            "Buddy assignments confirmed for first 2 weeks of hypercare",
        ]),
        ("Process Readiness", [
            "Incident management process documented and tested",
            "Problem management process documented",
            "Change management process documented and CAB schedule set",
            "Release management process aligned with customer",
            "SLA definitions reviewed and agreed",
            "Escalation procedures tested with dry run",
            "Communication templates prepared (status reports, alerts)",
        ]),
        ("Technology Readiness", [
            "All environment access provisioned and tested",
            "ITSM tool configured (queues, SLAs, templates, routing)",
            "Monitoring and alerting tools accessible to new team",
            "CI/CD pipeline access and deployment procedures documented",
            "Database access provisioned (read + write as needed)",
            "VPN, AD, email, shared drives — all provisioned",
            "Knowledge base / Wiki accessible and populated",
        ]),
        ("Governance Readiness", [
            "Governance cadence established (Steering, Review, Standup)",
            "RACI matrix finalized and signed off",
            "RAID log up to date with all items addressed or mitigated",
            "Phase Gate Review conducted and approved",
            "Transition Plan signed off by all parties",
            "Customer formal acceptance of readiness",
        ]),
    ]

    for cat_name, items in categories:
        h2(doc, cat_name)
        rows = [[item, "☐ Green  ☐ Amber  ☐ Red", "", "", ""] for item in items]
        add_table(doc, ["Checklist Item", "Status", "Owner", "Evidence", "Remarks"], rows,
                  [2.8, 1.5, 1.0, 1.0, 1.2])
        doc.add_paragraph()

    h2(doc, "Overall Readiness Assessment")
    add_table(doc, ["Category", "RAG", "Completion %", "Remarks"], [
        ["People", "[G/A/R]", "[%]", ""],
        ["Process", "[G/A/R]", "[%]", ""],
        ["Technology", "[G/A/R]", "[%]", ""],
        ["Governance", "[G/A/R]", "[%]", ""],
        ["OVERALL", "[G/A/R]", "[%]", ""],
    ], [1.8, 1.0, 1.2, 3.5])

    doc.add_paragraph()
    h2(doc, "Sign-Off")
    add_table(doc, ["Role", "Name", "Signature", "Date"], [
        ["Transition Lead", "", "", ""],
        ["Incumbent Lead", "", "", ""],
        ["Customer SPOC", "", "", ""],
        ["Program Director", "", "", ""],
    ], [2.0, 2.0, 1.5, 1.5])

    doc.save(str(OUT / "Readiness_Checklist.docx"))
    print("  ✓ Readiness_Checklist.docx")


# ═══════════════════════════════════════════════════════════════
# 7. Transition Completion Checklist
# ═══════════════════════════════════════════════════════════════
def gen_completion_checklist():
    doc = styled_doc("Transition Completion Checklist")
    doc.add_paragraph(
        "Validates all transition activities are complete and service formally handed over. "
        "To be completed at end of Week 10.")

    categories = [
        ("Knowledge Transfer Closure", [
            "All planned KT sessions delivered and attendance recorded",
            "Final knowledge assessment scores above threshold (≥70%)",
            "KT gap remediation completed for all flagged areas",
            "All application-specific deep dives completed",
            "Reverse KT validation sessions signed off by incumbent",
            "KT completion certificate issued for each team member",
        ]),
        ("Documentation Handover", [
            "All SOPs delivered, reviewed, and accepted",
            "All Runbooks delivered, reviewed, and accepted",
            "Architecture diagrams current and handed over",
            "Support handbooks and FAQs delivered",
            "CMDB data validated and transferred",
            "Monitoring configuration documentation complete",
            "Knowledge base articles migrated and accessible",
        ]),
        ("Operational Readiness", [
            "New team operating independently for full hypercare period",
            "SLA adherence at or above target during hypercare",
            "All P1/P2 tickets resolved within SLA during hypercare",
            "Batch operations (EOD/BOD) running without incumbent support",
            "On-call rotation operating smoothly",
            "Customer satisfaction confirmed via feedback",
        ]),
        ("Administrative Closure", [
            "Incumbent access revocation initiated",
            "New team permanent access confirmed",
            "All RAID items closed or transferred to BAU",
            "Lessons learned document published",
            "Transition metrics report finalized",
            "Formal sign-off from customer",
            "Formal sign-off from program director",
        ]),
    ]

    for cat_name, items in categories:
        h2(doc, cat_name)
        rows = [[item, "☐", "", "", ""] for item in items]
        add_table(doc, ["Item", "Done", "Owner", "Evidence / Ref", "Date Completed"], rows,
                  [3.0, 0.5, 1.2, 1.5, 1.2])
        doc.add_paragraph()

    h2(doc, "Transition Summary Metrics")
    add_table(doc, ["Metric", "Value"], [
        ["Total KT Sessions Delivered", "[count]"],
        ["Average Assessment Score", "[%]"],
        ["SLA Adherence During Hypercare", "[%]"],
        ["Total Tickets Handled by New Team", "[count]"],
        ["P1 Incidents During Hypercare", "[count]"],
        ["Average MTTR During Hypercare", "[hours]"],
        ["Customer Satisfaction Score", "[1-5]"],
        ["Documentation Completion", "[%]"],
    ], [3.5, 3.5])

    doc.add_paragraph()
    h2(doc, "Formal Sign-Off")
    doc.add_paragraph(
        "By signing below, all parties confirm that the transition has been completed "
        "in accordance with the agreed plan, all exit criteria have been met, and the "
        "service is now fully operational under the new team.")
    add_table(doc, ["Role", "Name", "Signature", "Date"], [
        ["Transition Lead (New)", "", "", ""],
        ["Incumbent Lead", "", "", ""],
        ["Customer SPOC", "", "", ""],
        ["Program Director", "", "", ""],
        ["Account Manager", "", "", ""],
        ["Quality Assurance Lead", "", "", ""],
    ], [2.0, 2.0, 1.5, 1.5])

    doc.save(str(OUT / "Transition_Completion_Checklist.docx"))
    print("  ✓ Transition_Completion_Checklist.docx")


# ═══════════════════════════════════════════════════════════════
# 8. Exit Criteria Document
# ═══════════════════════════════════════════════════════════════
def gen_exit_criteria():
    doc = styled_doc("Exit Criteria Document")
    doc.add_paragraph(
        "Defines exit criteria for each phase. All criteria must be met (or have approved exception) "
        "before advancing. Reviewed in Phase Gate meetings.")

    phases_criteria = [
        ("Phase 1 — Transition Preparation Exit Criteria", [
            ("All new team members onboarded", "HR Records + Access Logs", "Transition Lead"),
            ("VPN, AD, email access provisioned for all", "Access Tracker", "IT Admin"),
            ("Application access (read) granted for all assigned apps", "Access Tracker", "App Admin"),
            ("ITSM tool access provisioned", "ServiceNow logs", "ITSM Admin"),
            ("Monitoring tool access provisioned", "Tool access logs", "DBA / Infra"),
            ("Documentation inventory completed", "Documentation Tracker", "Process Lead"),
            ("Baseline assessment conducted", "Assessment Scores", "KT Coordinator"),
            ("Governance meetings established", "Calendar invites + minutes", "Transition Lead"),
            ("RACI matrix signed off", "RACI document", "All Leads"),
            ("RAID log initialized and reviewed", "RAID Log", "Transition Lead"),
            ("Transition Plan signed off", "Signed document", "All Parties"),
        ]),
        ("Phase 2 — Knowledge Acquisition Exit Criteria", [
            ("All planned KT sessions delivered (100%)", "KT Tracker", "KT Coordinator"),
            ("Attendance ≥90% for all KT sessions", "Attendance records", "KT Coordinator"),
            ("Written assessment score ≥70% for all members", "Assessment Tracker", "KT Coordinator"),
            ("Practical assessment score ≥70%", "Assessment Tracker", "Incumbent SME"),
            ("Scenario-based assessment score ≥70%", "Assessment Tracker", "Incumbent SME"),
            ("Shadow support completed for all P1/P2 apps", "Shadow Tracker", "New Team Lead"),
            ("Reverse shadow completed satisfactorily", "Shadow Tracker", "Incumbent Lead"),
            ("All SOPs drafted and under review", "SOP Tracker", "Process Lead"),
            ("All Runbooks drafted and under review", "Runbook Tracker", "Process Lead"),
            ("Application access (write/admin) provisioned", "Access Tracker", "App Admin"),
            ("Environment readiness confirmed for all apps", "Env Tracker", "DBA / Infra"),
        ]),
        ("Phase 3 — Transition Closure & Hypercare Exit Criteria", [
            ("New team operating independently ≥5 business days", "Ticket logs", "Operations"),
            ("SLA adherence ≥99% during hypercare", "SLA Reports", "Quality Lead"),
            ("MTTR within target for all severity levels", "Incident Reports", "Quality Lead"),
            ("Zero unresolved P1 incidents at closure", "ITSM Reports", "Operations"),
            ("All SOPs finalized and approved", "SOP Tracker", "Process Lead"),
            ("All Runbooks finalized and approved", "Runbook Tracker", "Process Lead"),
            ("Customer satisfaction score ≥4/5", "Survey Results", "Account Manager"),
            ("All RAID items closed or transferred", "RAID Log", "Transition Lead"),
            ("Incumbent access revocation initiated", "Access Tracker", "IT Admin"),
            ("Transition Completion Report published", "Report document", "Transition Lead"),
            ("Formal sign-off from all parties", "Signed checklist", "Program Director"),
        ]),
    ]

    for phase_name, criteria in phases_criteria:
        h2(doc, phase_name)
        rows = [[c[0], c[1], c[2], "☐ Met  ☐ Not Met  ☐ Exception", ""] for c in criteria]
        add_table(doc, ["Criterion", "Evidence Required", "Owner", "Status", "Remarks"], rows,
                  [2.8, 1.5, 1.2, 1.3, 0.8])
        doc.add_paragraph()

    h2(doc, "Exception Process")
    doc.add_paragraph("If a criterion cannot be met by Gate Review date, the responsible owner must:")
    for i, item in enumerate([
        "Document the gap and root cause",
        "Propose a remediation plan with target date",
        "Obtain formal exception approval from Program Director and Customer SPOC",
        "Track the exception in the RAID log as a risk item",
    ], 1):
        doc.add_paragraph(item, style="List Number")

    h2(doc, "Gate Review Schedule")
    add_table(doc, ["Gate", "Target Date", "Chair", "Status"], [
        ["Phase 1 Gate", week_end(3).strftime("%d-%b-%Y"), "Transition Lead", ""],
        ["Phase 2 Gate", week_end(7).strftime("%d-%b-%Y"), "Transition Lead", ""],
        ["Phase 3 Gate (Final)", week_end(10).strftime("%d-%b-%Y"), "Program Director", ""],
    ], [1.8, 1.5, 1.8, 1.5])

    doc.add_paragraph()
    h2(doc, "Sign-Off")
    add_table(doc, ["Role", "Name", "Signature", "Date"], [
        ["Transition Lead", "", "", ""],
        ["Customer SPOC", "", "", ""],
        ["Program Director", "", "", ""],
    ], [2.0, 2.0, 1.5, 1.5])

    doc.save(str(OUT / "Exit_Criteria_Document.docx"))
    print("  ✓ Exit_Criteria_Document.docx")


def main():
    print("\n=== Generating Word Documents ===\n")
    gen_transition_plan()
    gen_sop_template()
    gen_runbook_template()
    gen_governance_deck()
    gen_go_live_checklist()
    gen_readiness_checklist()
    gen_completion_checklist()
    gen_exit_criteria()
    print(f"\n  All Word documents saved to {OUT}/\n")


if __name__ == "__main__":
    main()
