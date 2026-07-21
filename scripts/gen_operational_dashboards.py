#!/usr/bin/env python3
"""Generate Operational_Trackers.xlsx, SOP_Runbook_Tracker.xlsx, Transition_Dashboards.xlsx, Hypercare_Tracker.xlsx."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__)))
from pathlib import Path
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from config import *
from styles import *

PROJECT_DIR = Path(__file__).parent.parent
OUT = PROJECT_DIR / EXCEL_OUTPUT
OUT.mkdir(parents=True, exist_ok=True)

APP_MAP = {
    "CBS": ("Sarah Chen", "Rajesh Kumar"),
    "TFM": ("Michael O'Brien", "Priya Sharma"),
    "TMS": ("Fatima Al-Rashid", "Amit Patel"),
    "CMS": ("David Kim", "Deepa Nair"),
    "PGW": ("David Kim", "Vikram Singh"),
    "IBP": ("Emma Thompson", "Sunita Reddy"),
    "MBA": ("Carlos Rodriguez", "Arun Menon"),
    "CRM": ("Carlos Rodriguez", "Kavita Joshi"),
}


def gen_operational():
    wb = Workbook()

    # ── Documentation Tracker ──
    ws = wb.active
    ws.title = "Documentation Tracker"
    h = ["S.No.", "Document Name", "Document Type", "Application", "Author (Incumbent)",
         "Reviewer (New Team)", "Version", "Status", "Created Date", "Last Updated",
         "Storage Location", "Remarks"]
    w = [6, 38, 20, 22, 22, 22, 10, 14, 14, 14, 22, 20]
    s = setup_sheet(ws, "Documentation Tracker", h, w)

    doc_templates = [
        ("Architecture Document", "Architecture"),
        ("Technical Design Document", "Architecture"),
        ("Incident Management SOP", "SOP"),
        ("Change Management SOP", "SOP"),
        ("Deployment Runbook", "Runbook"),
        ("Batch Job Runbook", "Runbook"),
        ("Monitoring & Alerting Guide", "Runbook"),
        ("Known Error Database (KEDB)", "Process Map"),
        ("Escalation Matrix", "Process Map"),
        ("Environment Configuration Guide", "Architecture"),
    ]
    rows = []
    sno = 0
    for app in APPLICATIONS:
        new_m, inc_m = APP_MAP[app["id"]]
        for doc_name, doc_type in doc_templates:
            sno += 1
            rows.append([
                sno, f"{doc_name} - {app['name']}", doc_type, app["id"],
                inc_m, new_m, "1.0", "Not Started", "", "",
                "SharePoint/Transition Docs", "",
            ])
    end = write_data_rows(ws, s, rows, len(h))
    add_status_validation(ws, "H", s, end - 1, ["Not Started", "Draft", "In Review", "Approved", "Published"])

    # ── Access Management ──
    ws2 = wb.create_sheet("Access Management")
    h2 = ["S.No.", "New Team Member", "Role", "Access Type", "Application/Tool",
          "Environment", "Access Level", "Request Date", "Approved Date",
          "Provisioned Date", "Status", "Approved By", "Remarks"]
    w2 = [6, 22, 22, 22, 22, 12, 14, 14, 14, 14, 14, 18, 20]
    s2 = setup_sheet(ws2, "Access Management Tracker", h2, w2)

    rows2 = []
    sno2 = 0
    for member in NEW_TEAM:
        base_access = ["VPN Access", "Active Directory", "Email / Distribution Lists",
                        "ITSM Tool (ServiceNow)", "Knowledge Base / Wiki"]
        for acc in base_access:
            sno2 += 1
            rows2.append([
                sno2, member["name"], member["role"], acc, "Cross-Application",
                "ALL", "Standard", "", "", "", "Not Started", "IT Admin", "",
            ])
        if member["apps"] != ["ALL"]:
            for app_id in member["apps"]:
                app = next(a for a in APPLICATIONS if a["id"] == app_id)
                for env in ENVIRONMENTS:
                    level = "Read" if env == "PROD" else "Write"
                    sno2 += 1
                    rows2.append([
                        sno2, member["name"], member["role"],
                        f"Application Access - {level}", app["name"],
                        env, level, "", "", "", "Not Started", "App Owner", "",
                    ])
    end2 = write_data_rows(ws2, s2, rows2, len(h2))
    add_status_validation(ws2, "K", s2, end2 - 1, ["Not Started", "Requested", "Approved", "Provisioned", "Revoked", "Pending"])

    # ── Environment Readiness ──
    ws3 = wb.create_sheet("Environment Readiness")
    h3 = ["S.No.", "Application", "Environment", "URL / Connection", "Access Validated",
          "Monitoring Configured", "Alerts Set Up", "Runbook Available",
          "Contact Person", "Status", "Remarks"]
    w3 = [6, 28, 12, 30, 14, 16, 14, 14, 22, 14, 20]
    s3 = setup_sheet(ws3, "Environment Readiness Tracker", h3, w3)

    rows3 = []
    sno3 = 0
    for app in APPLICATIONS:
        new_m, inc_m = APP_MAP[app["id"]]
        for env in ENVIRONMENTS:
            sno3 += 1
            rows3.append([
                sno3, app["name"], env,
                f"https://{app['id'].lower()}-{env.lower()}.globalbank.com",
                "No", "No", "No", "No", inc_m, "Not Started", "",
            ])
    end3 = write_data_rows(ws3, s3, rows3, len(h3))
    add_status_validation(ws3, "J", s3, end3 - 1)
    for col in ["E", "F", "G", "H"]:
        add_status_validation(ws3, col, s3, end3 - 1, ["Yes", "No", "Partial", "N/A"])

    # ── Resource Onboarding ──
    ws4 = wb.create_sheet("Resource Onboarding")
    h4 = ["S.No.", "New Team Member", "Role", "Joining Date", "Laptop/VDI",
          "Email Created", "AD Account", "VPN Access", "ITSM Access",
          "KB Access", "Buddy (Incumbent)", "Onboarding Complete", "Status", "Remarks"]
    w4 = [6, 22, 24, 14, 12, 12, 12, 12, 12, 12, 22, 16, 14, 20]
    s4 = setup_sheet(ws4, "Resource Onboarding Tracker", h4, w4)

    rows4 = []
    buddy_map = {
        "James Wilson": "Rajesh Kumar", "Sarah Chen": "Rajesh Kumar",
        "Michael O'Brien": "Priya Sharma", "Fatima Al-Rashid": "Amit Patel",
        "David Kim": "Deepa Nair", "Emma Thompson": "Sunita Reddy",
        "Carlos Rodriguez": "Arun Menon", "Pradeep Rao": "Sanjay Gupta",
        "Lisa Wang": "Meera Iyer", "Ahmed Hassan": "Rohit Verma",
    }
    for i, member in enumerate(NEW_TEAM, 1):
        rows4.append([
            i, member["name"], member["role"],
            week_start(1).strftime("%d-%b-%Y"),
            "No", "No", "No", "No", "No", "No",
            buddy_map.get(member["name"], ""), "No", "Not Started", "",
        ])
    end4 = write_data_rows(ws4, s4, rows4, len(h4))
    add_status_validation(ws4, "M", s4, end4 - 1)
    for col in ["E", "F", "G", "H", "I", "J", "L"]:
        add_status_validation(ws4, col, s4, end4 - 1, ["Yes", "No", "In Progress"])

    # ── SME Allocation ──
    ws5 = wb.create_sheet("SME Allocation")
    h5 = ["S.No.", "Application", "Primary SME (Incumbent)", "Backup SME (Incumbent)",
          "Primary Analyst (New)", "Backup Analyst (New)", "KT Status",
          "Shadow Status", "Reverse Shadow Status", "Handover Status", "Remarks"]
    w5 = [6, 28, 24, 24, 24, 24, 14, 14, 16, 14, 20]
    s5 = setup_sheet(ws5, "SME Allocation Matrix", h5, w5)

    backup_inc = {
        "CBS": "Sanjay Gupta", "TFM": "Meera Iyer", "TMS": "Sanjay Gupta",
        "CMS": "Meera Iyer", "PGW": "Sanjay Gupta", "IBP": "Rohit Verma",
        "MBA": "Rohit Verma", "CRM": "Anita Das",
    }
    backup_new = {
        "CBS": "Ahmed Hassan", "TFM": "Lisa Wang", "TMS": "Lisa Wang",
        "CMS": "Lisa Wang", "PGW": "Ahmed Hassan", "IBP": "Ahmed Hassan",
        "MBA": "David Kim", "CRM": "Emma Thompson",
    }
    rows5 = []
    for i, app in enumerate(APPLICATIONS, 1):
        new_m, inc_m = APP_MAP[app["id"]]
        rows5.append([
            i, app["name"], inc_m, backup_inc.get(app["id"], "TBD"),
            new_m, backup_new.get(app["id"], "TBD"),
            "Not Started", "Not Started", "Not Started", "Not Started", "",
        ])
    end5 = write_data_rows(ws5, s5, rows5, len(h5))
    for col in ["G", "H", "I", "J"]:
        add_status_validation(ws5, col, s5, end5 - 1)
        add_status_conditional(ws5, col, s5, end5 - 1)

    wb.save(str(OUT / "Operational_Trackers.xlsx"))
    print(f"  Generated: Operational_Trackers.xlsx")


def gen_sop_runbook():
    wb = Workbook()

    # ── SOP Completion ──
    ws = wb.active
    ws.title = "SOP Completion"
    h = ["S.No.", "SOP Title", "Application", "Category", "Author", "Reviewer",
         "Approver", "Version", "Status", "Target Date", "Completion Date",
         "Storage Location", "Remarks"]
    w = [6, 38, 22, 20, 22, 22, 22, 10, 14, 14, 14, 22, 20]
    s = setup_sheet(ws, "SOP Completion Tracker", h, w)

    sop_categories = [
        ("Incident Management SOP", "Incident Mgmt"),
        ("Change Management SOP", "Change Mgmt"),
        ("Problem Management SOP", "Problem Mgmt"),
        ("Escalation Procedures SOP", "Escalation"),
        ("Batch Job Operations SOP", "Batch Jobs"),
    ]
    rows = []
    sno = 0
    for app in APPLICATIONS:
        new_m, inc_m = APP_MAP[app["id"]]
        for sop_title, cat in sop_categories:
            sno += 1
            rows.append([
                sno, f"{sop_title} - {app['name']}", app["id"], cat,
                inc_m, new_m, "James Wilson", "0.1", "Not Started",
                week_end(7).strftime("%d-%b-%Y"), "", "SharePoint", "",
            ])
    end = write_data_rows(ws, s, rows, len(h))
    add_status_validation(ws, "I", s, end - 1, ["Not Started", "Draft", "In Review", "Approved", "Published"])

    # ── Runbook Completion ──
    ws2 = wb.create_sheet("Runbook Completion")
    h2 = ["S.No.", "Runbook Title", "Application", "Type", "Author", "Reviewer",
          "Tested By", "Version", "Status", "Target Date", "Completion Date",
          "Storage Location", "Remarks"]
    w2 = [6, 38, 22, 16, 22, 22, 22, 10, 14, 14, 14, 22, 20]
    s2 = setup_sheet(ws2, "Runbook Completion Tracker", h2, w2)

    runbook_templates = [
        ("Deployment Runbook", "Technical"),
        ("Application Restart Procedure", "Operational"),
        ("Database Maintenance Runbook", "Technical"),
        ("Batch Job Monitoring Runbook", "Operational"),
        ("Failover / DR Procedure", "Emergency"),
        ("Performance Troubleshooting", "Technical"),
    ]
    rows2 = []
    sno2 = 0
    for app in APPLICATIONS:
        new_m, inc_m = APP_MAP[app["id"]]
        for rb_title, rb_type in runbook_templates:
            sno2 += 1
            rows2.append([
                sno2, f"{rb_title} - {app['name']}", app["id"], rb_type,
                inc_m, new_m, new_m, "0.1", "Not Started",
                week_end(7).strftime("%d-%b-%Y"), "", "SharePoint", "",
            ])
    end2 = write_data_rows(ws2, s2, rows2, len(h2))
    add_status_validation(ws2, "I", s2, end2 - 1, ["Not Started", "Draft", "In Review", "Tested", "Approved", "Published"])

    # ── Process Documentation ──
    ws3 = wb.create_sheet("Process Documentation")
    h3 = ["S.No.", "Process Name", "Category", "Application", "Document Type",
          "Owner", "Status", "Target Date", "Completion Date", "Remarks"]
    w3 = [6, 35, 20, 16, 16, 22, 14, 14, 14, 20]
    s3 = setup_sheet(ws3, "Process Documentation Status", h3, w3)

    processes = [
        ("Incident Management Process", "ITIL Process", "ALL", "Process Map"),
        ("Problem Management Process", "ITIL Process", "ALL", "Process Map"),
        ("Change Management Process", "ITIL Process", "ALL", "Process Map"),
        ("Release Management Process", "ITIL Process", "ALL", "Process Map"),
        ("Service Request Fulfillment", "ITIL Process", "ALL", "Process Map"),
        ("Escalation Management", "Cross-functional", "ALL", "Procedure Doc"),
        ("On-Call Rotation & Handover", "Cross-functional", "ALL", "Schedule + SOP"),
        ("Shift Handover Process", "Cross-functional", "ALL", "Checklist"),
        ("Disaster Recovery Process", "Cross-functional", "ALL", "DR Plan"),
        ("Capacity Management", "ITIL Process", "ALL", "Guidelines"),
        ("SLA Monitoring & Reporting", "Cross-functional", "ALL", "Dashboard Config"),
        ("Vendor Management (3rd Party)", "Cross-functional", "ALL", "Contact List + SLA"),
        ("Knowledge Management", "ITIL Process", "ALL", "KEDB Template"),
        ("Security Incident Response", "Cross-functional", "ALL", "Procedure Doc"),
        ("Business Continuity Plan", "Cross-functional", "ALL", "BCP Document"),
        ("Batch Operations Manual", "App-Specific", "CBS, PGW, TMS", "Operations Manual"),
        ("API Gateway Operations", "App-Specific", "PGW, IBP, MBA", "Operations Manual"),
        ("Database Maintenance Schedule", "App-Specific", "CBS, TMS, CRM", "Schedule + Runbook"),
        ("Certificate Renewal Tracker", "Cross-functional", "IBP, MBA, PGW", "Tracker"),
        ("Monthly Reporting Pack", "Cross-functional", "ALL", "Report Template"),
    ]
    rows3 = []
    for i, (name, cat, app_scope, doc_type) in enumerate(processes, 1):
        rows3.append([
            i, name, cat, app_scope, doc_type,
            "James Wilson", "Not Started",
            week_end(7).strftime("%d-%b-%Y"), "", "",
        ])
    end3 = write_data_rows(ws3, s3, rows3, len(h3))
    add_status_validation(ws3, "G", s3, end3 - 1, ["Not Started", "Draft", "In Review", "Approved", "Published"])

    wb.save(str(OUT / "SOP_Runbook_Tracker.xlsx"))
    print(f"  Generated: SOP_Runbook_Tracker.xlsx")


def gen_dashboards():
    wb = Workbook()

    # ── Health Dashboard ──
    ws = wb.active
    ws.title = "Health Dashboard"
    ws.sheet_properties.tabColor = "1F3864"

    # Title
    ws.merge_cells("A1:H1")
    ws.cell(row=1, column=1, value=f"{PROJECT_NAME} — Transition Health Dashboard").font = TITLE_FONT
    ws.row_dimensions[1].height = 40

    row = 3
    # Overall Health
    row = add_section_header(ws, row, 1, 8, "Overall Transition Health")
    for label, val in [("Overall RAG Status", "Green"), ("Current Phase", "Phase 1 - Transition Preparation"),
                        ("Current Week", "Week 1"), ("Days Remaining", "50")]:
        ws.cell(row=row, column=1, value=label).font = SUBHEADER_FONT
        ws.cell(row=row, column=3, value=val).font = BODY_FONT
        row += 1

    row += 1
    row = add_section_header(ws, row, 1, 8, "Phase Progress")
    phase_headers = ["Phase", "Planned %", "Actual %", "RAG"]
    for c, hdr in enumerate(phase_headers, 1):
        cell = ws.cell(row=row, column=c, value=hdr)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
    row += 1
    for p in PHASES:
        ws.cell(row=row, column=1, value=p["short"]).font = BODY_FONT
        ws.cell(row=row, column=2, value="0%").font = BODY_FONT
        ws.cell(row=row, column=3, value="0%").font = BODY_FONT
        ws.cell(row=row, column=4, value="Green").font = BODY_FONT
        for c in range(1, 5):
            ws.cell(row=row, column=c).border = THIN_BORDER
        row += 1

    row += 1
    row = add_section_header(ws, row, 1, 8, "Application KT Progress")
    kt_headers = ["Application", "KT %", "Shadow %", "Assessment %", "Overall Readiness"]
    for c, hdr in enumerate(kt_headers, 1):
        cell = ws.cell(row=row, column=c, value=hdr)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.border = THIN_BORDER
    row += 1
    for app in APPLICATIONS:
        ws.cell(row=row, column=1, value=app["name"]).font = BODY_FONT
        for c in range(2, 5):
            ws.cell(row=row, column=c, value="0%").font = BODY_FONT
        ws.cell(row=row, column=5, value="Green").font = BODY_FONT
        for c in range(1, 6):
            ws.cell(row=row, column=c).border = THIN_BORDER
        row += 1

    row += 1
    row = add_section_header(ws, row, 1, 8, "Resource Readiness")
    for label, val in [("Access Provisioned %", "0%"), ("Training Complete %", "0%"),
                        ("Onboarding Complete %", "0%")]:
        ws.cell(row=row, column=1, value=label).font = BODY_FONT
        ws.cell(row=row, column=3, value=val).font = BODY_FONT
        row += 1

    row += 1
    row = add_section_header(ws, row, 1, 8, "Risk & Issue Summary")
    for label, val in [("Open Risks - Critical", "2"), ("Open Risks - High", "5"),
                        ("Open Risks - Medium", "8"), ("Open Issues", "1"),
                        ("Overdue Actions", "0")]:
        ws.cell(row=row, column=1, value=label).font = BODY_FONT
        ws.cell(row=row, column=3, value=val).font = BODY_FONT
        row += 1

    for c in [1, 2, 3, 4, 5, 6, 7, 8]:
        ws.column_dimensions[get_column_letter(c)].width = 22

    # ── KT Completion Dashboard ──
    ws2 = wb.create_sheet("KT Completion")
    h2 = ["Application", "Total KT Sessions", "Completed", "% KT",
          "Shadow Sessions", "Shadow Completed", "% Shadow",
          "Assessment Avg Score", "Pass Rate %", "Overall Readiness RAG"]
    w2 = [28, 16, 12, 10, 14, 16, 10, 16, 12, 18]
    s2 = setup_sheet(ws2, "KT Completion Dashboard", h2, w2)

    rows2 = []
    for app in APPLICATIONS:
        kt_topics = {"CBS": 10, "TFM": 8, "TMS": 8, "CMS": 7, "PGW": 7, "IBP": 7, "MBA": 7, "CRM": 6}
        total = kt_topics.get(app["id"], 6)
        rows2.append([app["name"], total, 0, "0%", 1, 0, "0%", "", "", "Green"])

    # Summary row
    total_all = sum(r[1] for r in rows2)
    rows2.append(["TOTAL", total_all, 0, "0%", 8, 0, "0%", "", "", ""])

    end2 = write_data_rows(ws2, s2, rows2, len(h2))
    # Bold the summary row
    for c in range(1, len(h2) + 1):
        ws2.cell(row=end2 - 1, column=c).font = Font(name="Calibri", size=10, bold=True)
    add_conditional_rag(ws2, "J", s2, end2 - 2)

    # ── Readiness Checklist ──
    ws3 = wb.create_sheet("Readiness Checklist")
    h3 = ["S.No.", "Category", "Checklist Item", "Owner", "Status", "Evidence", "Remarks", "Sign-off"]
    w3 = [6, 18, 45, 22, 14, 25, 20, 14]
    s3 = setup_sheet(ws3, "Pre-Go-Live Readiness Checklist", h3, w3)

    checklist = [
        ("People", [
            "All new team members onboarded and active",
            "KT sessions 100% complete for all applications",
            "Knowledge assessments passed (≥70%) by all members",
            "Shadow support completed for all applications",
            "Reverse shadow completed with ≥80% independent success",
            "On-call rotation defined and communicated",
            "Escalation contacts documented and distributed",
            "Customer communication training completed",
        ]),
        ("Process", [
            "All SOPs drafted, reviewed, and approved",
            "All runbooks drafted, reviewed, and tested",
            "Incident management process documented and rehearsed",
            "Change management process documented",
            "Escalation matrix finalized and signed off",
            "Shift handover process defined",
            "SLA targets documented and understood",
            "On-call rotation schedule published",
        ]),
        ("Technology", [
            "All application access provisioned (DEV through PROD)",
            "VPN and network connectivity verified for all members",
            "ITSM tool (ServiceNow) access and training complete",
            "Monitoring tools access and alert routing configured",
            "Database access provisioned as per role",
            "CI/CD pipeline access granted where needed",
            "Email distribution lists updated with new team",
            "Shared drive / SharePoint access confirmed",
        ]),
        ("Governance", [
            "RACI matrix signed off by all stakeholders",
            "Governance meeting cadence established and invites sent",
            "Weekly status report template approved",
            "Escalation path confirmed with customer SPOC",
            "SLA baseline documented from incumbent performance",
            "Communication plan activated",
        ]),
    ]

    rows3 = []
    sno = 0
    for cat, items in checklist:
        for item in items:
            sno += 1
            rows3.append([sno, cat, item, "", "Not Ready", "", "", ""])
    end3 = write_data_rows(ws3, s3, rows3, len(h3))
    add_status_validation(ws3, "E", s3, end3 - 1, ["Ready", "Not Ready", "In Progress", "N/A"])

    # ── Go-Live Checklist ──
    ws4 = wb.create_sheet("Go-Live Checklist")
    h4 = ["S.No.", "Time Slot", "Activity", "Owner", "Status", "Pre-requisite", "Remarks"]
    w4 = [6, 16, 45, 22, 14, 30, 20]
    s4 = setup_sheet(ws4, "Go-Live Day Checklist", h4, w4)

    golive = [
        ("06:00-06:30", "Pre-go-live environment health check", "Pradeep Rao", "All environments up and healthy"),
        ("06:30-07:00", "Verify monitoring dashboards and alert routing", "Pradeep Rao", "Monitoring tools access confirmed"),
        ("07:00-07:30", "Confirm new team war room / bridge line setup", "James Wilson", "Bridge line provisioned"),
        ("07:30-08:00", "Final access verification for all new team members", "Pradeep Rao", "Access management tracker green"),
        ("08:00-08:30", "Go/No-Go decision call with stakeholders", "James Wilson", "Readiness checklist complete"),
        ("08:30-09:00", "Formal handover announcement to customer", "James Wilson", "Go decision confirmed"),
        ("09:00-09:30", "ServiceNow queue routing switched to new team", "Pradeep Rao", "ServiceNow admin access"),
        ("09:30-10:00", "First ticket triage by new team (monitored)", "Ahmed Hassan", "Queue routing active"),
        ("10:00-10:30", "Verify email distribution list routing", "Pradeep Rao", "DL ownership transferred"),
        ("10:30-11:00", "First batch job monitoring cycle by new team", "Pradeep Rao", "Batch schedule documented"),
        ("11:00-12:00", "Monitor ticket handling — first 2 hours", "James Wilson", "Tickets in queue"),
        ("12:00-13:00", "Lunch break with incumbent on standby", "James Wilson", "N/A"),
        ("13:00-14:00", "Afternoon ticket review with incumbent", "James Wilson", "Morning tickets resolved"),
        ("14:00-14:30", "Customer check-in call (Day 1 status)", "James Wilson", "Go-live executed"),
        ("14:30-15:00", "Review Day 1 metrics (tickets, SLA, escalations)", "James Wilson", "ITSM reports"),
        ("15:00-15:30", "Identify any immediate gaps or issues", "James Wilson", "Day 1 review complete"),
        ("15:30-16:00", "Plan for Day 2 — assign overnight monitoring", "James Wilson", "On-call roster"),
        ("16:00-16:30", "End-of-Day 1 summary email to stakeholders", "James Wilson", "All data collected"),
        ("16:30-17:00", "Incumbent team debrief and standby confirmation", "Rajesh Kumar", "Incumbent available"),
        ("17:00+", "Overnight monitoring handover to US time zone team", "Sarah Chen", "On-call roster"),
    ]
    rows4 = [[i+1, t, a, o, "Not Started", p, ""] for i, (t, a, o, p) in enumerate(golive)]
    end4 = write_data_rows(ws4, s4, rows4, len(h4))
    add_status_validation(ws4, "E", s4, end4 - 1, ["Not Started", "In Progress", "Completed", "Skipped"])

    # ── Transition Completion Checklist ──
    ws5 = wb.create_sheet("Completion Checklist")
    h5 = ["S.No.", "Category", "Checklist Item", "Owner", "Status", "Evidence", "Sign-off Date", "Remarks"]
    w5 = [6, 18, 45, 22, 14, 25, 14, 20]
    s5 = setup_sheet(ws5, "Transition Completion Checklist", h5, w5)

    completion = [
        ("Knowledge Transfer", [
            "All KT sessions completed and recordings stored",
            "Knowledge assessments passed by all team members",
            "Reverse shadow validation signed off",
            "No outstanding KT gaps (gap register clean)",
            "KEDB updated with all known issues",
        ]),
        ("Documentation", [
            "All SOPs approved and published",
            "All runbooks approved and tested",
            "Architecture documents reviewed and accepted",
            "Process documentation complete",
            "Contact lists and escalation matrix updated",
        ]),
        ("Access Management", [
            "All new team access provisioned and verified",
            "Incumbent application access revoked",
            "Incumbent VPN and network access revoked",
            "Distribution lists transferred to new team",
            "Shared drive permissions updated",
        ]),
        ("Operations", [
            "ServiceNow queues routing to new team confirmed",
            "Monitoring and alerting owned by new team",
            "On-call rotation active with new team",
            "Batch job monitoring transitioned",
            "CI/CD pipeline access confirmed",
        ]),
        ("Governance", [
            "Transition closure report submitted",
            "Lessons learned session conducted and documented",
            "Final stakeholder sign-off obtained",
            "SLA baseline documented for ongoing measurement",
            "Customer satisfaction survey completed",
            "Contract / commercial close-out initiated",
        ]),
    ]

    rows5 = []
    sno = 0
    for cat, items in completion:
        for item in items:
            sno += 1
            rows5.append([sno, cat, item, "", "Not Started", "", "", ""])
    end5 = write_data_rows(ws5, s5, rows5, len(h5))
    add_status_validation(ws5, "E", s5, end5 - 1, ["Not Started", "In Progress", "Completed", "N/A"])

    wb.save(str(OUT / "Transition_Dashboards.xlsx"))
    print(f"  Generated: Transition_Dashboards.xlsx")


def gen_hypercare():
    wb = Workbook()

    # ── Hypercare Activities ──
    ws = wb.active
    ws.title = "Hypercare Activities"
    h = ["S.No.", "Activity", "Owner (New Team)", "Incumbent Support Available",
         "Frequency", "Week", "Start Date", "End Date", "Status", "Remarks"]
    w = [6, 40, 22, 22, 14, 8, 14, 14, 14, 20]
    s = setup_sheet(ws, "Hypercare Activities Tracker", h, w)

    activities = [
        ("Daily ticket review and triage", "Ahmed Hassan", "Yes", "Daily", 8, 10),
        ("Incident escalation support from incumbent", "James Wilson", "Yes", "As needed", 8, 9),
        ("Batch job monitoring and validation", "Pradeep Rao", "Yes", "Daily", 8, 10),
        ("Weekly SLA metrics review", "James Wilson", "Yes", "Weekly", 8, 10),
        ("Knowledge gap remediation sessions", "James Wilson", "Yes (on-call)", "As needed", 8, 9),
        ("Customer check-in calls", "James Wilson", "No", "Daily→Weekly", 8, 10),
        ("Process refinement based on live experience", "James Wilson", "No", "Weekly", 8, 10),
        ("Runbook validation with live scenarios", "All Analysts", "Yes", "Daily", 8, 9),
        ("On-call rotation effectiveness review", "James Wilson", "No", "Weekly", 8, 10),
        ("SOP updates based on real incidents", "All Analysts", "No", "As needed", 8, 10),
        ("Performance baseline comparison", "James Wilson", "No", "Weekly", 9, 10),
        ("Final incumbent handoff (knowledge wrap-up)", "James Wilson", "Yes", "Once", 9, 9),
        ("Customer satisfaction pulse survey", "James Wilson", "No", "Once", 10, 10),
        ("Transition closure activities", "James Wilson", "No", "Once", 10, 10),
    ]

    rows = []
    for i, (act, owner, inc_avail, freq, ws_num, we_num) in enumerate(activities, 1):
        rows.append([
            i, act, owner, inc_avail, freq, f"W{ws_num}-W{we_num}",
            week_start(ws_num).strftime("%d-%b-%Y"), week_end(we_num).strftime("%d-%b-%Y"),
            "Not Started", "",
        ])
    end = write_data_rows(ws, s, rows, len(h))
    add_status_validation(ws, "I", s, end - 1)
    add_status_conditional(ws, "I", s, end - 1)

    # ── Hypercare Metrics ──
    ws2 = wb.create_sheet("Hypercare Metrics")
    h2 = ["Metric", "Target", "Week 8 Actual", "Week 9 Actual", "Week 10 Actual", "Trend", "RAG"]
    w2 = [35, 16, 16, 16, 16, 12, 8]
    s2 = setup_sheet(ws2, "Hypercare Performance Metrics", h2, w2)

    metrics = [
        ("SLA Achievement %", "≥ 95%"),
        ("First Call Resolution %", "≥ 85%"),
        ("Average Resolution Time (hours)", "≤ Baseline + 20%"),
        ("Tickets Resolved Independently", "≥ 80%"),
        ("Escalation Rate to Incumbent", "≤ 20% → ≤ 10% → ≤ 5%"),
        ("Customer Satisfaction Score (1-5)", "≥ 4.0"),
        ("Reopened Tickets %", "≤ 5%"),
        ("Backlog Count", "≤ Baseline"),
        ("P1/P2 Incidents Resolved Without Incumbent", "100% by Week 10"),
        ("Mean Time to Acknowledge (MTTA)", "≤ 15 minutes"),
        ("Mean Time to Resolve (MTTR) - P1", "≤ 4 hours"),
        ("Mean Time to Resolve (MTTR) - P2", "≤ 8 hours"),
        ("Knowledge Articles Created", "≥ 5 per week"),
        ("Process Deviation Count", "0"),
    ]

    rows2 = [[m, t, "", "", "", "", "Green"] for m, t in metrics]
    end2 = write_data_rows(ws2, s2, rows2, len(h2))
    add_conditional_rag(ws2, "G", s2, end2 - 1)
    add_rag_validation(ws2, "G", s2, end2 - 1)
    add_status_validation(ws2, "F", s2, end2 - 1, ["Improving", "Stable", "Declining"])

    # ── Exit Criteria ──
    ws3 = wb.create_sheet("Exit Criteria")
    h3 = ["S.No.", "Phase", "Exit Criterion", "Measurement Method", "Target",
          "Actual", "Met (Y/N)", "Evidence", "Approver", "Remarks"]
    w3 = [6, 28, 40, 28, 20, 14, 10, 25, 22, 20]
    s3 = setup_sheet(ws3, "Phase Exit Criteria", h3, w3)

    exit_criteria = [
        ("Phase 1 - Preparation", [
            ("All new team members onboarded", "Onboarding tracker", "100%"),
            ("VPN and network access provisioned", "Access tracker", "100%"),
            ("Application access (DEV/SIT) provisioned", "Access tracker", "100%"),
            ("KT Plan signed off by customer", "Signed document", "Approved"),
            ("Documentation inventory completed", "Doc tracker", "100%"),
            ("Governance structure established", "Meeting invites", "All scheduled"),
            ("Baseline knowledge assessment completed", "Assessment tracker", "100% attempted"),
            ("Communication plan distributed", "Email confirmation", "Distributed"),
            ("RAID log initialized and reviewed", "RAID Log", "Populated"),
            ("Phase 1 gate review passed", "Gate review minutes", "Approved"),
        ]),
        ("Phase 2 - Knowledge Acquisition", [
            ("KT sessions 100% complete", "KT Tracker", "100%"),
            ("All SOPs drafted and in review", "SOP Tracker", "≥ 80% approved"),
            ("All runbooks drafted and in review", "Runbook Tracker", "≥ 80% approved"),
            ("Shadow support completed for all apps", "Shadow Tracker", "100%"),
            ("Mid-transition assessment passed", "Assessment Tracker", "≥ 70% all members"),
            ("KT recordings stored and indexed", "SharePoint", "100%"),
            ("Application access (UAT/PROD) provisioned", "Access Tracker", "100%"),
            ("Monitoring tool training completed", "Training Tracker", "100%"),
            ("ITSM tool proficiency demonstrated", "Practical test", "≥ 70%"),
            ("All KT gaps identified and remediated", "Gap register", "0 open gaps"),
            ("Incumbent sign-off on KT adequacy", "Sign-off form", "Signed"),
            ("Phase 2 gate review passed", "Gate review minutes", "Approved"),
        ]),
        ("Phase 3 - Closure & Hypercare", [
            ("Reverse shadow completed successfully", "Reverse Shadow Tracker", "≥ 80% independent"),
            ("Final knowledge assessment passed", "Assessment Tracker", "≥ 70% all members"),
            ("Go-Live readiness approved", "Readiness Checklist", "100% Ready"),
            ("Hypercare SLA targets met for 2 weeks", "Hypercare Metrics", "≥ 95% SLA"),
            ("Zero P1/P2 needing incumbent in final week", "ITSM Reports", "0 escalations"),
            ("All documentation signed off", "Doc Tracker", "100% Approved"),
            ("Incumbent access revoked", "Access Tracker", "100% Revoked"),
            ("Lessons learned captured", "LL Document", "Published"),
            ("Transition closure report submitted", "Closure Report", "Submitted"),
            ("Final stakeholder sign-off obtained", "Sign-off Document", "All signed"),
        ]),
    ]

    rows3 = []
    sno = 0
    for phase, criteria in exit_criteria:
        for criterion, method, target in criteria:
            sno += 1
            rows3.append([sno, phase, criterion, method, target, "", "", "", "James Wilson", ""])
    end3 = write_data_rows(ws3, s3, rows3, len(h3))
    add_status_validation(ws3, "G", s3, end3 - 1, ["Yes", "No", "Partial"])

    wb.save(str(OUT / "Hypercare_Tracker.xlsx"))
    print(f"  Generated: Hypercare_Tracker.xlsx")


def main():
    gen_operational()
    gen_sop_runbook()
    gen_dashboards()
    gen_hypercare()

if __name__ == "__main__":
    main()
