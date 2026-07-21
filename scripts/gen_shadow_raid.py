#!/usr/bin/env python3
"""Generate Shadow_Support_Tracker.xlsx, RAID_Log.xlsx, Governance_Tracker.xlsx, Action_Tracker.xlsx."""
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

# ═══════════════════════════════════════════════════════════════
# 1. Shadow Support Tracker
# ═══════════════════════════════════════════════════════════════
def gen_shadow_tracker():
    wb = Workbook()

    # ── Shadow Support Plan ──
    ws = wb.active
    ws.title = "Shadow Support Plan"
    headers = ["S.No.", "Application", "New Team Member", "Incumbent SME",
               "Shadow Start", "Shadow End", "Week#", "Ticket Types Covered",
               "Total Tickets Observed", "Tickets Co-handled", "Confidence (1-5)",
               "Status", "Sign-off (Incumbent)", "Sign-off (New Team)", "Remarks"]
    widths = [6, 28, 22, 22, 14, 14, 8, 24, 16, 16, 14, 14, 16, 16, 20]
    start = setup_sheet(ws, "Shadow Support Plan — Incumbent-Led Observation", headers, widths)

    rows = []
    for i, (aid, (new_m, inc_m)) in enumerate(APP_MAP.items(), 1):
        aname = next(a["name"] for a in APPLICATIONS if a["id"] == aid)
        rows.append([i, aname, new_m, inc_m,
                      week_start(5).strftime("%d-%b-%Y"), week_end(7).strftime("%d-%b-%Y"),
                      "W5-W7", "Incident, SR, Change", "", "", "",
                      "Not Started", "", "", ""])
    end = write_data_rows(ws, start, rows, len(headers))
    add_status_validation(ws, "L", start, end - 1)
    add_status_conditional(ws, "L", start, end - 1)

    # ── Reverse Shadow Plan ──
    ws2 = wb.create_sheet("Reverse Shadow Plan")
    headers2 = ["S.No.", "Application", "New Team Member", "Incumbent Observer",
                "Rev Shadow Start", "Rev Shadow End", "Week#",
                "Tickets Handled Independently", "Tickets Needing Assistance",
                "Success Rate %", "Incumbent Feedback", "Status",
                "Ready for Independent (Y/N)", "Remarks"]
    widths2 = [6, 28, 22, 22, 14, 14, 8, 22, 22, 14, 25, 14, 20, 20]
    start2 = setup_sheet(ws2, "Reverse Shadow Plan — New Team-Led Handling", headers2, widths2)

    rows2 = []
    for i, (aid, (new_m, inc_m)) in enumerate(APP_MAP.items(), 1):
        aname = next(a["name"] for a in APPLICATIONS if a["id"] == aid)
        rows2.append([i, aname, new_m, inc_m,
                       week_start(8).strftime("%d-%b-%Y"), week_end(9).strftime("%d-%b-%Y"),
                       "W8-W9", "", "", "", "", "Not Started", "", ""])
    end2 = write_data_rows(ws2, start2, rows2, len(headers2))
    add_status_validation(ws2, "L", start2, end2 - 1)

    # ── Reverse KT Validation ──
    ws3 = wb.create_sheet("Reverse KT Validation")
    headers3 = ["S.No.", "Application", "Module/Topic", "New Team Member", "Validator (Incumbent)",
                "Validation Date", "Method", "Score (1-5)", "Pass/Fail",
                "Gap Identified", "Remediation Action", "Remediation Date", "Status", "Remarks"]
    widths3 = [6, 22, 28, 22, 22, 14, 16, 12, 10, 25, 25, 14, 14, 20]
    start3 = setup_sheet(ws3, "Reverse KT Validation — Knowledge Verification", headers3, widths3)

    topics = {
        "CBS": ["Account Opening", "Transaction Processing", "Reconciliation", "EOD/BOD", "Batch Jobs"],
        "TFM": ["LC Processing", "BG Issuance", "Trade Settlements", "Compliance Checks"],
        "TMS": ["Deal Entry", "Position Management", "Risk Calculations", "Settlements"],
        "CMS": ["Card Issuance", "Transaction Auth", "Dispute Mgmt", "Rewards Processing"],
        "PGW": ["Payment Routing", "Settlement Processing", "Reconciliation", "Fraud Checks"],
        "IBP": ["User Auth", "Fund Transfer", "Bill Pay", "Session Management"],
        "MBA": ["Mobile Auth", "Push Notifications", "QR Payments", "App Monitoring"],
        "CRM": ["Customer 360", "Case Management", "Campaign Tracking", "Reporting"],
    }
    rows3 = []
    sno = 0
    for aid, topic_list in topics.items():
        new_m, inc_m = APP_MAP[aid]
        for t in topic_list:
            sno += 1
            rows3.append([sno, aid, t, new_m, inc_m, "", "Demo/Walkthrough", "", "", "", "", "", "Not Started", ""])
    end3 = write_data_rows(ws3, start3, rows3, len(headers3))
    add_status_validation(ws3, "M", start3, end3 - 1)
    add_status_validation(ws3, "I", start3, end3 - 1, ["Pass", "Fail", "Pending"])

    wb.save(str(OUT / "Shadow_Support_Tracker.xlsx"))
    print(f"  Generated: Shadow_Support_Tracker.xlsx")

# ═══════════════════════════════════════════════════════════════
# 2. RAID Log
# ═══════════════════════════════════════════════════════════════
def gen_raid_log():
    wb = Workbook()

    # ── Risks ──
    ws = wb.active
    ws.title = "Risks"
    h = ["Risk ID", "Risk Description", "Category", "Phase", "Probability", "Impact",
         "Risk Score", "Mitigation Plan", "Risk Owner", "Status",
         "Raised Date", "Target Resolution", "Actual Resolution", "Remarks"]
    w = [10, 40, 16, 24, 12, 10, 10, 40, 20, 14, 14, 14, 14, 20]
    s = setup_sheet(ws, "Risk Register", h, w)

    risks = [
        ("R-001", "Key person dependency on incumbent SMEs", "People", PHASES[0]["name"], "High", "Critical",
         "Critical", "Identify backup SMEs; early documentation push", "James Wilson", "Open", "03-Aug-2026"),
        ("R-002", "Knowledge gaps post-KT due to tribal knowledge", "People", PHASES[1]["name"], "High", "High",
         "High", "Multiple assessment rounds; structured Q&A sessions", "James Wilson", "Open", "03-Aug-2026"),
        ("R-003", "Incumbent team disengagement / lack of cooperation", "People", PHASES[1]["name"], "Medium", "Critical",
         "Critical", "Executive sponsor engagement; contractual obligations", "James Wilson", "Open", "03-Aug-2026"),
        ("R-004", "Access provisioning delays beyond Week 2", "Technology", PHASES[0]["name"], "High", "High",
         "High", "Pre-raise all access requests Day 1; dedicated infra SPOC", "Pradeep Rao", "Open", "03-Aug-2026"),
        ("R-005", "Poor quality or missing documentation", "Process", PHASES[0]["name"], "High", "Medium",
         "High", "Week 1 documentation audit; gap remediation plan", "James Wilson", "Open", "03-Aug-2026"),
        ("R-006", "Time zone overlap insufficient for KT sessions", "Process", PHASES[1]["name"], "Medium", "Medium",
         "Medium", "Identify 4-hour overlap window; async materials for rest", "James Wilson", "Open", "03-Aug-2026"),
        ("R-007", "Attrition in new team during transition", "People", PHASES[1]["name"], "Medium", "Critical",
         "Critical", "Retention incentives; cross-training backup resources", "James Wilson", "Open", "03-Aug-2026"),
        ("R-008", "Environment instability during shadow/reverse shadow", "Technology", PHASES[1]["name"], "Low", "High",
         "Medium", "Environment health check pre-transition; dedicated support", "Pradeep Rao", "Open", "03-Aug-2026"),
        ("R-009", "Scope creep — additional applications or services added", "Commercial", PHASES[0]["name"], "Medium", "Medium",
         "Medium", "Strict scope document; change control process", "James Wilson", "Open", "03-Aug-2026"),
        ("R-010", "Customer SPOC unavailability for decisions/approvals", "People", PHASES[0]["name"], "Medium", "High",
         "High", "Identify backup SPOC; pre-schedule all gate reviews", "James Wilson", "Open", "03-Aug-2026"),
        ("R-011", "Knowledge assessment failures requiring retest cycles", "Process", PHASES[1]["name"], "Medium", "Medium",
         "Medium", "Early mock assessments; targeted remediation per resource", "James Wilson", "Open", "03-Aug-2026"),
        ("R-012", "Parallel BAU activities impacting KT bandwidth", "Process", PHASES[1]["name"], "Medium", "Medium",
         "Medium", "Dedicated KT hours blocked in calendar; no BAU overlap", "Rajesh Kumar", "Open", "03-Aug-2026"),
        ("R-013", "Tool license procurement delays", "Technology", PHASES[0]["name"], "Medium", "Medium",
         "Medium", "Pre-procure licenses in Week 0; interim shared access", "Pradeep Rao", "Open", "03-Aug-2026"),
        ("R-014", "SLA breach during hypercare due to learning curve", "Process", PHASES[2]["name"], "Medium", "High",
         "High", "Incumbent on-call during hypercare; warm handover per ticket", "James Wilson", "Open", "03-Aug-2026"),
        ("R-015", "Sensitive data handling compliance gaps", "Process", PHASES[0]["name"], "Low", "Critical",
         "Medium", "Security training Day 1; compliance checklist per environment", "James Wilson", "Open", "03-Aug-2026"),
    ]

    rows = []
    for r in risks:
        rows.append(list(r) + ["", "", ""])
    end = write_data_rows(ws, s, rows, len(h))
    add_status_validation(ws, "J", s, end - 1, ["Open", "Mitigating", "Closed", "Accepted"])
    add_status_validation(ws, "E", s, end - 1, ["High", "Medium", "Low"])
    add_status_validation(ws, "F", s, end - 1, ["Critical", "High", "Medium", "Low"])

    # ── Assumptions ──
    ws2 = wb.create_sheet("Assumptions")
    h2 = ["ID", "Assumption", "Category", "Phase", "Impact if Invalid", "Validation Plan",
          "Status", "Owner", "Remarks"]
    w2 = [8, 45, 14, 24, 35, 30, 12, 18, 20]
    s2 = setup_sheet(ws2, "Assumptions Log", h2, w2)

    assumptions = [
        ("A-001", "Incumbent team will cooperate fully during KT period", "People", "All Phases", "KT failure, extended timeline", "Executive sponsor confirmation", "Valid"),
        ("A-002", "All existing documentation is current and accurate", "Process", "Phase 1", "Knowledge gaps, rework", "Doc audit in Week 1", "TBD"),
        ("A-003", "DEV/SIT/UAT environments are stable and accessible", "Technology", "Phase 1", "KT delays, shadow disruption", "Environment health check Week 1", "TBD"),
        ("A-004", "Customer SPOC available for weekly governance calls", "People", "All Phases", "Decision delays", "Pre-scheduled meetings", "Valid"),
        ("A-005", "No major production incidents disrupting KT schedule", "Process", "Phase 2", "KT postponements, timeline slip", "Buffer days in schedule", "TBD"),
        ("A-006", "New team members have relevant domain experience", "People", "Phase 1", "Extended KT, additional training", "Skill assessment at onboarding", "Valid"),
        ("A-007", "VPN and network connectivity reliable across time zones", "Technology", "All Phases", "Productivity loss, KT disruption", "Connectivity test Week 1", "TBD"),
        ("A-008", "No scope changes during transition period", "Commercial", "All Phases", "Resource reallocation, delays", "Change control process", "Valid"),
        ("A-009", "ServiceNow and monitoring tools remain same during transition", "Technology", "All Phases", "Retraining needed", "Tool roadmap confirmation", "Valid"),
        ("A-010", "Incumbent team available through hypercare period", "People", "Phase 3", "Unsupported go-live", "Contractual obligation", "Valid"),
        ("A-011", "Customer will provide timely approvals for access requests", "People", "Phase 1", "Access delays → KT delays", "Escalation path defined", "TBD"),
        ("A-012", "Budget approved for all required tool licenses", "Commercial", "Phase 1", "Tool access blocked", "Procurement initiated pre-transition", "Valid"),
        ("A-013", "Remote KT is sufficient (no travel required)", "Process", "Phase 2", "Additional cost if travel needed", "KT effectiveness review Week 5", "Valid"),
        ("A-014", "English is the common working language across all teams", "People", "All Phases", "Communication barriers", "Confirmed at kickoff", "Valid"),
        ("A-015", "No regulatory or compliance changes during transition", "Process", "All Phases", "Process rework", "Regulatory calendar check", "TBD"),
    ]
    rows2 = [[a[0], a[1], a[2], a[3], a[4], a[5], a[6], "James Wilson", ""] for a in assumptions]
    end2 = write_data_rows(ws2, s2, rows2, len(h2))
    add_status_validation(ws2, "G", s2, end2 - 1, ["Valid", "Invalid", "TBD"])

    # ── Issues ──
    ws3 = wb.create_sheet("Issues")
    h3 = ["Issue ID", "Issue Description", "Category", "Phase", "Priority", "Impact",
          "Resolution Plan", "Owner", "Status", "Raised Date", "Target Resolution",
          "Actual Resolution", "Escalated To", "Remarks"]
    w3 = [10, 40, 14, 24, 12, 30, 35, 18, 14, 14, 14, 14, 18, 20]
    s3 = setup_sheet(ws3, "Issues Log", h3, w3)
    # Start empty — issues are logged during transition
    sample_issues = [
        ("I-001", "VPN access delayed for 3 new team members", "Technology", PHASES[0]["name"],
         "High", "KT sessions cannot start for affected members",
         "Escalated to IT infra; interim WebEx-based KT", "Pradeep Rao", "Open",
         "05-Aug-2026", "08-Aug-2026", "", "IT Infra Manager", ""),
    ]
    end3 = write_data_rows(ws3, s3, [list(i) for i in sample_issues], len(h3))
    add_status_validation(ws3, "I", s3, end3 + 20, ["Open", "In Progress", "Resolved", "Escalated", "Closed"])
    add_status_validation(ws3, "E", s3, end3 + 20, ["Critical", "High", "Medium", "Low"])

    # ── Dependencies ──
    ws4 = wb.create_sheet("Dependencies")
    h4 = ["Dep ID", "Description", "Type", "Phase", "Dependent Activity", "Owner",
          "Status", "Required By", "Actual Date", "Impact if Delayed", "Remarks"]
    w4 = [10, 40, 14, 24, 30, 18, 14, 14, 14, 30, 20]
    s4 = setup_sheet(ws4, "Dependencies Log", h4, w4)

    deps = [
        ("D-001", "Customer approval for VPN access", "Customer", "Phase 1", "New team onboarding", "James Wilson", "Open", "05-Aug-2026", "", "Team cannot access systems"),
        ("D-002", "Incumbent documentation handover", "Internal", "Phase 1", "KT Plan finalization", "Rajesh Kumar", "Open", "10-Aug-2026", "", "KT plan incomplete"),
        ("D-003", "ServiceNow license procurement", "External", "Phase 1", "ITSM tool training", "Pradeep Rao", "Open", "07-Aug-2026", "", "Cannot practice ticket handling"),
        ("D-004", "PROD environment read access approval", "Customer", "Phase 1", "Shadow support", "James Wilson", "Open", "14-Aug-2026", "", "Shadow limited to non-prod"),
        ("D-005", "Monitoring tool (Dynatrace) access", "External", "Phase 1", "Monitoring KT", "Pradeep Rao", "Open", "10-Aug-2026", "", "Cannot learn monitoring workflows"),
        ("D-006", "KT Plan sign-off by customer", "Customer", "Phase 1", "KT sessions start", "James Wilson", "Open", "14-Aug-2026", "", "KT sessions delayed"),
        ("D-007", "Incumbent SME availability (no leave)", "Internal", "Phase 2", "KT sessions", "Rajesh Kumar", "Open", "24-Aug-2026", "", "KT rescheduling needed"),
        ("D-008", "Test environment refresh before shadow", "Customer", "Phase 2", "Shadow support", "Pradeep Rao", "Open", "28-Aug-2026", "", "Shadow on stale data"),
        ("D-009", "Knowledge base / wiki access for new team", "Customer", "Phase 1", "Self-study learning", "James Wilson", "Open", "07-Aug-2026", "", "Self-learning delayed"),
        ("D-010", "Change management board approval for go-live", "Customer", "Phase 3", "Go-Live", "James Wilson", "Open", "02-Oct-2026", "", "Go-live postponed"),
        ("D-011", "Security clearance for new team (PROD write)", "Customer", "Phase 2", "Reverse shadow", "James Wilson", "Open", "11-Sep-2026", "", "Reverse shadow limited"),
        ("D-012", "Incumbent retention through hypercare", "Commercial", "Phase 3", "Hypercare support", "James Wilson", "Open", "21-Sep-2026", "", "No escalation path during hypercare"),
        ("D-013", "Shared drive / SharePoint migration to new team", "Internal", "Phase 3", "Documentation handover", "Pradeep Rao", "Open", "25-Sep-2026", "", "Docs inaccessible post-transition"),
        ("D-014", "Customer sign-off on SOP/Runbook quality", "Customer", "Phase 2", "Phase 2 gate review", "James Wilson", "Open", "18-Sep-2026", "", "Gate review blocked"),
        ("D-015", "Distribution list ownership transfer", "Internal", "Phase 3", "Communication handover", "Pradeep Rao", "Open", "05-Oct-2026", "", "Alerts go to wrong team"),
    ]
    rows4 = [list(d) for d in deps]
    end4 = write_data_rows(ws4, s4, rows4, len(h4))
    add_status_validation(ws4, "G", s4, end4 - 1, ["Open", "Met", "At Risk", "Closed"])

    wb.save(str(OUT / "RAID_Log.xlsx"))
    print(f"  Generated: RAID_Log.xlsx")

# ═══════════════════════════════════════════════════════════════
# 3. Governance Tracker
# ═══════════════════════════════════════════════════════════════
def gen_governance():
    wb = Workbook()

    # ── RACI Matrix ──
    ws = wb.active
    ws.title = "RACI Matrix"
    roles = ["Transition Mgr", "Incumbent Lead", "New Team Lead", "Customer SPOC",
             "PMO", "Program Director", "Incumbent SMEs", "New Team Members", "DBA/Infra", "QA Lead"]
    h = ["Activity", "Phase"] + roles
    w = [38, 24] + [14] * len(roles)
    s = setup_sheet(ws, "RACI Matrix — Transition Activities", h, w)

    raci_data = [
        ("Transition Kickoff", "Preparation", "R", "C", "A", "I", "C", "A", "I", "I", "I", "I"),
        ("Transition Plan Development", "Preparation", "R", "C", "C", "A", "C", "I", "I", "I", "C", "I"),
        ("KT Plan Preparation", "Preparation", "R", "C", "C", "A", "I", "I", "C", "I", "I", "I"),
        ("Team Onboarding", "Preparation", "R", "I", "A", "I", "C", "I", "I", "I", "C", "I"),
        ("Access Provisioning", "Preparation", "A", "C", "C", "C", "I", "I", "I", "I", "R", "I"),
        ("Environment Setup & Validation", "Preparation", "A", "C", "C", "C", "I", "I", "I", "I", "R", "I"),
        ("Documentation Inventory", "Preparation", "R", "A", "C", "I", "I", "I", "C", "I", "C", "C"),
        ("Governance Setup", "Preparation", "R", "C", "C", "A", "R", "A", "I", "I", "I", "I"),
        ("Phase 1 Gate Review", "Preparation", "R", "C", "C", "A", "C", "A", "I", "I", "I", "I"),
        ("KT Sessions Delivery", "Knowledge Acq.", "A", "R", "C", "I", "I", "I", "R", "R", "C", "I"),
        ("KT Sessions Attendance", "Knowledge Acq.", "A", "I", "R", "I", "I", "I", "I", "R", "C", "I"),
        ("Shadow Support", "Knowledge Acq.", "A", "C", "C", "I", "I", "I", "R", "R", "I", "I"),
        ("SOP Creation", "Knowledge Acq.", "A", "R", "C", "I", "I", "I", "R", "C", "C", "C"),
        ("Runbook Creation", "Knowledge Acq.", "A", "R", "C", "I", "I", "I", "R", "C", "R", "C"),
        ("Knowledge Assessment", "Knowledge Acq.", "R", "C", "C", "I", "I", "I", "C", "R", "I", "C"),
        ("KT Gap Remediation", "Knowledge Acq.", "R", "C", "A", "I", "I", "I", "R", "R", "I", "I"),
        ("Phase 2 Gate Review", "Knowledge Acq.", "R", "C", "C", "A", "C", "A", "I", "I", "I", "I"),
        ("Reverse Shadow", "Closure", "A", "C", "C", "I", "I", "I", "C", "R", "I", "I"),
        ("Reverse KT Validation", "Closure", "A", "R", "C", "I", "I", "I", "R", "R", "I", "I"),
        ("Go-Live Readiness Review", "Closure", "R", "C", "C", "A", "C", "A", "I", "I", "C", "C"),
        ("Go/No-Go Decision", "Closure", "R", "C", "C", "A", "C", "A", "I", "I", "I", "I"),
        ("Go-Live Execution", "Closure", "R", "C", "A", "I", "I", "I", "C", "R", "R", "C"),
        ("Hypercare Monitoring", "Closure", "A", "C", "R", "I", "I", "I", "C", "R", "R", "C"),
        ("Incident Management (Hypercare)", "Closure", "A", "C", "R", "I", "I", "I", "C", "R", "C", "I"),
        ("Documentation Sign-off", "Closure", "R", "A", "C", "A", "I", "I", "C", "C", "C", "C"),
        ("Incumbent Access Revocation", "Closure", "A", "C", "I", "C", "I", "I", "I", "I", "R", "I"),
        ("Lessons Learned", "Closure", "R", "C", "C", "C", "C", "I", "C", "C", "C", "C"),
        ("Transition Closure Report", "Closure", "R", "C", "C", "A", "C", "A", "I", "I", "I", "I"),
        ("Final Sign-off", "Closure", "R", "C", "C", "A", "C", "A", "I", "I", "I", "I"),
        ("Weekly Status Reporting", "All Phases", "R", "C", "C", "I", "C", "I", "I", "I", "I", "I"),
        ("Risk Management", "All Phases", "R", "C", "C", "I", "R", "I", "I", "I", "I", "I"),
        ("Stakeholder Communication", "All Phases", "R", "C", "C", "I", "C", "A", "I", "I", "I", "I"),
    ]

    rows = [list(r) for r in raci_data]
    end = write_data_rows(ws, s, rows, len(h))

    # Color-code RACI cells
    raci_colors = {
        "R": PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid"),
        "A": PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
        "C": PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid"),
        "I": PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"),
    }
    for row_idx in range(s, end):
        for col_idx in range(3, 3 + len(roles)):
            cell = ws.cell(row=row_idx, column=col_idx)
            val = str(cell.value).strip().upper() if cell.value else ""
            if val in raci_colors:
                cell.fill = raci_colors[val]
                cell.alignment = CENTER

    # ── Governance Meetings ──
    ws2 = wb.create_sheet("Governance Meetings")
    h2 = ["Meeting", "Frequency", "Day", "Time (Multi-TZ)", "Chairperson",
          "Attendees", "Agenda Template", "Minutes Owner", "Status"]
    w2 = [24, 12, 10, 36, 20, 45, 30, 20, 12]
    s2 = setup_sheet(ws2, "Governance Meeting Cadence", h2, w2)

    rows2 = []
    for gm in GOVERNANCE_MEETINGS:
        rows2.append([gm["name"], gm["freq"], gm["day"], gm["time"],
                       "James Wilson", gm["attendees"],
                       f"{gm['name']} standard agenda", "James Wilson", "Active"])
    write_data_rows(ws2, s2, rows2, len(h2))

    # ── Weekly Status Report Template ──
    ws3 = wb.create_sheet("Weekly Status Report")
    h3 = ["Field", "Value"]
    w3 = [30, 60]
    s3 = setup_sheet(ws3, "Weekly Status Report — Template", h3, w3)

    template_fields = [
        ("Reporting Week", "Week X (DD-MMM to DD-MMM-2026)"),
        ("Report Date", ""),
        ("Overall RAG", "Green / Amber / Red"),
        ("Current Phase", ""),
        ("KT Progress %", ""),
        ("Milestones Due This Week", ""),
        ("Milestones Completed This Week", ""),
        ("Top Risk #1", ""),
        ("Top Risk #2", ""),
        ("Top Risk #3", ""),
        ("Top Issue #1", ""),
        ("Top Issue #2", ""),
        ("Top Issue #3", ""),
        ("Actions Due This Week", ""),
        ("Actions Completed", ""),
        ("Actions Overdue", ""),
        ("Decisions Required", ""),
        ("Escalations", ""),
        ("Next Week Plan", ""),
        ("Prepared By", "James Wilson"),
        ("Reviewed By", ""),
        ("Distribution", "Steering Committee, PMO, Customer SPOC"),
    ]
    write_data_rows(ws3, s3, template_fields, 2)

    # ── Deliverables Tracker ──
    ws4 = wb.create_sheet("Deliverables Tracker")
    h4 = ["S.No.", "Deliverable", "Phase", "Owner", "Reviewer", "Approver",
          "Due Date", "Submission Date", "Status", "Version", "Storage Location", "Remarks"]
    w4 = [6, 35, 22, 20, 20, 20, 14, 14, 14, 10, 25, 20]
    s4 = setup_sheet(ws4, "Transition Deliverables Tracker", h4, w4)

    deliverables = [
        (1, "Transition Plan Document", "Preparation", "James Wilson", "Rajesh Kumar", "Customer SPOC", "07-Aug-2026"),
        (2, "RACI Matrix", "Preparation", "James Wilson", "Rajesh Kumar", "Customer SPOC", "07-Aug-2026"),
        (3, "KT Plan", "Preparation", "James Wilson", "Rajesh Kumar", "Customer SPOC", "14-Aug-2026"),
        (4, "KT Calendar", "Preparation", "James Wilson", "Rajesh Kumar", "Customer SPOC", "14-Aug-2026"),
        (5, "Communication Plan", "Preparation", "James Wilson", "PMO", "Program Director", "07-Aug-2026"),
        (6, "RAID Log (Initialized)", "Preparation", "James Wilson", "PMO", "Program Director", "05-Aug-2026"),
        (7, "Documentation Inventory", "Preparation", "James Wilson", "Anita Das", "Rajesh Kumar", "14-Aug-2026"),
        (8, "Phase 1 Gate Review Report", "Preparation", "James Wilson", "PMO", "Customer SPOC", "21-Aug-2026"),
        (9, "Weekly Status Report #1-#10", "All Phases", "James Wilson", "PMO", "Steering Committee", "Weekly"),
        (10, "KT Session Recordings", "Knowledge Acq.", "Incumbent SMEs", "James Wilson", "N/A", "18-Sep-2026"),
        (11, "KT Materials & Presentations", "Knowledge Acq.", "Incumbent SMEs", "New Team", "James Wilson", "18-Sep-2026"),
        (12, "SOPs (All Applications)", "Knowledge Acq.", "Incumbent SMEs", "New Team", "James Wilson", "18-Sep-2026"),
        (13, "Runbooks (All Applications)", "Knowledge Acq.", "Incumbent SMEs", "New Team", "Pradeep Rao", "18-Sep-2026"),
        (14, "Knowledge Assessment Reports", "Knowledge Acq.", "James Wilson", "Rajesh Kumar", "Customer SPOC", "18-Sep-2026"),
        (15, "Shadow Support Logs", "Knowledge Acq.", "New Team Members", "James Wilson", "N/A", "18-Sep-2026"),
        (16, "Phase 2 Gate Review Report", "Knowledge Acq.", "James Wilson", "PMO", "Customer SPOC", "18-Sep-2026"),
        (17, "Reverse Shadow Validation Report", "Closure", "James Wilson", "Rajesh Kumar", "Customer SPOC", "02-Oct-2026"),
        (18, "Go-Live Readiness Checklist", "Closure", "James Wilson", "Rajesh Kumar", "Customer SPOC", "02-Oct-2026"),
        (19, "Go-Live Checklist", "Closure", "James Wilson", "PMO", "Program Director", "05-Oct-2026"),
        (20, "Hypercare Metrics Report (Weekly)", "Closure", "James Wilson", "PMO", "Customer SPOC", "Weekly"),
        (21, "Access Revocation Confirmation", "Closure", "Pradeep Rao", "James Wilson", "Customer SPOC", "09-Oct-2026"),
        (22, "Lessons Learned Document", "Closure", "James Wilson", "All Leads", "Program Director", "09-Oct-2026"),
        (23, "Transition Closure Report", "Closure", "James Wilson", "PMO", "Customer SPOC", "09-Oct-2026"),
        (24, "Final Sign-off Document", "Closure", "James Wilson", "Rajesh Kumar", "Program Director", "09-Oct-2026"),
        (25, "Updated KEDB (Knowledge Base)", "Closure", "New Team", "Incumbent SMEs", "James Wilson", "09-Oct-2026"),
    ]

    rows4 = [[d[0], d[1], d[2], d[3], d[4], d[5], d[6], "", "Not Started", "1.0", "SharePoint", ""] for d in deliverables]
    end4 = write_data_rows(ws4, s4, rows4, len(h4))
    add_status_validation(ws4, "I", s4, end4 - 1)
    add_status_conditional(ws4, "I", s4, end4 - 1)

    wb.save(str(OUT / "Governance_Tracker.xlsx"))
    print(f"  Generated: Governance_Tracker.xlsx")

# ═══════════════════════════════════════════════════════════════
# 4. Action Tracker
# ═══════════════════════════════════════════════════════════════
def gen_action_tracker():
    wb = Workbook()
    ws = wb.active
    ws.title = "Actions"
    h = ["Action ID", "Action Description", "Category", "Phase", "Priority",
         "Owner", "Assigned To", "Raised Date", "Due Date", "Status",
         "% Complete", "Dependency", "Remarks", "Escalation Required"]
    w = [10, 42, 14, 22, 10, 20, 20, 14, 14, 14, 10, 25, 20, 14]
    s = setup_sheet(ws, "Transition Action Tracker", h, w)

    actions = [
        ("ACT-001", "Send welcome email to new team with onboarding pack", "Onboarding", PHASES[0]["name"], "High", "James Wilson", "James Wilson", "03-Aug-2026", "04-Aug-2026", "Not Started", 0),
        ("ACT-002", "Raise VPN access requests for all 10 new members", "Access", PHASES[0]["name"], "Critical", "Pradeep Rao", "Pradeep Rao", "03-Aug-2026", "05-Aug-2026", "Not Started", 0),
        ("ACT-003", "Schedule kickoff meeting with all stakeholders", "Governance", PHASES[0]["name"], "High", "James Wilson", "James Wilson", "03-Aug-2026", "04-Aug-2026", "Not Started", 0),
        ("ACT-004", "Collect existing documentation from incumbent", "Documentation", PHASES[0]["name"], "High", "James Wilson", "Anita Das", "04-Aug-2026", "10-Aug-2026", "Not Started", 0),
        ("ACT-005", "Create ServiceNow accounts for new team", "Access", PHASES[0]["name"], "High", "Pradeep Rao", "Sanjay Gupta", "04-Aug-2026", "07-Aug-2026", "Not Started", 0),
        ("ACT-006", "Set up recurring governance meeting invites", "Governance", PHASES[0]["name"], "Medium", "James Wilson", "James Wilson", "04-Aug-2026", "06-Aug-2026", "Not Started", 0),
        ("ACT-007", "Finalize KT session schedule with incumbent SMEs", "Planning", PHASES[0]["name"], "High", "James Wilson", "Rajesh Kumar", "07-Aug-2026", "14-Aug-2026", "Not Started", 0),
        ("ACT-008", "Procure Dynatrace/Splunk licenses for new team", "Access", PHASES[0]["name"], "High", "Pradeep Rao", "Pradeep Rao", "04-Aug-2026", "10-Aug-2026", "Not Started", 0),
        ("ACT-009", "Conduct baseline knowledge assessment", "Assessment", PHASES[0]["name"], "Medium", "James Wilson", "James Wilson", "10-Aug-2026", "14-Aug-2026", "Not Started", 0),
        ("ACT-010", "Create shared Teams channel for transition team", "Communication", PHASES[0]["name"], "Low", "James Wilson", "James Wilson", "03-Aug-2026", "04-Aug-2026", "Not Started", 0),
        ("ACT-011", "Validate DEV/SIT environment connectivity", "Infrastructure", PHASES[0]["name"], "High", "Pradeep Rao", "Sanjay Gupta", "07-Aug-2026", "11-Aug-2026", "Not Started", 0),
        ("ACT-012", "Request PROD read access for shadow support", "Access", PHASES[0]["name"], "High", "James Wilson", "Customer SPOC", "10-Aug-2026", "18-Aug-2026", "Not Started", 0),
        ("ACT-013", "Set up KT recording repository (SharePoint)", "Documentation", PHASES[0]["name"], "Medium", "James Wilson", "Pradeep Rao", "05-Aug-2026", "07-Aug-2026", "Not Started", 0),
        ("ACT-014", "Map incumbent SME to new team member per app", "Planning", PHASES[0]["name"], "High", "James Wilson", "Rajesh Kumar", "04-Aug-2026", "06-Aug-2026", "Not Started", 0),
        ("ACT-015", "Create SOP template for standardized documentation", "Documentation", PHASES[0]["name"], "Medium", "James Wilson", "Anita Das", "07-Aug-2026", "11-Aug-2026", "Not Started", 0),
        ("ACT-016", "Schedule mid-transition assessment for Week 6", "Assessment", PHASES[1]["name"], "Medium", "James Wilson", "James Wilson", "24-Aug-2026", "28-Aug-2026", "Not Started", 0),
        ("ACT-017", "Review shadow support logs weekly", "Review", PHASES[1]["name"], "Medium", "James Wilson", "James Wilson", "28-Aug-2026", "Ongoing", "Not Started", 0),
        ("ACT-018", "Prepare Go-Live readiness checklist", "Governance", PHASES[2]["name"], "High", "James Wilson", "James Wilson", "14-Sep-2026", "18-Sep-2026", "Not Started", 0),
        ("ACT-019", "Schedule Go/No-Go decision meeting", "Governance", PHASES[2]["name"], "High", "James Wilson", "James Wilson", "28-Sep-2026", "02-Oct-2026", "Not Started", 0),
        ("ACT-020", "Prepare transition closure report", "Governance", PHASES[2]["name"], "High", "James Wilson", "James Wilson", "05-Oct-2026", "09-Oct-2026", "Not Started", 0),
        ("ACT-021", "Initiate incumbent access revocation process", "Access", PHASES[2]["name"], "High", "Pradeep Rao", "Pradeep Rao", "05-Oct-2026", "09-Oct-2026", "Not Started", 0),
        ("ACT-022", "Conduct lessons learned workshop", "Governance", PHASES[2]["name"], "Medium", "James Wilson", "James Wilson", "07-Oct-2026", "08-Oct-2026", "Not Started", 0),
        ("ACT-023", "Transfer distribution list ownership", "Infrastructure", PHASES[2]["name"], "Medium", "Pradeep Rao", "Sanjay Gupta", "05-Oct-2026", "09-Oct-2026", "Not Started", 0),
        ("ACT-024", "Final hypercare metrics compilation", "Metrics", PHASES[2]["name"], "High", "James Wilson", "James Wilson", "07-Oct-2026", "09-Oct-2026", "Not Started", 0),
        ("ACT-025", "Obtain final stakeholder sign-off", "Governance", PHASES[2]["name"], "Critical", "James Wilson", "Customer SPOC", "09-Oct-2026", "09-Oct-2026", "Not Started", 0),
    ]

    rows = [[a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9], a[10], "", "", "No"] for a in actions]
    end = write_data_rows(ws, s, rows, len(h))
    add_status_validation(ws, "J", s, end - 1)
    add_status_conditional(ws, "J", s, end - 1)
    add_status_validation(ws, "E", s, end - 1, ["Critical", "High", "Medium", "Low"])
    add_percent_validation(ws, "K", s, end - 1)

    wb.save(str(OUT / "Action_Tracker.xlsx"))
    print(f"  Generated: Action_Tracker.xlsx")


def main():
    gen_shadow_tracker()
    gen_raid_log()
    gen_governance()
    gen_action_tracker()

if __name__ == "__main__":
    main()
