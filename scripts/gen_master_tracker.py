#!/usr/bin/env python3
"""Generate Master_Transition_Tracker.xlsx — the primary transition schedule workbook."""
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

# ── Activity data ──────────────────────────────────────────────
def build_activities():
    """Return list of dicts for every transition activity."""
    acts = []
    sno = 0

    # ── PHASE 1: Transition Preparation (Weeks 1-3) ──
    p1 = PHASES[0]
    phase1_activities = [
        ("Transition Kickoff Meeting", "Kickoff", "ALL", "James Wilson", "Rajesh Kumar", 1, 1, 1, None, "Kickoff deck, attendance sheet"),
        ("Transition Plan Sign-off", "Planning", "ALL", "James Wilson", "Rajesh Kumar", 1, 1, 2, None, "Signed Transition Plan"),
        ("Team Introductions & Role Mapping", "Onboarding", "ALL", "James Wilson", "Rajesh Kumar", 1, 1, 1, None, "Role mapping document"),
        ("New Team Onboarding - HR & Admin", "Onboarding", "ALL", "James Wilson", None, 1, 1, 3, None, "Onboarding checklist"),
        ("Laptop/VDI Provisioning", "Infrastructure", "ALL", "Pradeep Rao", "Sanjay Gupta", 1, 1, 3, None, "Asset allocation sheet"),
        ("VPN & Network Access Setup", "Access", "ALL", "Pradeep Rao", "Sanjay Gupta", 1, 1, 5, None, "VPN access confirmation"),
        ("Email & AD Account Creation", "Access", "ALL", "Pradeep Rao", "Sanjay Gupta", 1, 1, 3, None, "AD account list"),
        ("ITSM Tool (ServiceNow) Access", "Access", "ALL", "Pradeep Rao", "Sanjay Gupta", 1, 1, 3, "VPN & Network Access Setup", "ServiceNow access log"),
        ("Monitoring Tools Access (Dynatrace/Splunk)", "Access", "ALL", "Pradeep Rao", "Sanjay Gupta", 1, 2, 3, "VPN & Network Access Setup", "Tool access confirmation"),
        ("Application Access - DEV/SIT Environments", "Access", "ALL", "Pradeep Rao", "Sanjay Gupta", 1, 2, 5, "VPN & Network Access Setup", "Access matrix"),
        ("Application Access - UAT/PROD Environments", "Access", "ALL", "Pradeep Rao", "Sanjay Gupta", 2, 3, 5, "Application Access - DEV/SIT Environments", "Access matrix"),
        ("Documentation Inventory & Gap Analysis", "Documentation", "ALL", "James Wilson", "Anita Das", 1, 2, 5, None, "Documentation inventory sheet"),
        ("Existing Documentation Handover", "Documentation", "ALL", "James Wilson", "Anita Das", 2, 2, 3, "Documentation Inventory & Gap Analysis", "Handover receipt"),
        ("KT Plan Preparation", "Planning", "ALL", "James Wilson", "Rajesh Kumar", 1, 2, 5, None, "KT Plan document"),
        ("KT Plan Review & Sign-off", "Planning", "ALL", "James Wilson", "Rajesh Kumar", 2, 2, 2, "KT Plan Preparation", "Signed KT Plan"),
        ("KT Calendar Finalization", "Planning", "ALL", "James Wilson", "Rajesh Kumar", 2, 2, 3, "KT Plan Review & Sign-off", "KT Calendar"),
        ("Governance Structure Setup", "Governance", "ALL", "James Wilson", "Rajesh Kumar", 1, 1, 2, None, "RACI matrix, meeting invites"),
        ("Communication Plan Finalization", "Governance", "ALL", "James Wilson", "Rajesh Kumar", 1, 1, 3, None, "Communication plan document"),
        ("RAID Log Initialization", "Governance", "ALL", "James Wilson", None, 1, 1, 1, None, "RAID Log"),
        ("Baseline Knowledge Assessment", "Assessment", "ALL", "James Wilson", "Rajesh Kumar", 2, 3, 5, None, "Baseline assessment scores"),
        ("Application Landscape Overview (All Apps)", "KT", "ALL", "James Wilson", "Rajesh Kumar", 2, 2, 3, None, "Architecture overview deck"),
        ("Infrastructure & Architecture Walkthrough", "KT", "ALL", "Pradeep Rao", "Sanjay Gupta", 2, 3, 5, None, "Infra documentation"),
        ("Environment Setup Validation", "Infrastructure", "ALL", "Pradeep Rao", "Sanjay Gupta", 2, 3, 5, "Application Access - DEV/SIT Environments", "Environment readiness report"),
        ("Phase 1 Gate Review", "Governance", "ALL", "James Wilson", "Rajesh Kumar", 3, 3, 1, None, "Gate review minutes, sign-off"),
    ]

    for title, sub, app, new_owner, inc_owner, ws, we, dur, dep, deliv in phase1_activities:
        sno += 1
        acts.append({
            "sno": sno, "activity": title, "phase": p1["name"], "sub_phase": sub,
            "application": app, "owner_inc": inc_owner or "", "owner_new": new_owner,
            "start": week_start(ws), "end": week_end(we),
            "duration": dur, "week": f"W{ws}" if ws == we else f"W{ws}-W{we}",
            "dependency": dep or "", "status": "Not Started", "pct": 0,
            "rag": "Green", "remarks": "", "risk": "Low", "deliverable": deliv,
        })

    # ── PHASE 2: Knowledge Acquisition (Weeks 4-7) ──
    p2 = PHASES[1]
    app_kt_map = {
        "CBS": ("Sarah Chen", "Rajesh Kumar"),
        "TFM": ("Michael O'Brien", "Priya Sharma"),
        "TMS": ("Fatima Al-Rashid", "Amit Patel"),
        "CMS": ("David Kim", "Deepa Nair"),
        "PGW": ("David Kim", "Vikram Singh"),
        "IBP": ("Emma Thompson", "Sunita Reddy"),
        "MBA": ("Carlos Rodriguez", "Arun Menon"),
        "CRM": ("Carlos Rodriguez", "Kavita Joshi"),
    }

    for app_info in APPLICATIONS:
        aid = app_info["id"]
        aname = app_info["name"]
        new_m, inc_m = app_kt_map[aid]
        kt_week = 4 if app_info["priority"] in ("P1",) else 5

        # KT Sessions
        sno += 1
        acts.append({
            "sno": sno, "activity": f"KT Sessions - {aname}", "phase": p2["name"],
            "sub_phase": "Knowledge Transfer", "application": aid,
            "owner_inc": inc_m, "owner_new": new_m,
            "start": week_start(kt_week), "end": week_end(kt_week + 1),
            "duration": 10, "week": f"W{kt_week}-W{kt_week+1}",
            "dependency": "Phase 1 Gate Review", "status": "Not Started", "pct": 0,
            "rag": "Green", "remarks": "", "risk": "Medium", "deliverable": "KT session recordings, materials",
        })

        # SOP Creation
        sno += 1
        acts.append({
            "sno": sno, "activity": f"SOP Creation - {aname}", "phase": p2["name"],
            "sub_phase": "Documentation", "application": aid,
            "owner_inc": inc_m, "owner_new": new_m,
            "start": week_start(kt_week + 1), "end": week_end(kt_week + 2),
            "duration": 5, "week": f"W{kt_week+1}-W{kt_week+2}",
            "dependency": f"KT Sessions - {aname}", "status": "Not Started", "pct": 0,
            "rag": "Green", "remarks": "", "risk": "Low", "deliverable": f"SOPs for {aid}",
        })

        # Runbook Creation
        sno += 1
        acts.append({
            "sno": sno, "activity": f"Runbook Creation - {aname}", "phase": p2["name"],
            "sub_phase": "Documentation", "application": aid,
            "owner_inc": inc_m, "owner_new": new_m,
            "start": week_start(kt_week + 1), "end": week_end(kt_week + 2),
            "duration": 5, "week": f"W{kt_week+1}-W{kt_week+2}",
            "dependency": f"KT Sessions - {aname}", "status": "Not Started", "pct": 0,
            "rag": "Green", "remarks": "", "risk": "Low", "deliverable": f"Runbooks for {aid}",
        })

        # Shadow Support
        sno += 1
        acts.append({
            "sno": sno, "activity": f"Shadow Support - {aname}", "phase": p2["name"],
            "sub_phase": "Shadow", "application": aid,
            "owner_inc": inc_m, "owner_new": new_m,
            "start": week_start(5), "end": week_end(7),
            "duration": 15, "week": "W5-W7",
            "dependency": f"KT Sessions - {aname}", "status": "Not Started", "pct": 0,
            "rag": "Green", "remarks": "", "risk": "Medium", "deliverable": "Shadow log, ticket observations",
        })

    # Cross-cutting Phase 2 activities
    phase2_cross = [
        ("L1/L2/L3 Process Walkthrough", "Process", "ALL", "James Wilson", "Rajesh Kumar", 4, 4, 3, "Phase 1 Gate Review", "Process documentation"),
        ("Incident Management Training", "Training", "ALL", "James Wilson", "Rajesh Kumar", 4, 4, 2, None, "Training completion records"),
        ("Change Management Training", "Training", "ALL", "James Wilson", "Rajesh Kumar", 4, 5, 2, None, "Training completion records"),
        ("Monitoring & Alerting Walkthrough", "KT", "ALL", "Pradeep Rao", "Sanjay Gupta", 4, 5, 3, None, "Monitoring runbook"),
        ("Batch Job Processing Training", "KT", "ALL", "Pradeep Rao", "Sanjay Gupta", 5, 5, 3, None, "Batch schedule documentation"),
        ("Database Administration KT", "KT", "ALL", "Pradeep Rao", "Sanjay Gupta", 5, 6, 5, None, "DB admin runbooks"),
        ("Mid-Transition Knowledge Assessment", "Assessment", "ALL", "James Wilson", "Rajesh Kumar", 6, 6, 3, None, "Assessment scores"),
        ("KT Gap Analysis & Remediation", "Assessment", "ALL", "James Wilson", "Rajesh Kumar", 6, 7, 5, "Mid-Transition Knowledge Assessment", "Gap remediation plan"),
        ("Phase 2 Gate Review", "Governance", "ALL", "James Wilson", "Rajesh Kumar", 7, 7, 1, None, "Gate review minutes, sign-off"),
    ]

    for title, sub, app, new_o, inc_o, ws, we, dur, dep, deliv in phase2_cross:
        sno += 1
        acts.append({
            "sno": sno, "activity": title, "phase": p2["name"], "sub_phase": sub,
            "application": app, "owner_inc": inc_o, "owner_new": new_o,
            "start": week_start(ws), "end": week_end(we),
            "duration": dur, "week": f"W{ws}" if ws == we else f"W{ws}-W{we}",
            "dependency": dep or "", "status": "Not Started", "pct": 0,
            "rag": "Green", "remarks": "", "risk": "Medium", "deliverable": deliv,
        })

    # ── PHASE 3: Closure & Hypercare (Weeks 8-10) ──
    p3 = PHASES[2]

    for app_info in APPLICATIONS:
        aid = app_info["id"]
        aname = app_info["name"]
        new_m, inc_m = app_kt_map[aid]
        sno += 1
        acts.append({
            "sno": sno, "activity": f"Reverse Shadow - {aname}", "phase": p3["name"],
            "sub_phase": "Reverse Shadow", "application": aid,
            "owner_inc": inc_m, "owner_new": new_m,
            "start": week_start(8), "end": week_end(9),
            "duration": 10, "week": "W8-W9",
            "dependency": f"Shadow Support - {aname}", "status": "Not Started", "pct": 0,
            "rag": "Green", "remarks": "", "risk": "Medium", "deliverable": "Reverse shadow log, validation report",
        })

    phase3_activities = [
        ("Final Knowledge Assessment", "Assessment", "ALL", "James Wilson", "Rajesh Kumar", 8, 8, 3, None, "Final assessment scores"),
        ("Reverse KT Validation", "Validation", "ALL", "James Wilson", "Rajesh Kumar", 8, 9, 5, "Final Knowledge Assessment", "Validation sign-off"),
        ("Documentation Final Review & Sign-off", "Documentation", "ALL", "James Wilson", "Anita Das", 8, 9, 5, None, "Signed documentation list"),
        ("SOP & Runbook Final Approval", "Documentation", "ALL", "James Wilson", "Anita Das", 9, 9, 3, None, "Approved SOPs/Runbooks"),
        ("Go-Live Readiness Review", "Governance", "ALL", "James Wilson", "Rajesh Kumar", 9, 9, 1, None, "Readiness checklist"),
        ("Go/No-Go Decision", "Governance", "ALL", "James Wilson", "Rajesh Kumar", 9, 9, 1, "Go-Live Readiness Review", "Go/No-Go minutes"),
        ("Go-Live - New Team Takes Over", "Go-Live", "ALL", "James Wilson", "Rajesh Kumar", 10, 10, 1, "Go/No-Go Decision", "Go-Live confirmation"),
        ("Hypercare - Week 8 Monitoring", "Hypercare", "ALL", "James Wilson", "Rajesh Kumar", 8, 8, 5, None, "Daily metrics report"),
        ("Hypercare - Week 9 Monitoring", "Hypercare", "ALL", "James Wilson", "Rajesh Kumar", 9, 9, 5, None, "Daily metrics report"),
        ("Hypercare - Week 10 Monitoring", "Hypercare", "ALL", "James Wilson", "Rajesh Kumar", 10, 10, 5, None, "Daily metrics report"),
        ("Incumbent Access Revocation", "Access", "ALL", "Pradeep Rao", "Sanjay Gupta", 10, 10, 3, "Go-Live - New Team Takes Over", "Access revocation log"),
        ("Lessons Learned Session", "Governance", "ALL", "James Wilson", "Rajesh Kumar", 10, 10, 1, None, "Lessons learned document"),
        ("Transition Closure Report", "Governance", "ALL", "James Wilson", None, 10, 10, 2, None, "Closure report"),
        ("Final Stakeholder Sign-off", "Governance", "ALL", "James Wilson", "Rajesh Kumar", 10, 10, 1, "Transition Closure Report", "Signed closure document"),
        ("Phase 3 Gate Review & Transition Close", "Governance", "ALL", "James Wilson", "Rajesh Kumar", 10, 10, 1, None, "Final gate review minutes"),
    ]

    for title, sub, app, new_o, inc_o, ws, we, dur, dep, deliv in phase3_activities:
        sno += 1
        acts.append({
            "sno": sno, "activity": title, "phase": p3["name"], "sub_phase": sub,
            "application": app, "owner_inc": inc_o, "owner_new": new_o,
            "start": week_start(ws), "end": week_end(we),
            "duration": dur, "week": f"W{ws}" if ws == we else f"W{ws}-W{we}",
            "dependency": dep or "", "status": "Not Started", "pct": 0,
            "rag": "Green", "remarks": "", "risk": "Low", "deliverable": deliv,
        })

    return acts


def build_milestones():
    return [
        (1, "Transition Kickoff", "Preparation", week_start(1), "James Wilson", "Kickoff deck, attendance"),
        (2, "Team Onboarding Complete", "Preparation", week_end(1), "James Wilson", "Onboarding checklist signed"),
        (3, "All VPN/Network Access Provisioned", "Preparation", week_end(1), "Pradeep Rao", "Access confirmation log"),
        (4, "ITSM & Monitoring Tool Access", "Preparation", week_end(2), "Pradeep Rao", "Tool access matrix"),
        (5, "Documentation Inventory Complete", "Preparation", week_end(2), "James Wilson", "Documentation inventory"),
        (6, "KT Plan Signed Off", "Preparation", week_end(2), "James Wilson", "Signed KT Plan"),
        (7, "All Application Access Provisioned", "Preparation", week_end(3), "Pradeep Rao", "Access matrix signed"),
        (8, "Phase 1 Gate Review Passed", "Preparation", week_end(3), "James Wilson", "Gate review sign-off"),
        (9, "KT Sessions 25% Complete", "Knowledge Acquisition", week_end(4), "James Wilson", "KT Tracker"),
        (10, "L1/L2/L3 Process Training Complete", "Knowledge Acquisition", week_end(4), "James Wilson", "Training records"),
        (11, "KT Sessions 50% Complete", "Knowledge Acquisition", week_end(5), "James Wilson", "KT Tracker"),
        (12, "Shadow Support Started (All Apps)", "Knowledge Acquisition", week_start(5), "James Wilson", "Shadow plan activated"),
        (13, "Mid-Transition Assessment Passed", "Knowledge Acquisition", week_end(6), "James Wilson", "Assessment scores ≥70%"),
        (14, "KT Sessions 100% Complete", "Knowledge Acquisition", week_end(7), "James Wilson", "KT Tracker - all complete"),
        (15, "All SOPs & Runbooks Drafted", "Knowledge Acquisition", week_end(7), "James Wilson", "SOP/Runbook tracker"),
        (16, "Phase 2 Gate Review Passed", "Knowledge Acquisition", week_end(7), "James Wilson", "Gate review sign-off"),
        (17, "Reverse Shadow Started", "Closure & Hypercare", week_start(8), "James Wilson", "Reverse shadow plan"),
        (18, "Final Knowledge Assessment Passed", "Closure & Hypercare", week_end(8), "James Wilson", "Assessment scores ≥70%"),
        (19, "Documentation Sign-off Complete", "Closure & Hypercare", week_end(9), "James Wilson", "Signed doc list"),
        (20, "Go-Live Readiness Approved", "Closure & Hypercare", week_end(9), "James Wilson", "Readiness checklist"),
        (21, "Go-Live — New Team Independent", "Closure & Hypercare", week_start(10), "James Wilson", "Go-Live confirmation"),
        (22, "Hypercare Week 1 Metrics Met", "Closure & Hypercare", week_end(8), "James Wilson", "SLA dashboard"),
        (23, "Incumbent Access Revoked", "Closure & Hypercare", week_end(10), "Pradeep Rao", "Access revocation log"),
        (24, "Transition Closure Sign-off", "Closure & Hypercare", week_end(10), "James Wilson", "Signed closure report"),
        (25, "Lessons Learned Captured", "Closure & Hypercare", week_end(10), "James Wilson", "Lessons learned doc"),
    ]


def create_schedule_sheet(wb, activities):
    ws = wb.active
    ws.title = "Transition Schedule"
    headers = [
        "S.No.", "Activity", "Phase", "Sub-Phase", "Application",
        "Owner (Incumbent)", "Owner (New Team)", "Start Date", "End Date",
        "Duration (days)", "Week#", "Dependency", "Status", "% Complete",
        "RAG", "Remarks", "Risk Level", "Deliverable",
    ]
    col_widths = [6, 40, 28, 18, 12, 22, 22, 14, 14, 12, 10, 30, 14, 11, 8, 25, 10, 30]
    start_row = setup_sheet(ws, f"{PROJECT_NAME} — Master Schedule", headers, col_widths)

    data = []
    for a in activities:
        data.append([
            a["sno"], a["activity"], a["phase"], a["sub_phase"], a["application"],
            a["owner_inc"], a["owner_new"],
            a["start"].strftime("%d-%b-%Y"), a["end"].strftime("%d-%b-%Y"),
            a["duration"], a["week"], a["dependency"], a["status"], a["pct"],
            a["rag"], a["remarks"], a["risk"], a["deliverable"],
        ])

    end_row = write_data_rows(ws, start_row, data, len(headers))

    # Data validations
    lr = end_row - 1
    add_status_validation(ws, "M", start_row, lr)
    add_percent_validation(ws, "N", start_row, lr)
    add_rag_validation(ws, "O", start_row, lr)
    add_status_validation(ws, "Q", start_row, lr, ["Critical", "High", "Medium", "Low"])

    # Conditional formatting
    add_status_conditional(ws, "M", start_row, lr)
    add_conditional_rag(ws, "O", start_row, lr)

    # Phase row shading
    for row_idx, a in enumerate(activities, start_row):
        if "Phase 1" in a["phase"]:
            fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
        elif "Phase 2" in a["phase"]:
            fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
        else:
            fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        if row_idx % 2 == 1:
            for c in range(1, len(headers) + 1):
                ws.cell(row=row_idx, column=c).fill = fill

    ws.auto_filter.ref = f"A2:{get_column_letter(len(headers))}{end_row}"


def create_milestone_sheet(wb, milestones):
    ws = wb.create_sheet("Milestone Tracker")
    headers = [
        "Milestone#", "Milestone", "Phase", "Target Date", "Actual Date",
        "Owner", "Status", "RAG", "Evidence / Deliverable", "Remarks",
    ]
    col_widths = [11, 38, 24, 14, 14, 20, 14, 8, 30, 25]
    start_row = setup_sheet(ws, "Transition Milestones", headers, col_widths)

    data = []
    for m in milestones:
        data.append([m[0], m[1], m[2], m[3].strftime("%d-%b-%Y"), "", m[4], "Not Started", "Green", m[5], ""])

    end_row = write_data_rows(ws, start_row, data, len(headers))
    lr = end_row - 1
    add_status_validation(ws, "G", start_row, lr)
    add_rag_validation(ws, "H", start_row, lr)
    add_status_conditional(ws, "G", start_row, lr)
    add_conditional_rag(ws, "H", start_row, lr)
    ws.auto_filter.ref = f"A2:{get_column_letter(len(headers))}{end_row}"


def create_phase_summary(wb, activities):
    ws = wb.create_sheet("Phase Summary")
    headers = [
        "Phase", "Start Date", "End Date", "Duration (weeks)", "Total Activities",
        "Completed", "In Progress", "Not Started", "Delayed", "% Complete",
        "Overall RAG", "Key Risks", "Gate Review Date",
    ]
    col_widths = [32, 14, 14, 14, 14, 12, 12, 12, 10, 12, 12, 30, 14]
    start_row = setup_sheet(ws, "Phase Summary Dashboard", headers, col_widths)

    for p in PHASES:
        phase_acts = [a for a in activities if a["phase"] == p["name"]]
        total = len(phase_acts)
        completed = sum(1 for a in phase_acts if a["status"] == "Completed")
        in_prog = sum(1 for a in phase_acts if a["status"] == "In Progress")
        not_started = sum(1 for a in phase_acts if a["status"] == "Not Started")
        delayed = sum(1 for a in phase_acts if a["status"] == "Delayed")
        ws_num = p["weeks"][0]
        we_num = p["weeks"][1]

        row_data = [
            p["name"], p["start"].strftime("%d-%b-%Y"), p["end"].strftime("%d-%b-%Y"),
            we_num - ws_num + 1, total, completed, in_prog, not_started, delayed,
            f"{(completed / total * 100):.0f}%" if total else "0%",
            "Green", "", p["end"].strftime("%d-%b-%Y"),
        ]
        for col_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=start_row, column=col_idx, value=val)
            cell.font = BODY_FONT
            cell.alignment = CENTER
            cell.border = THIN_BORDER
        start_row += 1

    add_conditional_rag(ws, "K", 3, 5)
    ws.auto_filter.ref = f"A2:{get_column_letter(len(headers))}5"


def main():
    wb = Workbook()
    activities = build_activities()
    milestones = build_milestones()

    create_schedule_sheet(wb, activities)
    create_milestone_sheet(wb, milestones)
    create_phase_summary(wb, activities)

    path = OUT / "Master_Transition_Tracker.xlsx"
    wb.save(str(path))
    print(f"  Generated: {path} ({len(activities)} activities, {len(milestones)} milestones)")


if __name__ == "__main__":
    main()
