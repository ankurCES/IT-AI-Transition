#!/usr/bin/env python3
"""Generate KT_Tracker.xlsx and Knowledge_Assessment.xlsx."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__)))
from pathlib import Path
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference, BarChart3D
from openpyxl.chart.label import DataLabelList
from config import *
from styles import *

PROJECT_DIR = Path(__file__).parent.parent
OUT = PROJECT_DIR / EXCEL_OUTPUT
OUT.mkdir(parents=True, exist_ok=True)

APP_MAP = {
    "CBS": ("Sarah Chen", "Rajesh Kumar", 40),
    "TFM": ("Michael O'Brien", "Priya Sharma", 45),
    "TMS": ("Fatima Al-Rashid", "Amit Patel", 40),
    "PGW": ("David Kim", "Vikram Singh", 38),
    "CMS": ("David Kim", "Deepa Nair", 28),
    "IBP": ("Emma Thompson", "Sunita Reddy", 26),
    "MBA": ("Carlos Rodriguez", "Arun Menon", 24),
    "CRM": ("Carlos Rodriguez", "Kavita Joshi", 18),
}

# ═══════════════════════════════════════════════════════════════
# 1. KT Plan
# ═══════════════════════════════════════════════════════════════
def create_kt_plan(wb):
    ws = wb["KT Plan"]
    h = ["S.No.", "Application", "Topic/Module", "Sub-Topic",
         "KT Method", "Incumbent SME", "New Team Member", "Week #",
         "Planned Date", "Duration (hrs)", "Priority", "Phase",
         "Prerequisites", "Status", "% Complete", "RAG", "Remarks"]
    w = [6, 24, 28, 26, 16, 22, 22, 8, 14, 10, 10, 22, 22, 14, 10, 8, 22]
    start = setup_sheet(ws, "Knowledge Transfer Plan — Detailed KT Curriculum", h, w)

    methods = ["Classroom", "Walkthrough", "Hands-on Lab", "Documentation Review"]
    priority_map = {"P1": "Critical", "P2": "High", "P3": "Medium"}

    topics = {
        "CBS": [("Architecture Overview", "Tech Stack"), ("Account Management", "Customer Onboarding"),
                ("Transaction Processing", "Real-time Flows"), ("Reconciliation", "EOD Batches"),
                ("EOD/BOD Operations", "Batch Jobs"), ("Database & Schema", "Oracle/Postgres"),
                ("Integrations", "Upstream/Downstream"), ("Reporting", "MIS/Regulatory")],
        "TFM": [("LC Processing", "Issuance"), ("BG Issuance", "Amendments"),
                ("Trade Settlements", "SWIFT Messages"), ("Compliance Checks", "Sanctions"),
                ("Document Management", "DMS"), ("Reporting", "Regulatory")],
        "TMS": [("Deal Entry", "Front Office"), ("Position Management", "Real-time"),
                ("Risk Calculations", "VaR/Exposures"), ("Settlements", "EOD Flows"),
                ("Integrations", "Bloomberg/Reuters"), ("Reporting", "Risk Reports")],
        "PGW": [("Payment Routing", "ISO 8583"), ("Settlement", "Net/Gross"),
                ("Reconciliation", "Multi-currency"), ("Fraud Rules", "Screening"),
                ("Switch Integration", "Card Networks"), ("Reporting", "Regulatory")],
        "CMS": [("Card Issuance", "Personal/Corporate"), ("Transaction Auth", "Online/POS"),
                ("Dispute Mgmt", "Chargebacks"), ("Rewards", "Loyalty Engine"),
                ("Reporting", "MIS")],
        "IBP": [("User Auth", "2FA/SSO"), ("Fund Transfer", "NEFT/RTGS/IMPS"),
                ("Bill Pay", "Biller Mgmt"), ("Session Mgmt", "Security"), ("Reporting", "MIS")],
        "MBA": [("Mobile Auth", "Biometric/PIN"), ("Push Notifications", "FCM/APNS"),
                ("QR Payments", "UPI/QR"), ("App Monitoring", "Crash Analytics"), ("Reporting", "MIS")],
        "CRM": [("Customer 360", "Unified View"), ("Case Mgmt", "Workflow"),
                ("Campaigns", "Targeting"), ("Reporting", "MIS")],
    }

    rows = []
    sno = 0
    for aid, topic_list in topics.items():
        new_m, inc_m, _ = APP_MAP[aid]
        aname = next(a["name"] for a in APPLICATIONS if a["id"] == aid)
        prio = next(a["priority"] for a in APPLICATIONS if a["id"] == aid)
        kt_week = 4 if prio == "P1" else 5
        for i, (topic, sub) in enumerate(topic_list):
            sno += 1
            method = methods[i % len(methods)]
            week_str = f"W{kt_week}" if i < len(topic_list) // 2 else f"W{kt_week + 1}"
            ws_date = week_start(int(week_str[1:]))
            we_date = week_end(int(week_str[1:]))
            rows.append([
                sno, aname, topic, sub, method, inc_m, new_m, week_str,
                ws_date.strftime("%d-%b-%Y"), "2", priority_map[prio],
                PHASES[1]["name"], "Access provisioned",
                "Not Started", 0, "Green", ""
            ])

    end = write_data_rows(ws, start, rows, len(h))
    add_status_validation(ws, "N", start, end - 1)
    add_status_conditional(ws, "N", start, end - 1)
    add_rag_validation(ws, "P", start, end - 1)
    add_conditional_rag(ws, "P", start, end - 1)
    add_percent_validation(ws, "O", start, end - 1)

    return start, end


# ═══════════════════════════════════════════════════════════════
# 2. KT Calendar
# ═══════════════════════════════════════════════════════════════
def create_kt_calendar(wb):
    ws = wb.active
    ws.title = "KT Calendar"

    h = ["Week", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
    start = setup_sheet(ws, "KT Calendar — 10-Week Schedule (All Time Zones)", h, [10, 26, 26, 26, 26, 26])

    # Pre-build KT session inventory per week
    kt_schedule = {
        1: ["Week 1 - No formal KT (Onboarding & Setup)", "", "", "", ""],
        2: ["Documentation Review", "Doc Inventory Workshop", "Architecture Walkthrough",
            "Infra Walkthrough", "Q&A / Office Hours"],
        3: ["Baseline Assessment", "App Landscape Review", "Phase 1 Gate Review Prep",
            "Gate Review Meeting", "Phase 2 Kickoff"],
        4: [("CBS", "Architecture + Account Mgmt"), ("CBS", "Transactions + Recon"),
            ("TFM", "LC + BG"), ("TFM", "Settlements"), ("TMS", "Deal Entry")],
        5: [("TMS", "Risk + Settlements"), ("PGW", "Routing + Settlement"),
            ("PGW", "Fraud + Reporting"), ("CMS", "Issuance + Auth"), ("CBS", "Q&A + Lab")],
        6: [("CBS", "Hands-on Lab"), ("TFM", "Hands-on Lab"), ("TMS", "Hands-on Lab"),
            ("IBP", "Auth + Transfers"), ("MBA", "Mobile Features")],
        7: [("PGW", "Hands-on Lab"), ("CMS", "Hands-on Lab"), ("IBP", "Bill Pay + Reporting"),
            ("MBA", "Notifications + QR"), ("CRM", "Customer 360 + Cases")],
        8: [("CBS", "Shadow Day 1"), ("CBS", "Shadow Day 2"), ("TFM", "Shadow Day 1"),
            ("TFM", "Shadow Day 2"), ("TMS", "Shadow Day 1")],
        9: [("Reverse Shadow - All Apps", "Live Tickets"), ("Reverse Shadow", "Live Tickets"),
            ("Reverse Shadow", "Live Tickets"), ("Reverse Shadow", "Live Tickets"),
            ("Reverse KT Validation - Day 1")],
        10: [("Reverse KT Validation", "Day 2"), ("Hypercare Begins", "Standalone Operations"),
             ("Hypercare", "Standalone Operations"), ("Hypercare", "Standalone Operations"),
             ("Closure Sign-off & Celebration", "")],
    }

    for week in range(1, 11):
        ws_data = week_start(week)
        row = [f"W{week} ({ws_data.strftime('%d %b')})"]
        for d, item in enumerate(kt_schedule[week]):
            if isinstance(item, tuple):
                cell_text = f"{item[0]}\n{item[1]}"
            else:
                cell_text = item
            row.append(cell_text)
        for col_idx, val in enumerate(row, 1):
            cell = ws.cell(row=start + week - 1, column=col_idx, value=val)
            cell.font = BODY_FONT
            cell.alignment = LEFT_WRAP
            cell.border = THIN_BORDER
            cell.fill = LIGHT_GRAY_FILL if week % 2 == 0 else WHITE_FILL
        ws.row_dimensions[start + week - 1].height = 45

    # Add TZ overlap notes
    note_row = start + 11
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=6)
    cell = ws.cell(row=note_row, column=1, value="Time Zone Overlap Windows (Working Hours)")
    cell.font = SUBTITLE_FONT
    cell.fill = LIGHT_BLUE_FILL
    cell.alignment = CENTER
    cell.border = BOTTOM_BORDER

    overlap_rows = [
        ["", "India (IST)", "UK (BST/GMT)", "US (ET)", "India-UK Overlap", "UK-US Overlap"],
        ["", "09:00-18:00 IST", "09:00-18:00 UK", "09:00-18:00 ET", "13:30-18:00 IST = 09:00-13:30 UK", "13:00-18:00 UK = 08:00-13:00 ET"],
        ["", "Overlap Window", "Overlap Window", "Overlap Window", "4.5 hrs daily", "5 hrs daily"],
        ["", "All-Hands", "14:00 UK", "18:30 IST", "09:00 ET (Thu)", "Steering Committee"],
    ]
    for r_offset, row in enumerate(overlap_rows, 1):
        for col_idx, val in enumerate(row, 1):
            cell = ws.cell(row=note_row + r_offset, column=col_idx, value=val)
            cell.font = BODY_FONT if r_offset > 1 else SUBHEADER_FONT
            cell.alignment = LEFT_WRAP
            cell.border = THIN_BORDER
            if r_offset == 1:
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT


# ═══════════════════════════════════════════════════════════════
# 3. Application-wise KT Tracker
# ═══════════════════════════════════════════════════════════════
def create_app_kt(wb):
    ws = wb.active
    ws.title = "App-wise KT Tracker"
    h = ["App ID", "Application", "Priority", "Complexity", "Total KT Topics",
         "Topics Planned", "Topics Completed", "Topics In Progress",
         "% Complete", "KT Hours Planned", "KT Hours Delivered",
         "New Team Member", "Incumbent SME", "Target Week",
         "Assessment Round 1", "Assessment Round 2", "Final Score", "Status", "RAG", "Remarks"]
    w = [8, 26, 10, 12, 14, 14, 16, 18, 12, 16, 16, 22, 22, 12, 16, 16, 12, 14, 8, 22]
    start = setup_sheet(ws, "Application-wise KT Tracker — Detailed Progress", h, w)

    rows = []
    for app in APPLICATIONS:
        aid = app["id"]
        new_m, inc_m, hrs = APP_MAP[aid]
        total_topics = {"CBS": 8, "TFM": 6, "TMS": 6, "PGW": 6, "CMS": 5,
                        "IBP": 5, "MBA": 5, "CRM": 4}[aid]
        kt_week = 4 if app["priority"] == "P1" else 5
        rows.append([
            aid, app["name"], app["priority"], app["complexity"], total_topics,
            total_topics, 0, 0, "0%", hrs, 0,
            new_m, inc_m, f"W{kt_week}-W{kt_week + 3}",
            "", "", "", "Not Started", "Green", ""
        ])

    end = write_data_rows(ws, start, rows, len(h))
    add_status_validation(ws, "R", start, end - 1)
    add_status_conditional(ws, "R", start, end - 1)
    add_rag_validation(ws, "S", start, end - 1)
    add_conditional_rag(ws, "S", start, end - 1)
    add_percent_validation(ws, "I", start, end - 1)
    add_percent_validation(ws, "O", start, end - 1)
    add_percent_validation(ws, "P", start, end - 1)
    add_percent_validation(ws, "Q", start, end - 1)


# ═══════════════════════════════════════════════════════════════
# 4. KT Completion Dashboard
# ═══════════════════════════════════════════════════════════════
def create_kt_dashboard(wb):
    ws = wb.active
    ws.title = "KT Completion Dashboard"

    # Title section
    ws.merge_cells("A1:G1")
    ws["A1"] = "Knowledge Transfer Completion Dashboard"
    ws["A1"].font = TITLE_FONT
    ws.row_dimensions[1].height = 35

    ws.merge_cells("A2:G2")
    ws["A2"] = f"Project: {PROJECT_NAME}  |  Customer: {CUSTOMER}  |  Start: {START_DATE.strftime('%d-%b-%Y')}"
    ws["A2"].font = SUBTITLE_FONT

    # KPI tiles
    kpis = [
        ("Total Applications", len(APPLICATIONS), NAVY),
        ("Total KT Topics", 45, HEADER_BLUE),
        ("Topics Completed", 0, GREEN),
        ("Topics In Progress", 0, ORANGE),
        ("Topics Not Started", 45, GRAY),
        ("KT Completion %", "0%", NAVY),
        ("Overall RAG", "Green", GREEN),
    ]
    for i, (label, val, color) in enumerate(kpis):
        col = i + 1
        cell = ws.cell(row=4, column=col, value=val)
        cell.font = Font(name="Calibri", size=20, bold=True, color=WHITE)
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        cell.alignment = CENTER
        ws.cell(row=5, column=col, value=label).font = Font(name="Calibri", size=10, bold=True)
        ws.cell(row=5, column=col).alignment = CENTER
        ws.row_dimensions[4].height = 50

    # Application-wise KT Progress Table
    h = ["Application", "Priority", "Topics Total", "Completed", "In Progress", "Not Started", "% Complete", "RAG"]
    start = 7
    for col_idx, header in enumerate(h, 1):
        cell = ws.cell(row=start, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = THIN_BORDER
    ws.row_dimensions[start].height = 28

    app_topics = {"CBS": 8, "TFM": 6, "TMS": 6, "PGW": 6, "CMS": 5, "IBP": 5, "MBA": 5, "CRM": 4}
    cur = start + 1
    for app in APPLICATIONS:
        total = app_topics[app["id"]]
        completed = 0
        in_prog = 0
        pct = "0%"
        rag = "Green"
        row_data = [app["name"], app["priority"], total, completed, in_prog,
                    total - completed - in_prog, pct, rag]
        for col_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=cur, column=col_idx, value=val)
            cell.font = BODY_FONT
            cell.alignment = CENTER
            cell.border = THIN_BORDER
        add_conditional_rag(ws, "H", cur, cur)
        cur += 1

    # Add bar chart
    chart = BarChart()
    chart.type = "bar"
    chart.style = 11
    chart.title = "KT Completion by Application"
    chart.y_axis.title = "Application"
    chart.x_axis.title = "Topics Completed"
    data = Reference(ws, min_col=4, min_row=start, max_row=cur - 1, max_col=4)
    cats = Reference(ws, min_col=1, min_row=start + 1, max_row=cur - 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 10
    chart.width = 18
    ws.add_chart(chart, f"J{start}")

    # Weekly KT Plan vs Actual
    note_row = cur + 12
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=8)
    cell = ws.cell(row=note_row, column=1, value="Weekly KT Hours — Plan vs Actual")
    cell.font = SUBTITLE_FONT
    cell.fill = LIGHT_BLUE_FILL

    h2 = ["Week", "Planned Hours", "Actual Hours", "Variance", "Topics Planned", "Topics Completed", "Cumulative %", "RAG"]
    for col_idx, header in enumerate(h2, 1):
        cell = ws.cell(row=note_row + 1, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER

    weekly_planned = {1: 0, 2: 8, 3: 6, 4: 32, 5: 36, 6: 32, 7: 28, 8: 24, 9: 20, 10: 8}
    cum = 0
    for w in range(1, 11):
        cum += weekly_planned[w]
        pct_cum = f"{(cum / 194 * 100):.0f}%"  # total ~194 hrs
        row_data = [f"Week {w}", weekly_planned[w], 0, f"-{weekly_planned[w]}", "", "", pct_cum, "Green"]
        for col_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=note_row + 1 + w, column=col_idx, value=val)
            cell.font = BODY_FONT
            cell.alignment = CENTER
            cell.border = THIN_BORDER
        add_conditional_rag(ws, "H", note_row + 1 + w, note_row + 1 + w)


# ═══════════════════════════════════════════════════════════════
# 5. KT Tracker workbook
# ═══════════════════════════════════════════════════════════════
def gen_kt_tracker():
    wb = Workbook()
    ws_init = wb.active
    ws_init.title = "KT Plan"
    create_kt_plan(wb)
    wb.create_sheet("KT Calendar")
    # Re-create calendar on new sheet
    ws = wb["KT Calendar"]
    h = ["Week", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
    start = setup_sheet(ws, "KT Calendar — 10-Week Schedule (All Time Zones)", h, [10, 26, 26, 26, 26, 26])
    kt_schedule = {
        1: ["Week 1 - Onboarding & Setup (No formal KT)", "", "", "", ""],
        2: ["Documentation Review", "Doc Inventory Workshop", "Architecture Walkthrough", "Infra Walkthrough", "Q&A / Office Hours"],
        3: ["Baseline Assessment", "App Landscape Review", "Phase 1 Gate Prep", "Gate Review Meeting", "Phase 2 Kickoff"],
        4: ["CBS: Architecture + Account Mgmt", "CBS: Transactions + Recon", "TFM: LC + BG", "TFM: Settlements", "TMS: Deal Entry"],
        5: ["TMS: Risk + Settlements", "PGW: Routing + Settlement", "PGW: Fraud + Reporting", "CMS: Issuance + Auth", "CBS: Q&A + Lab"],
        6: ["CBS: Hands-on Lab", "TFM: Hands-on Lab", "TMS: Hands-on Lab", "IBP: Auth + Transfers", "MBA: Mobile Features"],
        7: ["PGW: Hands-on Lab", "CMS: Hands-on Lab", "IBP: Bill Pay + Reporting", "MBA: Notifications + QR", "CRM: Customer 360 + Cases"],
        8: ["CBS: Shadow Day 1", "CBS: Shadow Day 2", "TFM: Shadow Day 1", "TFM: Shadow Day 2", "TMS: Shadow Day 1"],
        9: ["Reverse Shadow - Live Tickets", "Reverse Shadow - Live Tickets", "Reverse Shadow - Live Tickets", "Reverse Shadow - Live Tickets", "Reverse KT Validation Day 1"],
        10: ["Reverse KT Validation Day 2", "Hypercare Begins", "Hypercare - Standalone", "Hypercare - Standalone", "Closure & Sign-off"],
    }
    for week in range(1, 11):
        row = [f"W{week} ({week_start(week).strftime('%d %b')})"] + kt_schedule[week]
        for col_idx, val in enumerate(row, 1):
            cell = ws.cell(row=start + week - 1, column=col_idx, value=val)
            cell.font = BODY_FONT
            cell.alignment = LEFT_WRAP
            cell.border = THIN_BORDER
            cell.fill = LIGHT_GRAY_FILL if week % 2 == 0 else WHITE_FILL
        ws.row_dimensions[start + week - 1].height = 45

    create_app_kt(wb)
    create_kt_dashboard(wb)
    wb.save(str(OUT / "KT_Tracker.xlsx"))
    print(f"  Generated: KT_Tracker.xlsx")


# ═══════════════════════════════════════════════════════════════
# 6. Knowledge Assessment workbook
# ═══════════════════════════════════════════════════════════════
def gen_knowledge_assessment():
    wb = Workbook()
    wb.remove(wb.active)

    # Assessment Scores
    ws = wb.create_sheet("Assessment Scores")
    h = ["S.No.", "New Team Member", "Application", "Round", "Assessment Type",
         "Written Score (30)", "Practical Score (40)", "Scenario Score (30)",
         "Total Score (100)", "%", "Pass/Fail", "Pass Mark", "Retest Date",
         "Status", "Validated By", "Date", "Remarks"]
    w = [6, 22, 24, 8, 18, 14, 14, 14, 14, 10, 10, 12, 14, 14, 18, 14, 22]
    start = setup_sheet(ws, "Knowledge Assessment Scores — Written / Practical / Scenario", h, w)

    assess_types = ["Written", "Practical", "Scenario"]
    sno = 0
    for app in APPLICATIONS:
        aid = app["id"]
        new_m, inc_m, _ = APP_MAP[aid]
        for rnd in [1, 2]:
            for atype in assess_types[:2] if rnd == 1 else assess_types[1:]:
                sno += 1
                written = "" if atype != "Written" else 0
                practical = "" if atype != "Practical" else 0
                scenario = "" if atype != "Scenario" else 0
                rows_data = [sno, new_m, app["name"], f"R{rnd}", atype,
                             written, practical, scenario, 0, "0%",
                             "", "70%", "", "Not Started", inc_m, "", ""]
                for col_idx, val in enumerate(rows_data, 1):
                    cell = ws.cell(row=start + sno - 1, column=col_idx, value=val)
                    cell.font = BODY_FONT
                    cell.alignment = CENTER
                    cell.border = THIN_BORDER
                    if start + sno - 1 % 2 == 0:
                        cell.fill = LIGHT_GRAY_FILL

    end = start + sno
    add_status_validation(ws, "N", start, end - 1)
    add_status_conditional(ws, "N", start, end - 1)
    add_status_validation(ws, "K", start, end - 1, ["Pass", "Fail", "Pending"])
    add_percent_validation(ws, "F", start, end - 1)
    add_percent_validation(ws, "G", start, end - 1)
    add_percent_validation(ws, "H", start, end - 1)

    # Learning Plan
    ws2 = wb.create_sheet("Learning Plan")
    h2 = ["S.No.", "New Team Member", "Current Knowledge Level",
          "Target Knowledge Level", "Learning Objective", "Resources",
          "Method", "Start Date", "End Date", "Duration (days)",
          "Mentor", "Status", "% Complete", "Validated", "Remarks"]
    w2 = [6, 22, 18, 18, 30, 22, 18, 14, 14, 12, 22, 14, 12, 14, 22]
    s2 = setup_sheet(ws2, "Individual Learning Plan — Per Resource", h2, w2)

    lp_rows = []
    for i, mem in enumerate(NEW_TEAM, 1):
        if mem["role"] == "Transition Lead":
            continue
        for app_id in mem["apps"]:
            if app_id == "ALL":
                continue
            aname = next(a["name"] for a in APPLICATIONS if a["id"] == app_id)
            lp_rows.append([
                len(lp_rows) + 1, mem["name"], "Beginner", "Advanced",
                f"Achieve Advanced proficiency in {aname}",
                f"KT materials, recordings, runbooks for {aname}",
                "Blended (Classroom + Shadow + Reverse Shadow)",
                week_start(4).strftime("%d-%b-%Y"),
                week_end(9).strftime("%d-%b-%Y"), 30,
                APP_MAP[app_id][1], "Not Started", 0, "No", ""
            ])

    e2 = write_data_rows(ws2, s2, lp_rows, len(h2))
    add_status_validation(ws2, "L", s2, e2 - 1)
    add_status_conditional(ws2, "L", s2, e2 - 1)
    add_percent_validation(ws2, "M", s2, e2 - 1)
    add_status_validation(ws2, "N", s2, e2 - 1, ["Yes", "No"])

    # Training Completion
    ws3 = wb.create_sheet("Training Completion")
    h3 = ["S.No.", "Resource Name", "Role", "Time Zone",
          "Training Module", "Type", "Duration (hrs)", "Planned Date",
          "Completed Date", "Score", "Pass/Fail", "Status",
          "% Complete", "Certificate", "Remarks"]
    w3 = [6, 22, 22, 12, 30, 16, 12, 14, 14, 10, 10, 14, 12, 14, 22]
    s3 = setup_sheet(ws3, "Training Completion Tracker", h3, w3)

    training_modules = [
        ("Banking Domain Fundamentals", "Classroom", 4),
        ("Application Architecture (All 8 Apps)", "Classroom", 6),
        ("Incident Management Process", "Workshop", 3),
        ("Change Management Process", "Workshop", 3),
        ("Problem Management Process", "Workshop", 2),
        ("ServiceNow ITSM Tool", "Hands-on", 4),
        ("Monitoring Tools (Dynatrace)", "Hands-on", 3),
        ("Monitoring Tools (Splunk)", "Hands-on", 3),
        ("SQL & Database Fundamentals", "Classroom", 4),
        ("Security & Compliance (Banking)", "Classroom", 2),
        ("Customer Communication Etiquette", "Workshop", 2),
        ("Time Zone Coordination & Handoff", "Workshop", 1),
        ("SOP & Runbook Walkthrough", "Hands-on", 4),
        ("Shadow Support (per app)", "Shadow", 16),
        ("Reverse Shadow (per app)", "Reverse Shadow", 16),
    ]

    tr_rows = []
    sno = 0
    for mem in NEW_TEAM:
        for mod, mtype, dur in training_modules:
            sno += 1
            tr_rows.append([
                sno, mem["name"], mem["role"], mem["tz"],
                mod, mtype, dur,
                week_start(min(4, (sno % 7) + 1)).strftime("%d-%b-%Y"),
                "", "", "", "Not Started", 0, "No", ""
            ])

    e3 = write_data_rows(ws3, s3, tr_rows, len(h3))
    add_status_validation(ws3, "L", s3, e3 - 1)
    add_status_conditional(ws3, "L", s3, e3 - 1)
    add_status_validation(ws3, "K", s3, e3 - 1, ["Pass", "Fail", "Pending", "N/A"])
    add_percent_validation(ws3, "M", s3, e3 - 1)
    add_status_validation(ws3, "N", s3, e3 - 1, ["Yes", "No", "Pending"])

    # Assessment Summary Dashboard
    ws4 = wb.create_sheet("Assessment Dashboard")
    ws4.merge_cells("A1:G1")
    ws4["A1"] = "Knowledge Assessment Summary Dashboard"
    ws4["A1"].font = TITLE_FONT
    ws4.row_dimensions[1].height = 35

    kpis = [
        ("Resources Assessed", len(NEW_TEAM) - 1, NAVY),
        ("Assessments Planned", sno, HEADER_BLUE),
        ("Passed", 0, GREEN),
        ("Failed", 0, RED),
        ("In Progress", 0, ORANGE),
        ("Avg Score %", "0%", NAVY),
        ("Overall RAG", "Green", GREEN),
    ]
    for i, (label, val, color) in enumerate(kpis):
        col = i + 1
        cell = ws4.cell(row=3, column=col, value=val)
        cell.font = Font(name="Calibri", size=20, bold=True, color=WHITE)
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
        cell.alignment = CENTER
        ws4.cell(row=4, column=col, value=label).font = Font(name="Calibri", size=10, bold=True)
        ws4.cell(row=4, column=col).alignment = CENTER
        ws4.row_dimensions[3].height = 50

    # Per-resource summary
    h4 = ["Resource", "Apps Allocated", "Avg Score %", "Status", "RAG", "Retest Required", "Ready for Production"]
    s4 = 7
    for col_idx, header in enumerate(h4, 1):
        cell = ws4.cell(row=s4, column=col_idx, value=header)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER

    cur = s4 + 1
    for mem in NEW_TEAM:
        if mem["role"] == "Transition Lead":
            continue
        apps_count = len([a for a in mem["apps"] if a != "ALL"])
        row = [mem["name"], apps_count, "0%", "Not Started", "Green", "No", "No"]
        for col_idx, val in enumerate(row, 1):
            cell = ws4.cell(row=cur, column=col_idx, value=val)
            cell.font = BODY_FONT
            cell.alignment = CENTER
            cell.border = THIN_BORDER
        add_conditional_rag(ws4, "E", cur, cur)
        cur += 1

    # Pie chart
    pie = PieChart()
    pie.title = "Assessment Status Distribution"
    labels = Reference(ws4, min_col=4, min_row=s4 + 1, max_row=cur - 1)
    data = Reference(ws4, min_col=1, min_row=s4, max_row=cur - 1)
    pie.add_data(data, titles_from_data=False)
    pie.set_categories(labels)
    pie.height = 10
    pie.width = 15
    ws4.add_chart(pie, "I7")

    wb.save(str(OUT / "Knowledge_Assessment.xlsx"))
    print(f"  Generated: Knowledge_Assessment.xlsx")


def main():
    gen_kt_tracker()
    gen_knowledge_assessment()


if __name__ == "__main__":
    main()
