"""Shared scenario data for all transition tracker generators."""
from datetime import date, timedelta

# === PROJECT CONTEXT ===
PROJECT_NAME = "Global Bank Application Support Transition"
CUSTOMER = "Global Banking Corporation"
SERVICE = "Application Support and Minor Enhancements"
TRANSITION_DURATION_WEEKS = 10
START_DATE = date(2026, 8, 3)  # Monday Week 1

# === PHASE DEFINITIONS ===
PHASES = [
    {
        "name": "Phase 1 - Transition Preparation",
        "short": "Preparation",
        "weeks": (1, 3),
        "start": date(2026, 8, 3),
        "end": date(2026, 8, 21),
        "color": "4472C4",
    },
    {
        "name": "Phase 2 - Knowledge Acquisition",
        "short": "Knowledge Acquisition",
        "weeks": (4, 7),
        "start": date(2026, 8, 24),
        "end": date(2026, 9, 18),
        "color": "ED7D31",
    },
    {
        "name": "Phase 3 - Transition Closure & Hypercare",
        "short": "Closure & Hypercare",
        "weeks": (3, 10),
        "start": date(2026, 9, 21),
        "end": date(2026, 10, 9),
        "color": "70AD47",
    },
]

def week_start(week_num):
    return START_DATE + timedelta(weeks=week_num - 1)

def week_end(week_num):
    return week_start(week_num) + timedelta(days=4)

WEEKS = [
    {"num": i, "start": week_start(i), "end": week_end(i)}
    for i in range(1, 11)
]

# === APPLICATIONS ===
APPLICATIONS = [
    {"id": "CBS", "name": "Core Banking System", "complexity": "High", "priority": "P1"},
    {"id": "TFM", "name": "Trade Finance Module", "complexity": "High", "priority": "P1"},
    {"id": "TMS", "name": "Treasury Management System", "complexity": "High", "priority": "P1"},
    {"id": "CMS", "name": "Cards Management System", "complexity": "Medium", "priority": "P2"},
    {"id": "PGW", "name": "Payments Gateway", "complexity": "High", "priority": "P1"},
    {"id": "IBP", "name": "Internet Banking Portal", "complexity": "Medium", "priority": "P2"},
    {"id": "MBA", "name": "Mobile Banking App", "complexity": "Medium", "priority": "P2"},
    {"id": "CRM", "name": "Customer Relationship Mgmt", "complexity": "Low", "priority": "P3"},
]

# === INCUMBENT TEAM (12) ===
INCUMBENT_TEAM = [
    {"name": "Rajesh Kumar", "role": "Team Lead / CBS SME", "tz": "India", "apps": ["CBS"]},
    {"name": "Priya Sharma", "role": "Trade Finance SME", "tz": "India", "apps": ["TFM"]},
    {"name": "Amit Patel", "role": "Treasury SME", "tz": "India", "apps": ["TMS"]},
    {"name": "Deepa Nair", "role": "Cards SME", "tz": "India", "apps": ["CMS"]},
    {"name": "Vikram Singh", "role": "Payments SME", "tz": "India", "apps": ["PGW"]},
    {"name": "Sunita Reddy", "role": "Internet Banking SME", "tz": "India", "apps": ["IBP"]},
    {"name": "Arun Menon", "role": "Mobile Banking SME", "tz": "India", "apps": ["MBA"]},
    {"name": "Kavita Joshi", "role": "CRM SME", "tz": "India", "apps": ["CRM"]},
    {"name": "Sanjay Gupta", "role": "DBA / Infrastructure", "tz": "India", "apps": ["CBS", "TMS", "PGW"]},
    {"name": "Meera Iyer", "role": "Testing Lead", "tz": "India", "apps": ["CBS", "TFM", "CMS"]},
    {"name": "Rohit Verma", "role": "L2 Support Analyst", "tz": "UK", "apps": ["CBS", "PGW", "IBP"]},
    {"name": "Anita Das", "role": "Process & Documentation", "tz": "India", "apps": ["ALL"]},
]

# === NEW TEAM (10) ===
NEW_TEAM = [
    {"name": "James Wilson", "role": "Transition Lead", "tz": "UK", "apps": ["ALL"]},
    {"name": "Sarah Chen", "role": "Core Banking Analyst", "tz": "US", "apps": ["CBS"]},
    {"name": "Michael O'Brien", "role": "Trade Finance Analyst", "tz": "UK", "apps": ["TFM"]},
    {"name": "Fatima Al-Rashid", "role": "Treasury Analyst", "tz": "UK", "apps": ["TMS"]},
    {"name": "David Kim", "role": "Cards & Payments Analyst", "tz": "US", "apps": ["CMS", "PGW"]},
    {"name": "Emma Thompson", "role": "Digital Banking Analyst", "tz": "UK", "apps": ["IBP"]},
    {"name": "Carlos Rodriguez", "role": "Mobile & CRM Analyst", "tz": "US", "apps": ["MBA", "CRM"]},
    {"name": "Pradeep Rao", "role": "DBA / Infrastructure", "tz": "India", "apps": ["CBS", "TMS", "PGW"]},
    {"name": "Lisa Wang", "role": "Testing Analyst", "tz": "US", "apps": ["CBS", "TFM", "CMS"]},
    {"name": "Ahmed Hassan", "role": "L2 Support Analyst", "tz": "UK", "apps": ["CBS", "PGW", "IBP"]},
]

# === GOVERNANCE ===
GOVERNANCE_MEETINGS = [
    {"name": "Steering Committee", "freq": "Weekly", "day": "Thursday", "time": "14:00 UK / 18:30 India / 09:00 US ET",
     "attendees": "Program Director, Transition Lead, Account Manager, Customer SPOC"},
    {"name": "Transition Review", "freq": "Bi-weekly", "day": "Tuesday", "time": "10:00 UK / 14:30 India / 05:00 US ET",
     "attendees": "Transition Lead, Incumbent Lead, SMEs, New Team Lead"},
    {"name": "Daily Standup", "freq": "Daily", "day": "Mon-Fri", "time": "09:30 India / 05:00 UK / 00:00 US ET",
     "attendees": "All transition team members"},
    {"name": "Weekly Status Report", "freq": "Weekly", "day": "Friday", "time": "16:00 UK / 20:30 India / 11:00 US ET",
     "attendees": "Transition Lead → Stakeholders (email)"},
    {"name": "Risk Review", "freq": "Weekly", "day": "Wednesday", "time": "11:00 UK / 15:30 India / 06:00 US ET",
     "attendees": "Transition Lead, Risk Owner, PMO"},
]

# === TIME ZONES ===
TIMEZONES = {
    "India": "IST (UTC+5:30)",
    "UK": "BST/GMT (UTC+0/+1)",
    "US": "ET (UTC-5/-4)",
}

# === ENVIRONMENTS ===
ENVIRONMENTS = ["DEV", "SIT", "UAT", "Pre-PROD", "PROD"]

# === ACCESS TYPES ===
ACCESS_TYPES = [
    "VPN Access", "Active Directory", "Email / Distribution Lists",
    "ITSM Tool (ServiceNow)", "Monitoring Tools (Dynatrace/Splunk)",
    "Application Access - Read", "Application Access - Write/Admin",
    "Database Access - Read", "Database Access - Write",
    "CI/CD Pipeline Access", "Source Code Repository",
    "Knowledge Base / Wiki", "Shared Drive / SharePoint",
]

# === STATUS OPTIONS ===
STATUSES = ["Not Started", "In Progress", "Completed", "Delayed", "At Risk", "Blocked", "N/A"]
RAG_STATUSES = ["Green", "Amber", "Red"]
PRIORITY_OPTIONS = ["Critical", "High", "Medium", "Low"]

# === OUTPUT PATHS ===
EXCEL_OUTPUT = "output/excel"
WORD_OUTPUT = "output/word"
RESEARCH_OUTPUT = "output/research"
