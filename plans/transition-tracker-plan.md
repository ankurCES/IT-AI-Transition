# Global Bank IT Transition Tracker Suite

## Goal
Deliver a complete, production-ready set of transition trackers (Excel + Word) that a Transition Manager at a large consulting firm can use directly for a 10-week knowledge transfer from an incumbent vendor (12 resources) to a new support team (10 resources) across India/UK/US time zones.

## Critical files
- scripts/config.py — shared scenario data (apps, teams, phases, dates)
- scripts/styles.py — shared Excel styling utilities (fonts, fills, validations)
- scripts/gen_master_tracker.py — Master Transition Tracker generator
- scripts/gen_kt_assessment.py — KT & Knowledge Assessment generators
- scripts/gen_shadow_raid.py — Shadow/RAID/Governance generators
- scripts/gen_operational_dashboards.py — Operational + Dashboard generators
- scripts/gen_word_docs.py — Word document generators

## Step-by-step

### Story 1: Master Transition Tracker & Schedule
- Generate Master_Transition_Tracker.xlsx with 80+ activities across 3 phases
- Include Milestone Tracker and Phase Summary sheets
- Week 1-10 Gantt-style timeline

### Story 2: KT & Knowledge Assessment Trackers
- Generate KT_Tracker.xlsx (KT Plan, Calendar, App-wise KT, Completion Dashboard)
- Generate Knowledge_Assessment.xlsx (Scores, Learning Plan, Training Completion)

### Story 3: Shadow & Reverse Shadow Trackers
- Generate Shadow_Support_Tracker.xlsx (Shadow Plan, Reverse Shadow, Validation)

### Story 4: RAID Log & Governance Trackers
- Generate RAID_Log.xlsx, Governance_Tracker.xlsx, Action_Tracker.xlsx
- RACI matrix, governance meetings, weekly status report template

### Story 5: Operational & Environment Trackers
- Generate Operational_Trackers.xlsx (Docs, Access, Environment, Onboarding, SME)
- Generate SOP_Runbook_Tracker.xlsx

### Story 6: Dashboards & Checklists
- Generate Transition_Dashboards.xlsx (Health, KT Completion, all checklists)
- Generate Hypercare_Tracker.xlsx (Activities, Metrics, Exit Criteria)

### Story 7: Word Documents
- 8 Word documents: Transition Plan, SOP/Runbook Templates, Governance Deck, Checklists

## Risks
- Excel file size with extensive conditional formatting — mitigated by targeted formatting ranges
- Cross-timezone scheduling complexity — mitigated by explicit TZ labels in all calendar sheets
- Scope creep on sample data — mitigated by realistic but bounded sample rows per tracker
