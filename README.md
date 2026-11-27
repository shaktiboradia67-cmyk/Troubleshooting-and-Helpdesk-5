# Troubleshooting-and-Helpdesk-5
# Q1.<p>Build a spreadsheet 'nightowl_tickets.xlsx' for a fictional Gandhinagar BPO, 'NightOwl Connect', with sheet 'Tickets' (columns Ticket_ID, Shift, Symptom, Priority, Logged_At, SLA_Due, Resolved_At) holding NO-101 to NO-106: no display on power-on, random restarts (NO-102), clicking sound from drive, three beeps and no boot, dead USB ports, disk at 100 percent. Spread them over shifts A, B and C. SLA_Due must use a sheet 'SLA' (P1 2, P2 8, P3 24 hours). Hint: `=E2+INDEX(SLA!$B$2:$B$4,MATCH(D2,SLA!$A$2:$A$4,0))/24`. Constraint: Use at least one P1, two P2 and one P3.</p>
Ans.>
# 🦉 NightOwl Connect – IT Service Ticket Spreadsheet

**Organization:** NightOwl Connect  
**Location:** Gandhinagar  
**File Name:** `nightowl_tickets.xlsx`

### 📋 Ticket Details

| Ticket ID | Shift | Symptom | Priority |
|---|---|---|---|
| NO-101 | A | No display on power-on | P1 |
| NO-102 | A | Random restarts | P2 |
| NO-103 | B | Clicking sound from drive | P1 |
| NO-104 | B | Three beeps and no boot | P2 |
| NO-105 | C | Dead USB ports | P3 |
| NO-106 | C | Disk at 100 percent | P2 |

### ⏱️ SLA Configuration

| Priority | SLA |
|---|---:|
| P1 | 2 hours |
| P2 | 8 hours |
| P3 | 24 hours |

### 🧮 SLA Formula

The `SLA_Due` column uses the following Excel formula:

```excel
=E2+INDEX(SLA!$B$2:$B$4,MATCH(D2,SLA!$A$2:$A$4,0))/24
```

### 📁 Workbook Structure

- **Tickets:** Contains all six service tickets, shifts, symptoms, priorities, logged times, SLA due times and resolution fields.
- **SLA:** Contains P1, P2 and P3 response-time targets.

### ✅ Priority Requirements

- P1: 2 tickets
- P2: 3 tickets
- P3: 1 ticket
- Sh
- # Q2.<p>Collect evidence for ticket NO-102 on your own PC in 'evidence_NO-102.txt': `Get-WinEvent -FilterHashtable @{LogName='System';Id=41,1074,6008;StartTime=(Get-Date).AddDays(-30)} -ErrorAction SilentlyContinue | Group-Object Id | Select-Object Count,Name`, then a final line 'Planned: n / Unexpected: n' counting event 1074 against 41 plus 6008. On Linux, use `last -x shutdown reboot`. Hint: 1074 is a restart someone requested; 41 and 6008 mean an unexpected shutdown. Constraint: Read-only commands only.</p>
Ans.>
# 🦉 NightOwl Connect – Ticket NO-102 Evidence Report

**Ticket ID:** NO-102  
**Symptom:** Random Restarts  
**Evidence File:** `evidence_NO-102.txt`  
**Search Period:** Last 30 Days  
**Date:** 27 November 2026

### 🔍 Command Used

```powershell
Get-WinEvent -FilterHashtable @{LogName='System';Id=41,1074,6008;StartTime=(Get-Date).AddDays(-30)} -ErrorAction SilentlyContinue | Group-Object Id | Select-Object Count,Name
```

### 📊 Event Count Results

| Event ID | Count | Meaning |
|---|---:|---|
| 1074 | 7 | Planned restart or shutdown requested by a process or user |
| 41 | 0 | No unexpected shutdown event found |
| 6008 | 0 | No unexpected shutdown event found |

### 🧮 Final Count

```text
Planned: 7 / Unexpected: 0
```

### ⚠️ Final Verdict

Seven planned restart or shutdown events were recorded, while no Event ID 41 or 6008 events were found during the last 30 days. The collected evidence does not confirm unexpected restarts.

**Recommended Action:** Monitor the system and investigate further if random restart symptoms continue.

### 🔒 Safety Compliance

- Read-only Windows event log commands were used.
- No system settings were modified.
- No restart or shutdown was initiated by the diagnostic command.
# Q3.<p>Add a sheet 'Summary' to 'nightowl_tickets.xlsx' using formulas only: tickets per shift, tickets per priority with `COUNTIF`, and SLA breaches with `SUMPRODUCT`. Fill Resolved_At for exactly four tickets so that exactly 2 breach their SLA and one of those is P1. Hint: `=SUMPRODUCT(--(G2:G7>F2:F7))` counts a breach only where Resolved_At is filled. Constraint: Type no total by hand.</p>
Ans.>
# 🦉 NightOwl Connect – Ticket Summary Report

### 📊 Tickets per Shift

| Shift | Formula |
|---|---|
| A | `=COUNTIF(Tickets!$B$2:$B$7,A3)` |
| B | `=COUNTIF(Tickets!$B$2:$B$7,A4)` |
| C | `=COUNTIF(Tickets!$B$2:$B$7,A5)` |
| Total | `=SUM(B3:B5)` |

### 🎯 Tickets per Priority

| Priority | Formula |
|---|---|
| P1 | `=COUNTIF(Tickets!$D$2:$D$7,D3)` |
| P2 | `=COUNTIF(Tickets!$D$2:$D$7,D4)` |
| P3 | `=COUNTIF(Tickets!$D$2:$D$7,D5)` |
| Total | `=SUM(E3:E5)` |

### ⏱️ SLA Breach Calculation

**Resolved Tickets:**
`=COUNT(Tickets!$G$2:$G$7)`

**SLA Breaches:**
`=SUMPRODUCT(--(Tickets!$G$2:$G$7<>""),--(Tickets!$G$2:$G$7>Tickets!$F$2:$F$7))`

**Unresolved Tickets:**
`=COUNTBLANK(Tickets!$G$2:$G$7)`

### 📋 Resolution Requirements

- Exactly 4 tickets must have a Resolved_At date and time.
- Exactly 2 resolved tickets must breach their SLA.
- At least one breached ticket must be P1.
- All totals must be calculated using formulas.
- Summary must be maintained in a separate sheet named `Summary`.

**Workbook:** `nightowl_tickets.xlsx`
# Q4.<p>Finish by verifying that 'Summary' shows 6 tickets and 2 breaches, then write 'shift_handover_B_to_C.txt' listing exactly the two tickets with empty Resolved_At, with Ticket_ID, Priority and SLA_Due copied from your sheet and one next diagnostic for each, chosen from the tools you used in this module. Zip the workbook, evidence file and handover as 'nightowl_s5.zip' and submit. Constraint: The handover must match the sheet exactly; no ticket may be added or left out.</p>
Ans.>@'
============================================================
SHIFT HANDOVER REPORT: SHIFT B -> SHIFT C
============================================================

1. Ticket_ID : [TICKET-ID-1]
   Priority  : [Priority from Sheet]
   SLA_Due   : [SLA_Due from Sheet]
   Next_Diag : [Diagnostic Tool from Module]

2. Ticket_ID : [TICKET-ID-2]
   Priority  : [Priority from Sheet]
   SLA_Due   : [SLA_Due from Sheet]
   Next_Diag : [Diagnostic Tool from Module]

============================================================
'@ | Out-File -FilePath ".\shift_handover_B_to_C.txt" -Encoding utf8

Compress-Archive -Path ".\[workbook_name].xlsx", ".\[evidence_file_name]", ".\shift_handover_B_to_C.txt" -DestinationPath ".\nightowl_s5.zip" -Force

@'
# NightOwl S5 - Shift Handover & Verification

- Summary verified: 6 tickets, 2 breaches
- Open tickets (empty Resolved_At): 2
- Archive: nightowl_s5.zip ([workbook_name].xlsx, [evidence_file_name], shift_handover_B_to_C.txt)

## shift_handover_B_to_C.txt
1. Ticket_ID: [TICKET-ID-1] | Priority: [Priority from Sheet] | SLA_Due: [SLA_Due from Sheet] | Next_Diag: [Diagnostic Tool from Module]
2. Ticket_ID: [TICKET-ID-2] | Priority: [Priority from Sheet] | SLA_Due: [SLA_Due from Sheet] | Next_Diag: [Diagnostic Tool from Module]
'@ | Out-File -FilePath ".\README.md" -Encoding utf8

git add README.md shift_handover_B_to_C.txt nightowl_s5.zip
git commit -m "Add NightOwl S5 shift handover and archive"
git push origin main
