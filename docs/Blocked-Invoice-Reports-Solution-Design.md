# Blocked Invoice Reports Automation: Solution Design Document

| Item | Detail |
|---|---|
| Source | Knowledge-transfer (KT) call transcript, Deepak Sharma walking through the Raw Material and TP reports |
| Status | Draft v0.1 |
| Companion | `Blocked-Invoice-Reports-Requirements.md`. References such as FR-xx, NFR-xx, Q-x and "4.3" point to that document. |
| Scope | Packaging, Raw Material and TP reports. The consolidated report is a follow-on item (section 2). |

---

## 1. Solution Design

### 1.1 Approach

Reproduce the manual process as a bot. The existing macros are reused where they work, because they encode the business logic that has been verified by the operators. The bot orchestrates the macros and does the manual parts (file handling, SAP lookups, formulas, pivots). Shennick's view: automation mimics the manual steps, so SAP-bound time stays the same.

The technology is not specified in the transcript. The design below is tool-neutral. Any RPA platform with Excel and SAP GUI support, or a Python stack (for example openpyxl or xlwings with SAP GUI Scripting), can implement it. The choice is open (Q-1).

### 1.2 Logical architecture

```
                 +-----------------------------+
 Scheduler  ---> |        Orchestrator         |  (daily / on demand)
                 +--------------+--------------+
                                |
        for each report in [Packaging, Raw Material, TP]
                                |
   +------------+---------------+----------------+-------------+
   |            |               |                |             |
Input        Macro/Excel     Owner-name      Output         Publish &
Acquisition  Processor       Enrichment      Builder        Notify
   |            |               |                |             |
SharePoint/  Macro workbook  SAP (SQVI,       Create-file    SharePoint
input folder + 5 tabs +      ME23N) +         macro, columns AP Governance
SAP delivery macro run       Stakeholder      pivots, MB51   + email
                             Mapping master   batch check
```

### 1.3 Components

| Component | Responsibility |
|---|---|
| Orchestrator | Schedule, loop over report types, isolate failures, collect run results. |
| Config store | Per-report folder paths, tab names, macro names and order, column mappings, publish path, recipients. |
| Input acquisition | Locate the latest files, download or read from the input folder, validate (FR-04 to FR-08). |
| Excel processor | Prepare the macro workbook, run macros, create the output workbook. |
| SAP connector | Reusable functions: `GetMrpController(material, plant)`, `GetPoOrgData(po)`, `GetRequisitioner(po)`, `GetNextLineMaterial(po)`, `GetBatches(materials, pos)`, `ExtractDelivery(...)`. |
| Enrichment engine | Rule table (4.3) plus Stakeholder Mapping master maintenance. |
| Output builder | Cancelled-item removal, helper and escalation columns, batch validation formatting, pivot and chart refresh. |
| Publisher and notifier | Upload, naming, email, audit log. |

### 1.4 End-to-end flow (per report)

```
Start
 ├─ Resolve config for report type
 ├─ Acquire 5 inputs → validate        ── fail → notify, stop this report
 ├─ Build macro workbook (tabs, date, plant format)
 ├─ Run macros in order                ── fail → notify, stop
 ├─ Blank owners?
 │    └─ yes → apply rule table → update master → re-run lookup
 │             unresolved → exception sheet
 ├─ Run Agreement + Create-file macros
 ├─ (TP) fix "rework" materials
 ├─ Output workbook: remove cancelled, add columns, formulas
 ├─ MB51 batch validation → red-highlight mismatches
 ├─ Update chart dates, repoint and refresh 5 pivots
 ├─ Save and publish to SharePoint
 └─ Notify (status, counts, exception list)
```

### 1.5 Owner-name decision logic

```
for row in Report where OwnerName is blank:
    lookup = Stakeholder master by (Material, Plant)
    if lookup found:                     OwnerName = analyst / MRP controller
    else switch ResponsibleTeam:
        "Two-way PO" | "Contract view":  OwnerName = GSR owner name
        "GSR":                           PurchasingGroup = ME23N(PO).OrgData
                                         OwnerName = master[PurchasingGroup].GSR owner
        "Planning":                      SQVI MRP controller → add to master
        "Indirect PO":                   OwnerName = ME23N(PO).Requisitioner
        "Quality":                       leave blank (no source)
    if still blank:                      write to exception sheet
```

### 1.6 Data and master files

| Artifact | Purpose | Owner |
|---|---|---|
| Source files (5 per report) | Inputs | SAP scheduled jobs / SAP extraction |
| Macro workbooks (3) | Business logic | Deepak |
| Stakeholder Mapping workbook | POC list, purchasing group lookup | Deepak (operator) |
| Output workbook | Published report | Bot |
| Exception sheet | Unresolved owners, batch mismatches | Bot, reviewed by operator |

### 1.7 Error handling

| Condition | Handling |
|---|---|
| Missing or stale input file | Stop that report, notify with the file name and folder. |
| Header mismatch | Stop and notify. |
| Macro error | Stop, save a copy of the workbook state, notify. |
| SAP session or timeout | Retry (configurable), then fail the step and notify. |
| Owner not found | Leave blank, exception sheet (not a failure). |
| Batch mismatch | Red highlight, exception sheet (not a failure). |
| Publish failure | Keep the local file, retry, notify. |

### 1.8 Delivery phases

| Phase | Content |
|---|---|
| 1 | Packaging, then Raw Material, then TP, with manual input folder (FR-06). Test on non-production data. |
| 2 | Automated SharePoint download and SAP delivery extraction. Requires the walkthrough with Mahendra. |
| 3 | Consolidated report (section 2). |


## 2. Follow-on Design: Consolidated Report

See requirements section 7. Add a **Consolidation** step after the three reports complete:

- Append the Report sheet of Packaging, Raw Material and TP into one sheet, after matching headers (same names and sequence).
- Add a `SourceReport` column to preserve the origin of each row (proposal, not stated in the call).
- Check for the same PO carrying different owner names across reports and list conflicts (proposal, not stated in the call).
- Timing: to be discussed with Amit next week.
