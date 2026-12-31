# Solution Design Document (SDD)
## Blocked Invoice Reports Automation and R-Block Case Management

| Item | Value |
|---|---|
| Source | `Blocked_Invoice_Requirements_9_Section_BRD.docx` (Draft for business validation) |
| Version | 0.1 Draft |
| Status | For review by Nikhil Chakraborty, Amit Sharma, Deepak Sharma, Sushil Kumar |
| Diagrams | Mermaid (render natively on GitHub) |

---

## 1. Purpose and Summary

This document designs the automation of two connected workstreams from the BRD.

- **Stream A:** Packaging, Raw Material and TP blocked-invoice reports. Today they are built by hand with Excel VBA macros and refreshed about every two weeks.
- **Stream B:** The daily R-block tracker. It covers reconciliation, PO classification, actionability, aging, allocation-ready sheets and consolidation of team updates.

**Design principle:** automate the deterministic, repetitive work. Keep human judgment (allocation, hold-reason diagnosis, follow-up recipient) manual. Every unapproved rule becomes a configurable parameter with a safe default, and every exception is logged instead of failing silently.

### 1.1 Headline outcomes

| Area | AS-IS | TO-BE |
|---|---|---|
| Reports A | About 2-week refresh, many manual steps, 30-40 min SAP delivery extract | Daily or on-demand unattended run; extract automated in Phase 2 |
| R-block B | Manual copy, VLOOKUP, SAP lookup, pivot and trend edits every day | Automated tracker build, classification, actionability and aging |
| Allocation | Manual filtering and diffing against prior file | Auto-appended new actionable cases. Assignee stays manual. |
| Consolidation | About 13-14 team returns merged by hand | Automated merge on VIM Document key |
| Audit | None systematic | Run log, row counts, exception register |

---

## 2. Scope and Automation Classification

### 2.1 Automation scope matrix

| ID | BRD step | Activity | Class | Phase | Notes |
|---|---|---|---|---|---|
| A01-A02 | Locate and collect 5 inputs | Read files from agreed input folder | **Automate** | 1 | Manual drop in phase 1 |
| A02 | Delivery SAP extract | SAP extraction (30-40 min) | **Automate (later)** | 2 | Needs SAP script access. Not confirmed for initial release. |
| A02 | Auto-download from SharePoint | Latest file selection | **Automate (later)** | 2 | Graph API or Power Automate |
| A02 | Input validation | Existence, headers, content, currency | **Automate** | 1 | Rule A-V1 |
| A03-A05 | Load tabs, run date, macros | Tab load, run date, plant numeric, macro sequence | **Automate** | 1 | Reuse existing VBA logic, or reimplement it |
| A06 | Blank Owner Name lookup | SQVI, ME23N lookups, master update | **Automate (assisted)** | 1 | Unresolved stay blank and are logged |
| A07-A09 | Output build | Output file, TP rework fix, cancelled rows, helper and escalation columns | **Automate** | 1 | Column positions to be verified |
| A10 | Batch check | MB51 movement 101 lookup | **Automate** | 1 | Unmatched highlighted red |
| A11 | Pivots | Pivot and chart refresh | **Automate** | 1 | |
| A12 | Publish | Save dated output, log, notify | **Automate** | 1 | |
| B01-B05 | Tracker build | Filter R-block, roll tracker, reconcile, populate | **Automate** | 1 | Key is VIM Document |
| B06 | Classification | PO category by prefix | **Automate** | 1 | Unknown goes to review queue |
| B07 | Delivery dates | EKET delivery dates (SE16N) | **Automate** | 1 | Approved rule needed for missing or multiple lines |
| B08-B09 | Actionability | Actionability, aging, buckets, flags | **Automate** | 1 | Direct rule must be signed off first |
| B10-B11 | Reporting | Pivots and Trends | **Automate** | 1 | |
| B12 | Allocation | Allocation-ready sheet | **Automate** | 1 | Append only newly actionable cases |
| B13 | Assignment | Assign cases to team members | **Manual** | n/a | Out of scope by BRD |
| B14 | Investigation | Investigate hold reason in SAP/VIM | **Manual** | n/a | |
| B14 | Contacts | Candidate contact columns (requester, MRP, quality) | **Conditional automate** | 3 | After mapping sign-off |
| B15 | Follow-up | Follow-up emails | **Manual** (CSS may cover) | n/a | Reminder workflow parked |
| B16 | Consolidation | Consolidate team returns and dashboard | **Automate** | 2 | Needs standard return template |

### 2.2 Out of scope (from BRD)
Prakash's AP backlog extract and tracker; staff assignment and workload balancing; automated root-cause diagnosis; automated follow-up recipient selection; Quality POC lookup without an authoritative mapping; changes to the scheduled SAP source reports.

### 2.3 Phasing

| Phase | Content |
|---|---|
| **1: Core** | Stream A with manual input drop. Stream B daily build (B01-B12). Run log, exception register, notifications. |
| **2: Extended** | SharePoint auto-pickup. SAP Delivery extract automation. Team-return consolidation and dashboard (B16). |
| **3: Conditional** | Contact enrichment (requester, MRP, quality candidates) after mapping approval. CSS integration if confirmed. |

---

## 3. AS-IS Process

### 3.1 AS-IS Stream A: Macro report preparation

```mermaid
flowchart TD
    S([Start: report cycle ~2 weeks]) --> A1[Open SharePoint Direct Procurement folders]
    A1 --> A2[Collect Agreement, Prices, Report files]
    A2 --> A3[Run SAP Delivery extract manually 30-40 min]
    A3 --> A4[Get Previous report from AP Governance]
    A4 --> D1{All 5 inputs available and current?}
    D1 -- No --> W1[Chase / re-download files] --> A2
    D1 -- Yes --> A5[Open macro workbook, delete old tabs, paste 5 tabs]
    A5 --> A6[Update run date, convert plant to numeric]
    A6 --> A7[Run macros in sequence]
    A7 --> D2{Blank Owner Names?}
    D2 -- Yes --> A8[Manual SQVI / ME23N lookups, update stakeholder master]
    A8 --> D3{Owner found?}
    D3 -- No --> A9[Leave blank] --> A10
    D3 -- Yes --> A10[Create output workbook]
    D2 -- No --> A10
    A10 --> D4{Report type = TP?}
    D4 -- Yes --> A11[Fix rework material no. via ME23N]
    D4 -- No --> A12
    A11 --> A12[Remove cancelled rows, add helper and escalation columns]
    A12 --> A13[MB51 mvt 101 export, lookup batch]
    A13 --> D5{Batch matched?}
    D5 -- No --> A14[Highlight red] --> A15
    D5 -- Yes --> A15[Re-point 5 pivots, refresh pivots and charts]
    A15 --> A16[Save dated file in AP Governance folder]
    A16 --> A17[Email stakeholders manually]
    A17 --> E([End])
```

### 3.2 AS-IS Stream B: Daily R-block process

```mermaid
flowchart TD
    S([Start: daily]) --> B1[Receive Prakash AP backlog extract]
    B1 --> B2[Filter Responsibility = Accenture and Payment Block = R]
    B2 --> B3[Copy previous-day tracker to new dated file]
    B3 --> D1{Previous VIM Doc still in R-block?}
    D1 -- No --> B4[Move to Completed, remove from Data]
    D1 -- Yes --> B5[Retain case and history]
    B4 --> D2
    B5 --> D2{Current VIM Doc already in tracker?}
    D2 -- No --> B6[Append new case at bottom of Data]
    D2 -- Yes --> B7[No duplicate]
    B6 --> B8
    B7 --> B8[Populate fields from extract]
    B8 --> B9[Classify PO by prefix 35/45/55/*/41]
    B9 --> D3{Category known?}
    D3 -- No --> B10[Business review] --> D4
    D3 -- Yes --> D4{Multiple PO?}
    D4 -- No --> B11[Manual SE16N EKET lookup, export, VLOOKUP]
    D4 -- Yes --> B12
    B11 --> B12[Compute actionability, aging, accountability]
    B12 --> B13[Genpact tag, USD 5K flag, aging buckets]
    B13 --> B14[Update pivot ranges, refresh, copy Trends manually]
    B14 --> B15[Filter actionable, compare with prior allocation file by hand]
    B15 --> B16[Manager assigns cases manually]
    B16 --> B17[13-14 members investigate SAP/VIM, follow up]
    B17 --> B18[Return EOD sheets by email/Teams]
    B18 --> B19[Consolidate returns manually into master tracker]
    B19 --> E([End])
```

---

## 4. TO-BE Process

### 4.1 TO-BE Stream A: Automated report generation

Legend: **[BOT]** automated, **[HUMAN]** manual, **[EXC]** exception handling.

```mermaid
flowchart TD
    S([Trigger: schedule daily or on-demand]) --> T1[BOT: Resolve run config - report type, month, paths]
    T1 --> T2[BOT: Pick up 5 inputs from input folder. Phase 2: auto-download from SharePoint]
    T2 --> D1{All 5 present, headers valid, file date current?}
    D1 -- No --> X1[EXC: Log, notify owner, stop run] --> Z
    D1 -- Yes --> D1b{Delivery file supplied?}
    D1b -- No, Phase 2 --> T3[BOT: SAP extract Delivery]
    D1b -- Yes --> T4
    T3 --> D1c{Extract OK?}
    D1c -- No --> X1
    D1c -- Yes --> T4[BOT: Load tabs, set run date, plant to numeric]
    T4 --> T5[BOT: Execute macro sequence / equivalent logic]
    T5 --> D2{Blank Owner Names?}
    D2 -- Yes --> T6[BOT: SQVI MRP lookup; ME23N Purch Group for GSR; ME23N Requisitioner for Indirect]
    T6 --> D3{Owner resolved?}
    D3 -- No --> X2[EXC: Leave blank, add to exception register] --> T7
    D3 -- Yes --> T6b[BOT: Update stakeholder master] --> T7
    D2 -- No --> T7[BOT: Create output workbook]
    T7 --> D4{Report type = TP?}
    D4 -- Yes --> T8[BOT: Correct rework material from next valid PO line, ME23N]
    D4 -- No --> T9
    T8 --> T9[BOT: Remove cancelled rows, add helper, escalation, batch columns]
    T9 --> T10[BOT: MB51 mvt 101 export, batch lookup]
    T10 --> D5{Batch matched?}
    D5 -- No --> X3[EXC: Highlight red, count in run log] --> T11
    D5 -- Yes --> T11[BOT: Re-point 5 pivots, refresh pivots and charts, update date headers]
    T11 --> D6{Output validation passed? row counts, pivot totals}
    D6 -- No --> X4[EXC: Quarantine output, alert] --> Z
    D6 -- Yes --> T12[BOT: Save dated file to AP Governance report-type/month folder]
    T12 --> T13[BOT: Write run log, send summary and exception notification]
    T13 --> H1[HUMAN: Review exceptions, update mapping if needed]
    H1 --> Z([End])
```

### 4.2 TO-BE Stream B: Automated daily R-block process

```mermaid
flowchart TD
    S([Trigger: daily after Prakash extract lands]) --> D0{Extract and prior tracker available, headers valid?}
    D0 -- No --> X0[EXC: Alert, stop or retry] --> Z
    D0 -- Yes --> B1[BOT: Filter Responsibility = Accenture AND Payment Block = R]
    B1 --> B2[BOT: Copy prior tracker to dated workbook]
    B2 --> B3[BOT: Reconcile by VIM Document]
    B3 --> D1{Previous case still in R-block?}
    D1 -- No --> B4[BOT: Move to Completed, remove from Data]
    D1 -- Yes --> B5[BOT: Keep case, history and comments]
    B4 --> D2
    B5 --> D2{Current case already active?}
    D2 -- No --> B6[BOT: Append new case, populate extract fields]
    D2 -- Yes --> B7[BOT: Skip, no duplicate]
    B6 --> B8
    B7 --> B8[BOT: Classify PO category via config rules]
    B8 --> D3{Category known?}
    D3 -- No --> X1[EXC: Review queue, treat as non-actionable until resolved] --> D4
    D3 -- Yes --> D4{Multiple PO?}
    D4 -- Yes --> B10
    D4 -- No --> B9[BOT: Normalize PO numbers, SE16N EKET delivery dates in bulk]
    B9 --> D5{Exactly one valid delivery date?}
    D5 -- No --> X2[EXC: Apply approved fallback rule, log] --> B10
    D5 -- Yes --> B10[BOT: Evaluate actionability by category]
    B10 --> D6{Category}
    D6 -- Scheduling --> R1[Actionable, date = posting date, owner = Accenture Ops]
    D6 -- Multiple --> R2[Actionable, date = posting date, owner = CC]
    D6 -- Indirect --> D7{Due date < report date?}
    D6 -- Direct --> D8{Due date < report date AND delivery cutoff met?}
    D7 -- Yes --> R3[Actionable, date = due date, owner = CC]
    D7 -- No --> R5[Non-actionable: date, aging, owner = NA]
    D8 -- Yes --> R4[Actionable, date = MAX due date, delivery - 30d, owner = CC]
    D8 -- No --> R5
    R1 --> B11
    R2 --> B11
    R3 --> B11
    R4 --> B11
    R5 --> B11[BOT: Aging, buckets 0-5 / 6-10 / >10, Genpact tag, USD 5K flag]
    B11 --> B12[BOT: Refresh pivots, update weekly Trends Mon-Fri]
    B12 --> D9{Actionable case newly actionable vs prior allocation file?}
    D9 -- Yes --> B13[BOT: Append to allocation sheet, preserve headers, assignee blank]
    D9 -- No --> B14[BOT: Leave unchanged]
    B13 --> B15
    B14 --> B15[BOT: Publish tracker and allocation file, send run summary]
    B15 --> H1[HUMAN: Assign cases by affiliate, vendor specialty, workload]
    H1 --> H2[HUMAN: Investigate SAP/VIM, set hold reason, pending-with, follow up]
    H2 --> D10{Case released or resolved?}
    D10 -- Yes --> H3[HUMAN: Mark released, return EOD sheet]
    D10 -- No --> H4[HUMAN: Update status and comments, return EOD sheet]
    H3 --> B16
    H4 --> B16[BOT, Phase 2: Consolidate 13-14 returns into master tracker by VIM Document]
    B16 --> D11{Return template valid, key matches?}
    D11 -- No --> X3[EXC: Reject row, notify team member] --> B17
    D11 -- Yes --> B17[BOT: Update master tracker and dashboard]
    B17 --> Z([End])
```

---

## 5. Solution Architecture

### 5.1 Recommended approach

| Option | Pros | Cons | Verdict |
|---|---|---|---|
| A. Keep Excel VBA, add a scheduler | Lowest change; reuses macros | Needs a desktop session; fragile; weak audit | Interim only |
| B. **Python orchestration plus SAP GUI scripting, with Excel handled through a library or COM** | Testable, version-controlled, configurable rules, good logging | Needs build effort; macro logic must be ported or wrapped | **Recommended** |
| C. RPA tool (UiPath or similar) end to end | Familiar for SAP UI steps | Heavy for data transforms; licence cost | Use only for SAP screens if policy requires |

Hybrid (B with optional RPA for SAP steps) is accepted. The tool choice is open and depends on client standards.

### 5.2 Logical components

```mermaid
flowchart LR
    SCH[Scheduler / On-demand trigger] --> ORCH[Orchestrator]
    ORCH --> VAL[Input Validator]
    ORCH --> SAPC[SAP Connector - SQVI, ME23N, MB51, SE16N/EKET]
    ORCH --> TRF[Transform Engine - Stream A and B rules]
    ORCH --> RPT[Report Builder - workbooks, pivots, charts]
    ORCH --> NOT[Notifier - email / Teams]
    CFG[(Config and rule tables)] --> TRF
    MAP[(Stakeholder / Mapping workbook)] --> TRF
    VAULT[(Credential vault)] --> SAPC
    SP[(SharePoint: inputs, AP Governance, trackers)] <--> ORCH
    ORCH --> LOG[(Run log and exception register)]
```

| Component | Responsibility |
|---|---|
| Orchestrator | Sequences steps, retries, run state, idempotency |
| Input Validator | Existence, header and content checks, file-date currency |
| SAP Connector | Bulk lookups. EKET and MB51 run as one batched export, not per-PO. |
| Transform Engine | PO classification, actionability, aging, buckets, flags. Pure functions driven by config. |
| Report Builder | Fills macro workbook or template, re-points pivots, saves dated output |
| Notifier | Success, exception and failure messages |
| Config and rule tables | Categories, cutoffs, thresholds, paths. Editable without code changes. |
| Run log | Timestamp, inputs and outputs, SAP transactions, row counts, failed lookups |

### 5.3 Configurable parameters (for unapproved rules)

| Parameter | Default | BRD open item |
|---|---|---|
| `direct_cutoff_mode` | `MAX(due, delivery-30d)`; 30-day rule | 30 days vs prior calendar month |
| `genpact_cutoff_date` | 10 Aug (year to be set) | Year and ongoing use |
| `usd_flag_threshold` | 5,000. Equal value treated as "No". | Exactly 5,000 undefined |
| `multi_po_markers` | `*`, prefix `41` | Exact source representation |
| `eket_missing_rule` | Flag and treat as non-actionable | Missing EKET data |
| `eket_multi_rule` | Earliest schedule line | Multiple EKET lines |
| `unknown_category_rule` | Review queue, non-actionable | Blank or unknown PO |
| `escalation_columns` | AE/AF/AG | Positions to verify |

Defaults are proposals and need sign-off before go-live.

---

## 6. Detailed Design

### 6.1 Stream A

| Item | Design |
|---|---|
| Inputs | Agreement (monthly), Prices (monthly), Report (regular), Delivery (SAP), Previous (published) |
| Validation | Present, non-empty, expected headers, file date within allowed window; fail fast with a named missing item |
| Owner enrichment | Order of lookup: stakeholder master, then SQVI (Material + Plant), then ME23N (Purchasing Group for GSR, Requisitioner for Indirect). Quality without POC stays blank and is logged. |
| TP rework | Replace rework material with the material of the next valid PO line (ME23N) |
| Batch check | MB51 movement 101 by material and PO. Unmatched cells are red and counted. |
| Pivots | 5 pivots and charts re-pointed to full Report range, refreshed, date headers updated |
| Output | Saved as `AP Governance/<ReportType>/<YYYY-MM>/<name>_<YYYYMMDD>.xlsx` |

### 6.2 Stream B

| Item | Design |
|---|---|
| Case key | VIM Document |
| Reconcile | Set difference between prior active and current filtered extract. Removed go to Completed. New are appended. Existing keep history and comments. |
| PO category | `35` Indirect; `45` Direct; `55` Scheduling; `*`/`41` Multiple; else Unknown |
| Actionability | See Section 4.2 decision logic |
| Aging | Report date minus actionable date. Buckets 0-5, 6-10, >10, Non-actionable. |
| Flags | Genpact historical tag; USD value flag per threshold |
| Trends | Opening, new inflow, R-block removed, closing from AP backlog tracker. Mon-Fri weekly view. |
| Allocation | Compare actionable set with previous allocation file by VIM Document. Append only new cases. Assignee column left blank. |
| Consolidation (Ph 2) | Standard return template. Merge by VIM Document, last-writer-wins on status and comments with change history. |

### 6.3 Exception handling

| Code | Condition | Action |
|---|---|---|
| E01 | Missing or invalid input | Stop, notify, name the file |
| E02 | SAP login or transaction failure | Retry 2 times, then stop and notify |
| E03 | Owner unresolved | Leave blank, log, continue |
| E04 | Batch not found | Highlight red, log, continue |
| E05 | PO category unknown | Review queue, non-actionable |
| E06 | EKET missing or multiple | Apply configured rule, log |
| E07 | Duplicate VIM Document in extract | Keep the first, log the rest |
| E08 | Output validation failure | Quarantine file, notify |
| E09 | Invalid team return | Reject the row, notify the sender |

Runs are idempotent. Re-running the same date overwrites the same dated output and does not duplicate cases.

### 6.4 Data and files

| Artifact | Location | Owner |
|---|---|---|
| Input files | Direct Procurement SharePoint (or agreed drop folder) | Deepak Sharma |
| Published reports | AP Governance SharePoint | Bot |
| Daily tracker, allocation file | On-hold tracker SharePoint | Bot, then business |
| AP backlog extract and tracker | Prakash location (read-only) | Prakash |
| Run log, exception register | Log store or SharePoint list | Bot |
| Config and mappings | Versioned config file plus Stakeholder Mapping workbook | Business and developer |

---

## 7. Security and Compliance

- Least-privilege SAP role limited to SQVI, ME23N, MB51 and SE16N/EKET (display only). Read-only SharePoint access to inputs; write access only to output folders.
- Credentials held in an approved vault. None in macros, scripts or config.
- Development and test use approved sample data and a test SharePoint. No production SAP data without authorization.
- Audit trail per run: timestamps, input and output provenance, SAP transactions, row counts, failed lookups, exceptions.
- Completed and released records and comments are retained. Retention period and privacy requirements are to be confirmed by Business and IT.

## 8. Non-Functional Requirements

| NFR | Target (proposed) |
|---|---|
| Stream B daily run | Under 30 min after inputs available |
| Stream A run (extract provided) | Under 20 min per report type |
| Reliability | Retries on SAP and SharePoint calls; no partial publish |
| Maintainability | Rules in config; unit-tested transforms |
| Observability | Run log and failure alert for every run |

## 9. Testing Strategy

| Level | Coverage |
|---|---|
| Unit | PO classification, actionability per category, aging buckets, USD flag edge (exactly 5,000), Genpact cutoff |
| Integration | SAP lookups on test data, SharePoint read and write |
| Parallel run | Bot output against manual output for the same date, for 5-10 business days per stream |
| UAT | Business sign-off per report type and for the R-block tracker |
| Negative | Missing file, bad headers, duplicate VIM, missing EKET, SAP outage |

## 10. Assumptions, Dependencies, Open Items

**Assumptions:** Phase 1 inputs are placed manually. Existing macro logic is available for review. A service account for SAP can be provisioned.

**Dependencies:** SAP and SharePoint access, test data and test SharePoint (Sushil Kumar), mapping approvals (Amit Sharma, Nikhil Chakraborty), vendor-category confirmation (Manish Kumar Sharma, Angela).

| # | Open item (from BRD) | Owner | Impact |
|---|---|---|---|
| 1 | Exact macro names, order, column positions (AE/AF/AG) | Deepak Sharma | Stream A build |
| 2 | Direct PO date logic (30 days vs prior month) | Amit Sharma | Actionability |
| 3 | Multiple-PO indicator in source | Amit Sharma | Classification |
| 4 | Genpact 10 Aug cutoff year | Nikhil Chakraborty | Tagging |
| 5 | USD exactly 5,000 | Business | Flag |
| 6 | Missing or multiple EKET lines | Amit Sharma | Delivery date |
| 7 | Mapping provenance for contacts | Nikhil Chakraborty | Phase 3 |
| 8 | Dashboard fields | Vaishnavi Acharya | Phase 2 |
| 9 | SharePoint URLs and access (two locations) | Sushil Kumar | All |
| 10 | CSS reminder overlap | Client | Follow-up scope |
| 11 | Retention and privacy policy | Client IT | Go-live |

## 11. Requirements Traceability

| BRD section | Covered in SDD |
|---|---|
| 2 Scope | 2.1, 2.2, 2.3 |
| 4.1 A01-A12 | 3.1, 4.1, 6.1 |
| 4.2 B01-B16 | 3.2, 4.2, 6.2 |
| 5 Business rules | 4.2, 5.3, 6.1, 6.2 |
| 6 Systems | 5.2, 6.4 |
| 7 Pain points | 1.1, 2.1 |
| 8 Goals | 1.1, 2.3 |
| 9 Compliance | 7 |
