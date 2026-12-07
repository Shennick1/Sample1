# Blocked Invoice Reports Automation: Requirements and Solution Design

| Item | Detail |
|---|---|
| Source | Knowledge-transfer (KT) call transcript, Deepak Sharma walking through the Raw Material and TP reports |
| Participants | Shennick Kumar Santhilal (bot developer), Sushil Kumar (reviewer), Manish Kumar Sharma, Nikhil Chakraborty, Deepak Sharma (current report owner), Amit Sharma |
| Status | Draft v0.1, derived from an auto-generated transcript |
| Scope | Packaging, Raw Material and TP (Third-Party Merchandise) reports under Direct Procurement. Consolidated report is a follow-on item. |

> **Reading note.** The transcript is machine generated and contains mis-transcriptions (for example "Block" for the bot, "Pfizer input" for the input files, "first time" for what is probably a macro name). Where the meaning is uncertain, this document says so and lists the point in section 11 (Open Questions). Terms such as "blocked invoice" are inferred from the context ("past due", "invoice rejected", "in block invoices status") and should be confirmed.

---

## 1. Background and Objective

Three recurring Excel reports are produced manually today by running VBA macros against five source files, then enriching and publishing the result. The reports show invoices that are pending or past due, who owns the action, and the root cause.

- **Current state:** manual, with a refresh about once every two weeks. A report takes substantial manual effort. Pulling delivery data from SAP alone takes 30 to 40 minutes.
- **Target state:** a bot (RPA) that produces the three reports on a **daily** basis, mimicking the manual steps. It reports exceptions instead of silently failing.
- **Business driver:** the client wants daily visibility. Source-file refresh frequency may therefore need to change on the client side as well (see section 11).

## 2. Scope

### In scope
1. Automating the end-to-end report build for Packaging, Raw Material and TP.
2. Collecting the five source inputs for each report.
3. Running the existing macro sequence.
4. Filling the missing owner names using the lookup rules.
5. Adding post-macro columns (escalation columns, batch validation).
6. Refreshing pivots and charts and publishing the output.
7. Logging, exception handling and notifications.

### Out of scope for this phase (follow-on)
- **Consolidated report** requested by Amit (section 8). Planned for discussion next week.
- A separate "in-block invoice status" report that Amit and Manish are working on.
- Automating quality-team POC lookup (no source exists; see 5.4).
- Changing how SAP generates the scheduled source reports.

## 3. Stakeholders and Responsibilities

| Person | Role in this effort |
|---|---|
| Shennick Kumar Santhilal | Bot developer. Needs the files, SOP, SAP and SharePoint access, and test data. |
| Sushil Kumar | Solution reviewer. Asked for a new SharePoint to hold sample files. |
| Manish Kumar Sharma | Client-side coordination. Owns the vendor-to-category question and the source-file frequency discussion. |
| Nikhil Chakraborty | Creates the BRD/ES document. Shares the recording and transcript. |
| Deepak Sharma | Current report operator. Provides inputs, SOP and the three macro files. Maintains the stakeholder master file. |
| Amit Sharma | Requester of the consolidated report. |
| Mahendra | Knows how to extract the Delivery data from SAP. Was not available on the call. |

## 4. Current Process (As-Is)

### 4.1 Common flow for all three reports

The steps are identical for Packaging, Raw Material and TP. Only the source folder and the data differ, plus one TP-only rule (step 11).

| # | Step | Detail |
|---|---|---|
| 1 | Open the two SharePoint locations | (a) Source data: **Direct Procurement** with sub-folders `Packaging`, `Raw Material`, `TPM`. (b) Publish location: **AP Governance** module. |
| 2 | Collect 5 source files | See 4.2. |
| 3 | Open the report-type macro workbook | Example: "macro raw material". This is the master/consolidation workbook. |
| 4 | Clear old tabs | Delete all existing data tabs. |
| 5 | Paste the 5 sources as tabs | Copy each source sheet into the macro workbook and rename the tab (see 4.2). |
| 6 | Update the date | On the *data table* sheet, set the date to today. |
| 7 | Prepare the Report tab | Convert the *plant* column to number format. |
| 8 | Run the macros in order | Procurement files → Expected date and price → Exclusion → Agreement → (the macro heard as "first time") → Create files. Confirm exact names (Q-3). The transcript also notes that after the first macro there is no further manual activity before the owner-name step. |
| 9 | Fill blank owner names | Rules in 4.3. |
| 10 | Create output workbook | Run *Create new file* macro. It produces a new workbook ("Book1"). The macro workbook is then closed. |
| 11 | **TP only:** handle "rework" material | If the material number is `rework`, open the PO in ME23N and take the material number from the next line item that has a real number (for example line 20 if line 10 is rework). Paste it into the material column (column O of the Report sheet). Has not been seen in Packaging. |
| 12 | Post-processing in output | Remove cancelled items; add numeric and escalation columns; add batch validation. See 4.4. |
| 13 | Refresh pivots and charts | See 4.5. |
| 14 | Publish | Save to the AP Governance SharePoint, in the report-type and month folder. |

### 4.2 Source files (per report)

| Tab name in macro workbook | Source | How obtained |
|---|---|---|
| `Agreement` | Agreements report | Auto-generated into the `agreements` folder, month sub-folder. Latest file is used. |
| `Prices` | Price report | Auto-generated into the `price` folder, month sub-folder. |
| `Report` | "Regular" file, the main report | Auto-generated into the `regular` folder (name per transcript: "regular files"). |
| `Delivery` | Delivery data | **Extracted manually from SAP, 30 to 40 minutes** (SAP is slow on large data). Mahendra knows the procedure. Not auto-generated. |
| `Previous` | Previously published report | AP Governance SharePoint, report-type folder, current month folder, last published file. |

The auto-generated files appear to come from scheduled SAP jobs (Manish's assumption, not confirmed). The folders hold current and past files, so the bot must select the **latest file, or the file for the run date**.

A vendor list that separates Raw Material vendors from Packaging vendors **does not exist** with Deepak. Classification works only through the folder the file is saved in. Manish will check again with the client contact (Angela).

### 4.3 Owner-name fill rules

After the macros run, some rows have a blank **Owner Name** on the Report sheet. The rows are looked up as follows (decision by *Responsible Team*):

| Responsible team | Action |
|---|---|
| Any team | First, look up Material + Plant in SAP (**SQVI**, MRP controller table). Export to Excel. Paste material, plant, MRP controller and analyst name into the **Stakeholder Mapping** file, sheet *Quantity Variance POC list* (columns: material, plant code, concatenate, plant name, MRP controller, analyst name). The macro then picks the owner from this master. |
| Two-way PO view / Contract view | Copy the **GSR owner name** into the Owner Name column. (The call says the source is GRC. Confirm: Q-5.) |
| **GSR**, name not in report | Open the PO in **ME23N** → *Organization data* tab → copy **Purchasing Group**. Add Purchasing Group and GSR owner name to the *Purchasing group lookup* tab of the Stakeholder Mapping file. Re-run the lookup. |
| **Planning** | Use the SQVI MRP controller result (above). Where needed, ME23N. |
| **Indirect PO** | Open the PO in ME23N and take the **Requisitioner** name (item details, or the text/requester fields). |
| **Quality** | No POC source exists. **Leave blank.** Plants 1670 and 5400 are not in the Quality POC list. A user on the client side would have to be asked, which is manual and out of scope. |
| Not found in any source | Leave blank. No comment is required. |

The stakeholder master file is maintained by the operator. Each run, blank owners are checked and the master is updated. The bot therefore needs a **maintained master file** plus an exception list of rows that remain blank.

### 4.4 Post-macro enrichment in the output workbook

1. Remove rows flagged as cancelled (Exclusion column on the Report tab).
2. Add and convert a helper column to numbers (details not stated; Q-6).
3. Rename or add the three escalation columns: **GSR escalation**, **Planning escalation**, **Quality escalation**. Shennick noted column positions as AE, AF and AG respectively. This was said aloud and should be verified against the template.
4. Add two columns: **Batch validation** and a second column heard as "block tie" (probably *Block Time* or similar; Q-7).
5. **Batch validation** procedure:
   - SAP **MB51**, movement type **101** (goods receipt), with the report's material numbers and PO numbers.
   - Use the operator's saved layout, then export to Excel.
   - `VLOOKUP` on material number, taking the batch column (column 14), into the output.
   - Normally every item matches. Deepak is unsure of the exact business purpose (most likely: "has the batch been delivered").
   - **Bot rule agreed:** if a lookup fails, highlight the cell red and flag it for follow-up.
6. Paste the formulas for the new columns for all rows. (Shennick advised keeping these formulas in a notepad.)

### 4.5 Pivots and charts

- Update chart headers with the current date.
- The following pivots must have their **source changed to the full Report sheet data**, then be refreshed:
  1. First-time report pivot (name per transcript, verify; Q-3)
  2. TD
  3. VIP vendors
  4. Weekly vendors
  5. Weekly report
- Main pivot layout: filter *Past Due*, rows *Task Assigned To* and *Root Cause*, values *Invoice count* and *Sum of invoice total*. Example outcome from the call: nine items pending with Accounts Payable, with root causes such as incorrect supplier invoice pricing and an invoice rejected for quality failure.

### 4.6 Differences between the three reports

| Aspect | Packaging | Raw Material | TP |
|---|---|---|---|
| Source folder | `Packaging` | `Raw Material` | `TPM` |
| Data type | Packaging materials | Raw materials | Third-party merchandise |
| Steps | Same | Same | Same, plus the **rework** material rule |
| Owner-name logic | Same | Same | Same |

Deepak and Shennick confirmed that there is **no other difference** between the three reports.

## 5. Functional Requirements

### 5.1 Orchestration

| ID | Requirement |
|---|---|
| FR-01 | The bot shall run on a daily schedule and also be runnable on demand (Sushil: "run anytime whenever you want"). |
| FR-02 | The bot shall process three report types, Packaging, Raw Material and TP, with one parameterised workflow and a configuration entry per report type. |
| FR-03 | Each run shall be uniquely identified, with a run log per report type. |

### 5.2 Input acquisition

| ID | Requirement |
|---|---|
| FR-04 | For each report, the bot shall obtain Agreements, Prices, Report (regular) and Previously Published files, and the Delivery data. |
| FR-05 | The bot shall select the **latest file**, or the one for the run date, in each folder and month sub-folder. |
| FR-06 | **Phase 1 input mode:** the bot reads the inputs from a designated input folder or SharePoint, populated manually. Rationale: it avoids waiting for SharePoint and SAP access, and speeds up the build (Shennick's proposal). |
| FR-07 | **Later mode:** the bot downloads the source files from SharePoint and extracts Delivery data from SAP itself. Deepak confirmed a bot can do this. Expect the same 30 to 40 minutes. |
| FR-08 | The bot shall validate that all five inputs exist, are non-empty, and have the expected headers before processing, and shall stop with a notification if not. |

### 5.3 Macro workbook processing

| ID | Requirement |
|---|---|
| FR-09 | Clear old tabs, paste the five sources and rename the tabs (`Agreement`, `Prices`, `Report`, `Delivery`, `Previous`). |
| FR-10 | Set the run date on the data table sheet. |
| FR-11 | Convert the plant column on Report to number format. |
| FR-12 | Run the existing macros in the defined order and verify each finished without error. |

### 5.4 Owner-name enrichment

| ID | Requirement |
|---|---|
| FR-13 | Identify rows where Owner Name is blank after the macros. |
| FR-14 | Apply the rules in 4.3 per Responsible Team, with SAP lookups (SQVI MRP controller table, ME23N). |
| FR-15 | Update the Stakeholder Mapping master (POC list, purchasing group lookup) and re-run the lookup. |
| FR-16 | Rows that remain unresolved shall be left blank, listed in an exception sheet, and reported. Quality-team rows are expected here. |

### 5.5 Output build

| ID | Requirement |
|---|---|
| FR-17 | Run the *Create new file* macro and open the generated workbook. |
| FR-18 | Remove cancelled items. |
| FR-19 | Add the escalation columns (GSR, Planning, Quality) and the other helper columns, with formulas, for all rows. |
| FR-20 | Run the batch validation via SAP MB51 (movement type 101), VLOOKUP the batch, and **highlight mismatches in red**. |
| FR-21 | **TP only:** if the material number is `rework`, take the material from the next line item on the PO (ME23N). |
| FR-22 | Update chart header dates and repoint and refresh all five pivots. |
| FR-23 | Save the output to the AP Governance SharePoint under the report-type and month folder, with the agreed naming convention. |

### 5.6 Notifications and logging

| ID | Requirement |
|---|---|
| FR-24 | Send a completion email per run with the run status, row counts, blank-owner count, batch mismatch count and a link to the output. |
| FR-25 | Send a failure email with the failing step and the error. |
| FR-26 | Keep an audit log of each step with timestamps and the SAP transactions used. |

## 6. Non-Functional Requirements

| ID | Requirement |
|---|---|
| NFR-01 | **Performance:** excluding SAP delivery extraction (30 to 40 min), the bot should aim for a short run. Collecting files manually takes about 3 to 5 minutes by hand. The SAP extraction time is a floor and is not reducible by the bot. |
| NFR-02 | **Reliability:** retry transient SAP and SharePoint failures. A failed report shall not block the other two. |
| NFR-03 | **Security:** credentials in a vault, not in code or files. Least-privilege, read-only SAP access (SQVI, ME23N, MB51). Production SAP is not used for development testing. |
| NFR-04 | **Testability:** a test dataset and test SharePoint are required. |
| NFR-05 | **Maintainability:** all folder paths, tab names, column positions, macro names and the run schedule shall be configuration, not hard-coded. |
| NFR-06 | **Traceability:** keep inputs and outputs per run for audit. |
| NFR-07 | **Documentation:** SOP, run book and process definition. The call was recorded and Copilot transcription was enabled for this purpose. |

## 7. Solution Design

### 7.1 Approach

Reproduce the manual process as a bot. The existing macros are reused where they work, because they encode the business logic that has been verified by the operators. The bot orchestrates the macros and does the manual parts (file handling, SAP lookups, formulas, pivots). Shennick's view: automation mimics the manual steps, so SAP-bound time stays the same.

The technology is not specified in the transcript. The design below is tool-neutral. Any RPA platform with Excel and SAP GUI support, or a Python stack (for example openpyxl or xlwings with SAP GUI Scripting), can implement it. The choice is open (Q-1).

### 7.2 Logical architecture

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

### 7.3 Components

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

### 7.4 End-to-end flow (per report)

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

### 7.5 Owner-name decision logic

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

### 7.6 Data and master files

| Artifact | Purpose | Owner |
|---|---|---|
| Source files (5 per report) | Inputs | SAP scheduled jobs / SAP extraction |
| Macro workbooks (3) | Business logic | Deepak |
| Stakeholder Mapping workbook | POC list, purchasing group lookup | Deepak (operator) |
| Output workbook | Published report | Bot |
| Exception sheet | Unresolved owners, batch mismatches | Bot, reviewed by operator |

### 7.7 Error handling

| Condition | Handling |
|---|---|
| Missing or stale input file | Stop that report, notify with the file name and folder. |
| Header mismatch | Stop and notify. |
| Macro error | Stop, save a copy of the workbook state, notify. |
| SAP session or timeout | Retry (configurable), then fail the step and notify. |
| Owner not found | Leave blank, exception sheet (not a failure). |
| Batch mismatch | Red highlight, exception sheet (not a failure). |
| Publish failure | Keep the local file, retry, notify. |

### 7.8 Delivery phases

| Phase | Content |
|---|---|
| 1 | Packaging, then Raw Material, then TP, with manual input folder (FR-06). Test on non-production data. |
| 2 | Automated SharePoint download and SAP delivery extraction. Requires the walkthrough with Mahendra. |
| 3 | Consolidated report (section 8). |

## 8. Follow-on Requirement: Consolidated Report

Requested by Amit. To be discussed next week with Amit and his partner. As captured:

- Combine the **Report** sheet from the three outputs (Packaging, Raw Material, TP) into a single sheet, stacked one after another.
- Headers must be the same and in the same sequence; the bot matches headers before appending.
- Purpose: the same PO can show different owner names (GSR, Planning, and so on) across the three files. A single view lets the team confirm which name is correct for a PO, instead of checking each file.
- Format agreed in the call: one consolidated file, with the report data in one sheet; the other sheets are kept separately (Shennick's reading was 15 sheets across three files).
- Amit has another reporting need (in-block invoice status). Details to follow.

Design implication: add a **Consolidation** step after the three reports complete, with a `SourceReport` column to preserve the origin of each row, and a duplicate-PO owner-conflict check. Both are design proposals and are not stated in the call.

## 9. Dependencies, Access and Assumptions

### Needed by the developer

| Item | Status / owner |
|---|---|
| Five input files for each report, three macro workbooks, three output files, SOP | Deepak to share after fixing his storage issue. Sushil asked for a **new SharePoint** to hold them, shared with Shennick and Sushil. Do not use live files yet. |
| SharePoint access (source and AP Governance) | Not yet granted. Raise a request. |
| SAP access (SQVI, ME23N, MB51) | Shennick to check. |
| **Test data** for internal testing without touching production | To be requested from the client team. |
| Recording and transcript of the call | Nikhil to share. Shennick has also asked for access to the ES document, to be shared after this session. |
| Delivery-data extraction walkthrough | Session with Mahendra, possibly in a later call. |
| BRD / ES document | Nikhil to create. |

### Assumptions
- All three reports use identical steps (confirmed on the call), except the TP rework rule.
- Source folders keep the same structure and naming each month.
- The macros are stable and can be run unattended.
- Report-type classification is by source folder, not vendor.

## 10. Risks

| Risk | Impact | Mitigation |
|---|---|---|
| Delivery data extraction takes 30 to 40 minutes and relies on one person's knowledge | Slows the daily run, and creates a key-person risk | Walkthrough with Mahendra. Run the extraction early in the schedule. Phase 1 uses manual input. |
| Source files refresh only about every two weeks | Daily report would show stale data | Client to confirm and, if needed, change the source job frequency. |
| No vendor list for Raw Material versus Packaging | Misclassification if folder conventions change | Rely on the folder and confirm with the client (Q-4). |
| Quality POC data does not exist | Some owner names remain blank | Accept blanks, or have the client provide a quality mapping later. |
| Stakeholder master needs manual upkeep | Bot output degrades over time | Define an owner and a refresh process. Report unresolved rows each run. |
| No SharePoint or SAP access yet, and no test data | Blocks development and testing | Escalate the access requests. Start with the manual input folder. |
| Deepak's laptop storage issue | Delays handing over files | Free space and share files now; use the new SharePoint. |
| Transcript errors | Wrong steps built | Walk the SOP with Deepak before build and confirm section 11. |

## 11. Open Questions

| # | Question | Who |
|---|---|---|
| Q-1 | Which automation platform and language will be used for the bot? | Shennick, Sushil |
| Q-2 | What are the exact schedule, run time and SLA for the daily run? | Manish, client |
| Q-3 | Exact macro names and order (the transcript says "procurement files, expected date and price, exclusion and agreement, first time, create files") and the exact name of the first pivot ("first time on report"). | Deepak |
| Q-4 | Can the client supply a vendor-to-category list (Raw Material versus Packaging)? | Manish with Angela |
| Q-5 | For Contract view and Two-way PO view, is the GSR owner name taken from the GRC system or from the report? | Deepak |
| Q-6 | Which helper column is added and converted to numbers in step 4.4 (2)? | Deepak |
| Q-7 | What is the second added column ("block tie")? What is the business meaning of the batch validation, and what action follows a mismatch beyond the red highlight? | Deepak, Nikhil |
| Q-8 | Escalation columns: confirm AE, AF and AG positions and names. | Deepak |
| Q-9 | Output file naming convention and publish folder structure. | Deepak |
| Q-10 | Does the client agree to change the frequency of the source reports to daily? Previously a request or invoice email process was used; is it still needed? | Manish with Amit and the client |
| Q-11 | Who maintains the Stakeholder Mapping master after go-live? | Client, Deepak |
| Q-12 | Can the delivery extraction be made faster (variants, filters, background job)? | Mahendra session |

## 12. Action Items

| Owner | Action |
|---|---|
| Deepak | Free storage, then share the five source files per report, the three macros, the three output files and the SOP via the new SharePoint. |
| Sushil / Deepak | Create the new SharePoint folder and share it with Shennick and Sushil. |
| Nikhil | Share the recording and transcript. Update and share the ES. Create the BRD. |
| Shennick | Raise the SharePoint access request. Check SAP access. Request test data. |
| Manish | Re-check the vendor list with the client. Raise the source-frequency question. |
| Manish / Nikhil | Schedule the Amit session next week for the consolidated report and related activities. |
| Team | Schedule the delivery-data walkthrough with Mahendra. |

---

*Prepared from the call transcript. Items marked as inferred or open need confirmation before build.*
