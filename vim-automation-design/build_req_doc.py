from docxlib import Doc

d = Doc()
TBC = 'TBC'

# ------------------------------------------------------------------ cover
d.p('', space_after=1800)
d.p('VIM On-Hold Invoice Management Automation', 'Title')
d.p('Business and Functional Requirements Document', size=16, color='2E75B6', bold=True, space_after=400)
d.p('Companion to: VIM_Automation_Solution_Design.pptx (automation solution design flow diagrams)', italic=True, color='595959')
d.p('Status: Draft for review', italic=True, color='595959', space_after=600)
d.table([
    ['Item', 'Detail'],
    ['Document version', '0.1 (Draft)'],
    ['Date', '07-Dec-2026'],
    ['Process', 'SAP VIM on-hold invoice extract, tracking, follow-up, resolution and reporting'],
    ['Applications', 'SAP GUI (VIM Workplace / VIM Analytics, ME23N), Microsoft Excel, Microsoft Outlook, shared drive'],
    ['Prepared by', TBC],
    ['Process owner', TBC],
], [2.2, 6], shade_first_col=True, size=10)

d.h2('Revision history')
d.table([['Version', 'Date', 'Author', 'Change'],
         ['0.1', '07-Dec-2026', TBC, 'Initial draft based on the 30 documented manual steps']],
        [1, 1.4, 2, 5], size=10)

d.h2('Approvals')
d.table([['Role', 'Name', 'Signature / date'],
         ['Process owner (AP / P2P)', '', ''],
         ['Business SME', '', ''],
         ['Automation solution architect', '', ''],
         ['IT security / SAP basis', '', '']],
        [3, 3, 3], size=10)

# ------------------------------------------------------------------ 1 Introduction
d.h1('1. Introduction', new_page=True)
d.h2('1.1 Purpose')
d.p('This document defines the business and functional requirements for automating the management of SAP VIM invoices '
    'with document status On Hold. It covers the daily extract from SAP, preparation of the master tracker, allocation to users, '
    'investigation support, email follow-up and escalation, resolution in VIM, closure, and reporting.')
d.p('The process flows, decision points and exception paths referenced here are drawn in the companion presentation '
    'VIM_Automation_Solution_Design.pptx. Phase numbers (P1 to P10) are the same in both documents.')

d.h2('1.2 Business objectives')
d.bullets([
    'Remove manual effort from the daily SAP export, Excel cleansing, lookups, tagging and ageing.',
    'Allocate new cases consistently by region, company code, workload and leave.',
    'Send first emails, reminders and escalations on fixed, rule-based timelines so no case is missed.',
    'Keep the tracker current by matching replies to cases automatically.',
    'Close cases as soon as the VIM document is posted.',
    'Produce reconciled management reports, leadership slides and a productivity sheet without manual consolidation.',
])

d.h2('1.3 Scope')
d.table([
    ['In scope', 'Out of scope'],
    ['Company codes listed in the configuration sheet\n'
     'VIM documents with status On Hold\n'
     'Daily extract, cleansing, enrichment, tagging and ageing\n'
     'Allocation and per-user tracker distribution\n'
     'Investigation support (invoice image, PO, GR, contacts)\n'
     'First email, follow-up, escalation and reply matching\n'
     'Route / approve / release actions in VIM within the authority matrix\n'
     'Consolidation, pivots, stakeholder report, leadership slides, productivity sheet\n'
     'Replies to invoice status queries',
     'Invoices in other VIM statuses (for example Parked, Rejected)\n'
     'Creating or changing purchase orders, goods receipts or vendor master data\n'
     'Payment runs and payment release\n'
     'Approvals outside the authority matrix\n'
     'Changes to VIM workflow configuration in SAP\n'
     'Vendor portal communication']], [1, 1], size=10)

d.h2('1.4 Definitions')
d.table([
    ['Term', 'Meaning'],
    ['VIM', 'OpenText Vendor Invoice Management for SAP'],
    ['On Hold', 'VIM document status for invoices blocked pending information or action'],
    ['Master tracker', 'Daily consolidated Excel file of all on-hold cases with tags, ageing, allocation and follow-up history'],
    ['User tracker', 'Excel file containing only the cases allocated to one user'],
    ['Case', 'One VIM document (one row in the tracker), keyed by VIM Document #'],
    ['New / Still open / Cleared', 'Case tags from comparing today\'s extract with yesterday\'s master (see BR-08)'],
    ['Ageing bucket', 'Days-past-due range: 0-30, 31-60, 61-90, 91-120, 120+'],
    ['KTLO', 'Keep the lights on. Flag for invoices that support business-critical running services'],
    ['GR', 'Goods receipt posted against the PO'],
    ['Working day', 'Monday to Friday excluding holidays in the configured holiday calendar'],
    ['Bot', 'The automation (unattended or attended) that performs the automated steps'],
], [2, 6], shade_first_col=True)

# ------------------------------------------------------------------ 2 AS-IS
d.h1('2. Current process (AS-IS)', new_page=True)
d.p('The table lists the 30 manual steps as documented, numbered in the order given. "Phase" maps each step to the TO-BE design.')
asis = [
    (1, 'P1', 'Open SAP GUI, log in with credentials, open VIM Workplace / VIM Analytics (/OPT/VIM_ANALYTICS)', 'SAP'),
    (2, 'P1', 'Select company codes, filter document status = On Hold, select layout with required columns, execute', 'SAP'),
    (3, 'P1', 'Export to spreadsheet; save file to shared drive with date in file name', 'SAP, shared drive'),
    (4, 'P2', 'Remove duplicates and posted documents; format dates and amounts; add Region and Affiliate by VLOOKUP on company code; add Invoice Type and KTLO flags', 'Excel'),
    (5, 'P3', 'VLOOKUP VIM Document # against yesterday\'s master; tag New / Still open / Cleared; carry forward comments and follow-up dates for open cases', 'Excel'),
    (6, 'P3', 'Calculate days from due date; assign ageing bucket; highlight cases moving to a higher bucket', 'Excel'),
    (7, 'P4', 'Filter new cases; split by region, company code and workload; fill Allocated to; rebalance when a user is on leave', 'Excel'),
    (8, 'P4', 'Filter master by user; save one Excel file per user; email each user their tracker', 'Excel, Outlook'),
    (9, 'P4', 'User opens received file, copies new cases into own tracker, re-applies formats and filters', 'Excel'),
    (10, 'P5', 'Open VIM document, view invoice image, check vendor, amount, currency and PO reference', 'SAP VIM'),
    (11, 'P5', 'Open PO in ME23N; check PO history for GR and remaining balance; confirm actual hold reason', 'SAP ME23N'),
    (12, 'P5', 'Find requester / buyer on PO; search Outlook address book for email; find requester\'s manager', 'SAP, Outlook'),
    (13, 'P5', 'Type hold reason, description, pending with, contact names and emails into tracker', 'Excel'),
    (14, 'P6', 'Create email from memory or old mail; attach invoice image; add requester and manager; send from personal mailbox', 'Outlook'),
    (15, 'P6', 'Set Email Sent = Yes; type 1st email date', 'Excel'),
    (16, 'P6', 'Search personal / group mailbox by invoice # or vendor; read reply; match to tracker case', 'Outlook, Excel'),
    (17, 'P7', 'Filter tracker for 1st email older than 3 working days with no resolution; sort by ageing', 'Excel'),
    (18, 'P7', 'Find original email in Sent Items; forward with reminder verbiage; send', 'Outlook'),
    (19, 'P7', 'Update tracker with 2nd follow-up date and Resolution after 1st follow-up = No', 'Excel'),
    (20, 'P7', 'Confirm manager / escalation contact; draft escalation email with history; send; log escalation date', 'Outlook, Excel'),
    (21, 'P7', 'Read response; set Resolution received Yes / No; add comments', 'Outlook, Excel'),
    (22, 'P8', 'Apply correction as per response; route / approve / release hold in VIM; add VIM comments', 'SAP VIM'),
    (23, 'P8', 'Check document status is posted; set case Status = Closed', 'SAP VIM, Excel'),
    (24, 'P9', 'Email users for latest tracker; wait for files; save to shared folder', 'Outlook, shared drive'),
    (25, 'P9', 'Copy each user\'s tracker into master; fix column and format differences; remove duplicates', 'Excel'),
    (26, 'P9', 'Refresh / rebuild pivot tables; check totals against SAP extract', 'Excel'),
    (27, 'P9', 'Copy pivots into email / report template; add commentary; send to stakeholders', 'Excel, Outlook'),
    (28, 'P9', 'Build ageing trend, top vendors and escalations; prepare slides; share with leadership', 'Excel, PowerPoint'),
    (29, 'P10', 'Count cases worked, follow-ups sent and closures per user; prepare productivity sheet', 'Excel'),
    (30, 'P10', 'Search trackers and mailbox for invoice status; reply to requester / vendor / stakeholder', 'Excel, Outlook'),
]
d.table([['#', 'Phase', 'Manual step', 'Application']] + [[str(a), b, c, e] for a, b, c, e in asis],
        [0.5, 0.7, 6, 1.8], size=9)

d.h2('2.1 Pain points')
d.bullets([
    'Repeated daily SAP export and Excel preparation before any case work can start.',
    'Lookups, tagging and ageing are done by hand with VLOOKUP, so errors and missed cases are possible.',
    'Email wording depends on memory or old mails, and emails go from personal mailboxes, so history is scattered.',
    'Follow-up timing depends on each user filtering their own tracker.',
    'Consolidation needs every user to send a file and someone to fix format differences manually.',
    'Status queries need a manual search across trackers and mailboxes.',
])

# ------------------------------------------------------------------ 3 TO-BE
d.h1('3. Proposed process (TO-BE) overview', new_page=True)
d.table([
    ['Phase', 'Name', 'Req. steps', 'Mode', 'Trigger'],
    ['P1', 'SAP VIM extract', '1-3', 'Bot', 'Daily schedule (default 07:00)'],
    ['P2', 'Data cleansing and enrichment', '4', 'Bot', 'P1 complete'],
    ['P3', 'Compare with master, tag and age', '5-6', 'Bot', 'P2 complete'],
    ['P4', 'Allocation and tracker distribution', '7-9', 'Bot + user', 'P3 complete'],
    ['P5', 'Case investigation and contact lookup', '10-13', 'Bot-assisted user', 'Case allocated'],
    ['P6', 'First email and reply matching', '14-16', 'Bot', 'Tracker fields complete; daily mailbox scan'],
    ['P7', 'Follow-up and escalation', '17-21', 'Bot', 'Daily, working days only'],
    ['P8', 'Apply correction in VIM and close', '22-23', 'Bot + user', 'Resolution received = Yes'],
    ['P9', 'Consolidation and reporting', '24-28', 'Bot + reviewer', 'Weekly schedule (day TBC)'],
    ['P10', 'Productivity and status queries', '29-30', 'Bot + user', 'Week / month end; incoming query email'],
], [0.7, 3, 1, 1.6, 2.7], size=9.5)
d.p('Each phase has its own decision flow in the companion presentation. Every decision has a defined Yes and No path, '
    'and every exception either retries, falls back to a default with a flag, or goes to a person through the exception queue.')

# ------------------------------------------------------------------ 4 Functional requirements
d.h1('4. Functional requirements', new_page=True)
d.p('Priority: M = Must have, S = Should have, C = Could have. Acceptance criteria are used for UAT.')

FR = {
 'P1 SAP VIM extract': [
  ('FR-01', 'The bot shall start on the configured schedule and log the run start time.', 'Run log shows a start entry for every scheduled run.', 'M'),
  ('FR-02', 'The bot shall log in to SAP GUI with credentials read from the credential vault.', 'No credentials appear in scripts, config files or logs.', 'M'),
  ('FR-03', 'If login fails, the bot shall retry up to 3 times, then alert the SAP admin and process owner and stop the run.', 'A forced login failure produces 3 retries and one alert email.', 'M'),
  ('FR-04', 'The bot shall open /OPT/VIM_ANALYTICS. If the screen does not open or access is denied, it shall alert and stop.', 'Missing authorisation produces an alert naming the transaction.', 'M'),
  ('FR-05', 'The bot shall select the company codes from the configuration sheet and filter Document Status = On Hold.', 'Extract contains only configured company codes and On Hold status.', 'M'),
  ('FR-06', 'The bot shall select the configured layout. If the layout is missing, it shall use the default layout, map columns, and alert the owner.', 'Missing layout run completes with an alert and correct columns.', 'M'),
  ('FR-07', 'If no records are returned, the bot shall log "no on-hold items", notify the owner and end the run.', 'Zero-record run ends cleanly with a notification.', 'M'),
  ('FR-08', 'The bot shall export to spreadsheet and save as VIM_OnHold_YYYYMMDD.xlsx in the configured shared folder.', 'File exists with the run date in the name.', 'M'),
  ('FR-09', 'The bot shall check that the saved row count equals the SAP result count; on failure it shall retry the save 3 times and alert.', 'Run log records both counts and they match.', 'M'),
 ],
 'P2 Data cleansing and enrichment': [
  ('FR-10', 'The bot shall check that the extract headers match the template; if not, it shall alert and stop.', 'Renamed column causes a stop with an alert listing the difference.', 'M'),
  ('FR-11', 'The bot shall remove duplicate rows by VIM Document # (BR-03).', 'No VIM Document # appears twice.', 'M'),
  ('FR-12', 'The bot shall remove documents with status Posted (BR-04).', 'No posted documents remain.', 'M'),
  ('FR-13', 'The bot shall format dates and amounts (BR-05).', 'All date and amount columns use the agreed formats.', 'M'),
  ('FR-14', 'The bot shall add Region and Affiliate from the company code mapping; unmapped codes get "Unmapped" and the mapping owner is emailed (BR-06).', 'Every row has a Region; unmapped codes are listed in the email.', 'M'),
  ('FR-15', 'The bot shall add Invoice Type and KTLO flag (BR-07); rows not matching a rule get "Other" and a review flag.', 'Every row has both fields filled.', 'M'),
 ],
 'P3 Compare, tag and age': [
  ('FR-16', 'The bot shall load the most recent previous master. If none exists, it shall tag all cases New and alert.', 'First run tags every case New.', 'M'),
  ('FR-17', 'The bot shall tag each case New, Still open or Cleared (BR-08).', 'Tags match a manual comparison on a test sample.', 'M'),
  ('FR-18', 'For Still open cases, the bot shall carry forward allocation, comments, follow-up dates and all follow-up fields (BR-09).', 'No user-entered field is lost between days.', 'M'),
  ('FR-19', 'The bot shall calculate days past due and assign the ageing bucket (BR-10, BR-11). Invalid due dates get 0 days and a review flag.', 'Bucket is correct for boundary values 30, 31, 60, 61, 90, 91, 120, 121.', 'M'),
  ('FR-20', 'The bot shall highlight cases whose bucket is higher than yesterday and list them in the daily summary (BR-12).', 'Moved cases are highlighted and listed.', 'S'),
  ('FR-21', 'The bot shall save today\'s master with a dated file name and keep prior versions.', 'Previous masters remain available.', 'M'),
 ],
 'P4 Allocation and distribution': [
  ('FR-22', 'The bot shall allocate each New case by region and company code to a team, then to the team member with the lowest open workload (BR-13).', '"Allocated to" is filled for every New case.', 'M'),
  ('FR-23', 'If no owner is mapped, the bot shall assign the case to the team lead and alert the allocation owner.', 'Unmapped cases go to the team lead.', 'M'),
  ('FR-24', 'If the allocated user is on leave, the bot shall reassign to the backup or least-loaded user (BR-14).', 'No case is allocated to a user on leave.', 'M'),
  ('FR-25', 'The bot shall save one Excel file per user and email it using the distribution template.', 'Each user receives one file containing only their cases.', 'M'),
  ('FR-26', 'If email delivery fails, the bot shall retry 3 times, log the bounce and alert the owner.', 'Bounce produces a log entry and alert.', 'M'),
  ('FR-27', 'The bot should append new cases directly into each user\'s tracker on the shared drive with formats and filters re-applied, so users do not copy rows manually.', 'User tracker shows new cases with correct formatting.', 'S'),
 ],
 'P5 Investigation and contacts': [
  ('FR-28', 'The bot shall open the VIM document and invoice image. If no image exists, it shall flag "No image" and request a copy.', 'Missing image is flagged.', 'M'),
  ('FR-29', 'The bot shall read vendor, amount, currency and PO reference from the image (OCR) and compare with VIM header data; mismatches are flagged.', 'Mismatch is shown in the tracker with the field name.', 'S'),
  ('FR-30', 'The bot shall open the PO in ME23N and record GR status and remaining PO balance. PO not found is flagged.', 'GR and balance fields filled in the tracker.', 'M'),
  ('FR-31', 'The bot shall propose a hold reason from the checks; the user shall confirm or change it.', 'Confirmed hold reason is stored with user ID and date.', 'M'),
  ('FR-32', 'The bot shall find the requester / buyer on the PO, look up their email in the address book, and find their manager.', 'Contacts filled when the address book has a single match.', 'M'),
  ('FR-33', 'If a contact cannot be found or has multiple matches, the bot shall use the fallback contact list and tag "Verify contact".', 'Fallback contact used and tag set.', 'M'),
  ('FR-34', 'The bot shall write hold reason, description, pending with, contact names and emails to the tracker; incomplete cases go to the human queue.', 'Mandatory fields are filled before Phase 6 starts for a case.', 'M'),
 ],
 'P6 First email and reply matching': [
  ('FR-35', 'The bot shall not send a first email if Email Sent = Yes for the case (duplicate guard).', 'Re-running the phase sends no duplicates.', 'M'),
  ('FR-36', 'The bot shall build the first email from the template for the hold reason, using a generic template if none exists.', 'Email content matches the template with placeholders filled.', 'M'),
  ('FR-37', 'The bot shall attach the invoice image, address To: requester and Cc: manager, and send from the shared / delegated mailbox.', 'Sent item shows attachment and recipients.', 'M'),
  ('FR-38', 'On success the bot shall set Email Sent = Yes and 1st email date = today. Send failures retry 3 times then alert.', 'Tracker updated only after a successful send.', 'M'),
  ('FR-39', 'The bot shall scan the configured mailboxes daily for replies by invoice # or vendor and match them to cases.', 'Replies appear against the correct case.', 'M'),
  ('FR-40', 'Replies matching zero or several cases shall go to the human review queue.', 'Ambiguous replies are not auto-applied.', 'M'),
 ],
 'P7 Follow-up and escalation': [
  ('FR-41', 'Each working day, the bot shall select cases where 1st email date is older than 3 working days and Resolution received is not Yes, sorted by ageing (BR-15).', 'Selection matches a manual filter on test data.', 'M'),
  ('FR-42', 'The bot shall forward the original email from Sent Items with reminder text. If the original is not found, it shall send a new reminder with history.', 'Reminder sent in both cases.', 'M'),
  ('FR-43', 'After the reminder, the bot shall set 2nd follow-up date = today and Resolution after 1st follow-up = No.', 'Fields updated for every reminder sent.', 'M'),
  ('FR-44', 'When the escalation threshold is reached (BR-16), the bot shall confirm the escalation contact, send an escalation email with full history, and log the escalation date.', 'Escalation email includes the previous emails and dates.', 'M'),
  ('FR-45', 'If the escalation contact is not confirmed, the bot shall look up the manager, otherwise route to the AP lead.', 'No escalation is sent without a recipient.', 'M'),
  ('FR-46', 'The bot shall read responses and set Resolution received = Yes / No with comments. Unclear responses go to the human queue.', 'Resolution field updated for each response.', 'M'),
  ('FR-47', 'The bot shall stop automatic escalation after the maximum number of levels (BR-17) and route the case to the process owner.', 'No case is escalated beyond the limit.', 'M'),
 ],
 'P8 Resolve and close': [
  ('FR-48', 'For Resolution received = Yes, the bot shall determine the required action (approve, route, release, correction).', 'Action recorded against the case.', 'M'),
  ('FR-49', 'The bot shall perform only actions allowed by the authority matrix; other actions are assigned to an authorised user.', 'Restricted actions are never performed by the bot.', 'M'),
  ('FR-50', 'The bot shall add VIM comments with reason and email reference after each action. Failed actions retry 3 times then go to the human queue.', 'VIM comment present for every action.', 'M'),
  ('FR-51', 'The bot shall check VIM status on each daily run; when Posted, it shall set Status = Closed and closure date (BR-18).', 'Posted documents are closed by the next run.', 'M'),
  ('FR-52', 'If a document is not posted after the re-check limit, the case shall return to follow-up (P7).', 'Case reappears in the follow-up list.', 'S'),
 ],
 'P9 Consolidation and reporting': [
  ('FR-53', 'The bot shall request the latest tracker from each user, wait until the deadline, then remind; late users\' last version is used and marked stale.', 'Report shows which trackers were stale.', 'M'),
  ('FR-54', 'The bot shall copy each tracker into the master, auto-map column and format differences, log them, and remove duplicates (BR-20).', 'Master has one row per VIM Document #.', 'M'),
  ('FR-55', 'The bot shall refresh the pivot tables and reconcile totals with the SAP extract (BR-21); variances stop the report.', 'Report is sent only when totals match.', 'M'),
  ('FR-56', 'The bot shall fill the report template with pivots and draft commentary; a reviewer approves before sending.', 'Sent report has reviewer approval logged.', 'M'),
  ('FR-57', 'The bot shall build ageing trend, top vendors and escalation views and prepare leadership slides.', 'Slides generated from the template.', 'S'),
 ],
 'P10 Productivity and status queries': [
  ('FR-58', 'The bot shall count cases worked, follow-ups sent and closures per user and produce the productivity sheet.', 'Counts reconcile with the master.', 'S'),
  ('FR-59', 'The bot shall read status query emails, find the invoice in trackers and mailbox, and draft a reply with status, hold reason, pending with and next date.', 'Reply drafted for a known invoice.', 'S'),
  ('FR-60', 'If the invoice # cannot be identified, the bot shall ask the sender for it. If the case is not found, it shall reply "not on hold list" and route to AP.', 'Each query gets a reply or is routed.', 'S'),
  ('FR-61', 'Replies about escalated cases require human approval before sending.', 'No escalated-case reply is sent without approval.', 'M'),
 ],
}
for i, (phase, reqs) in enumerate(FR.items()):
    d.h2(f'4.{i+1} {phase}')
    d.table([['ID', 'Requirement', 'Acceptance criteria', 'Pri.']] + [list(r) for r in reqs],
            [0.75, 4.4, 3.2, 0.5], size=9)

# ------------------------------------------------------------------ 5 Business rules
d.h1('5. Business rules', new_page=True)
d.p('Values marked TBC are proposed defaults that need sign-off. All values are held in the configuration sheet, not in code.')
d.table([
    ['ID', 'Rule', 'Value / logic'],
    ['BR-01', 'Extract filter', 'Document Status = On Hold; company codes from configuration sheet'],
    ['BR-02', 'File naming', 'Extract: VIM_OnHold_YYYYMMDD.xlsx. Master: VIM_Master_YYYYMMDD.xlsx. User file: VIM_Tracker_<UserID>_YYYYMMDD.xlsx'],
    ['BR-03', 'Duplicate removal', 'Key = VIM Document #. Keep the first occurrence'],
    ['BR-04', 'Posted documents', 'Remove rows where document status is Posted'],
    ['BR-05', 'Formats', 'Dates DD-MMM-YYYY; amounts numeric with 2 decimals and currency in a separate column'],
    ['BR-06', 'Region / Affiliate', 'Lookup on Company Code in the mapping table. No match = "Unmapped" and email to mapping owner'],
    ['BR-07', 'Invoice Type / KTLO', 'Invoice Type = PO if PO # present, else Non-PO (TBC). KTLO = Yes if vendor or cost centre is in the KTLO list (TBC)'],
    ['BR-08', 'Case tag', 'New: in today\'s extract, not in yesterday\'s master. Still open: in both. Cleared: in yesterday\'s master, not in today\'s extract'],
    ['BR-09', 'Carry forward', 'Still open cases keep Allocated to, comments, follow-up dates, email and escalation fields from yesterday'],
    ['BR-10', 'Days past due', 'Run date minus due date in calendar days. Not yet due = 0 (TBC)'],
    ['BR-11', 'Ageing buckets', '0-30, 31-60, 61-90, 91-120, 120+ days'],
    ['BR-12', 'Bucket movement', 'Highlight when today\'s bucket is higher than yesterday\'s bucket'],
    ['BR-13', 'Allocation', 'Region + Company Code determines team. Within team, lowest open case count; tie = alphabetical by user ID (TBC)'],
    ['BR-14', 'Leave rebalance', 'User on leave on the run date (leave calendar) = assign to named backup, else least-loaded team member'],
    ['BR-15', 'First follow-up', '1st email date older than 3 working days and Resolution received not Yes'],
    ['BR-16', 'Escalation', '3 working days after 2nd follow-up with no resolution (TBC)'],
    ['BR-17', 'Escalation limit', 'Maximum 2 escalation levels, then route to process owner (TBC)'],
    ['BR-18', 'Closure', 'VIM document status Posted = tracker Status Closed with closure date'],
    ['BR-19', 'Duplicate email guard', 'No first email if Email Sent = Yes; no reminder twice on the same day for one case'],
    ['BR-20', 'Consolidation conflicts', 'Same VIM Document # in several trackers: keep the row with the latest update date and log the conflict'],
    ['BR-21', 'Reconciliation', 'Open case count and total amount in pivots must equal the SAP extract; tolerance 0'],
    ['BR-22', 'Retries', 'SAP, file and email actions retry 3 times with increasing wait before alerting'],
    ['BR-23', 'Working days', 'Monday to Friday excluding holidays in the configured holiday calendar (per region, TBC)'],
], [0.8, 2, 6], size=9)

# ------------------------------------------------------------------ 6 Data
d.h1('6. Data requirements', new_page=True)
d.h2('6.1 Inputs')
d.table([
    ['Input', 'Source', 'Owner', 'Frequency'],
    ['VIM on-hold extract', 'SAP /OPT/VIM_ANALYTICS', 'Bot', 'Daily'],
    ['Previous master tracker', 'Shared drive', 'Bot', 'Daily'],
    ['Company code to Region / Affiliate mapping', 'Configuration sheet', 'Process owner', 'On change'],
    ['KTLO list and invoice type rules', 'Configuration sheet', 'Process owner', 'On change'],
    ['Allocation matrix (region, company code, team, backup)', 'Configuration sheet', 'Team lead', 'On change'],
    ['Leave calendar', TBC + ' (shared calendar or Excel)', 'Team lead', 'Daily'],
    ['Holiday calendar', 'Configuration sheet', 'Process owner', 'Yearly'],
    ['Email templates', 'Template library', 'Process owner', 'On change'],
    ['Escalation and fallback contact list', 'Configuration sheet', 'Process owner', 'On change'],
    ['Authority matrix for VIM actions', 'Configuration sheet', 'Process owner / controls', 'On change'],
], [3.2, 2.5, 1.7, 1.2], size=9)

d.h2('6.2 Master tracker data dictionary')
d.table([
    ['Column', 'Source', 'Description / allowed values'],
    ['VIM Document #', 'SAP', 'Unique key'],
    ['Company Code', 'SAP', ''],
    ['Region / Affiliate', 'Mapping', 'BR-06'],
    ['Vendor # / Vendor Name', 'SAP', ''],
    ['Invoice # / Invoice Date / Due Date', 'SAP', 'Dates DD-MMM-YYYY'],
    ['Amount / Currency', 'SAP', '2 decimals'],
    ['PO #', 'SAP', 'Blank for Non-PO'],
    ['Document Status', 'SAP', 'On Hold / Posted'],
    ['Invoice Type', 'Rule', 'PO / Non-PO / Other'],
    ['KTLO Flag', 'Rule', 'Yes / No'],
    ['Case Tag', 'Bot', 'New / Still open / Cleared'],
    ['Days Past Due / Ageing Bucket / Previous Bucket', 'Bot', 'BR-10 to BR-12'],
    ['Bucket Moved Up', 'Bot', 'Yes / No'],
    ['Allocated To / Allocation Date', 'Bot', 'User ID; date'],
    ['GR Posted / PO Remaining Balance', 'SAP ME23N', 'Yes / No; amount'],
    ['Hold Reason', 'Bot proposed, user confirmed', 'From hold reason list'],
    ['Description', 'User', 'Free text'],
    ['Pending With', 'User / bot', 'Requester / Buyer / Vendor / AP / Other'],
    ['Requester Name / Email, Manager Name / Email', 'PO, address book', 'Verify contact flag when fallback used'],
    ['Email Sent / 1st Email Date', 'Bot', 'Yes / No; date'],
    ['2nd Follow-up Date / Resolution after 1st Follow-up', 'Bot', 'Date; Yes / No'],
    ['Escalation Level / Escalation Date', 'Bot', '0-2; date'],
    ['Resolution Received', 'Bot / user', 'Yes / No'],
    ['Comments / Follow-up Date', 'User / bot', 'Carried forward daily'],
    ['VIM Action / VIM Comment Added', 'Bot', 'Approve / Route / Release / None; Yes / No'],
    ['Status / Closure Date', 'Bot', 'Open / Closed; date'],
    ['Review Flag / Exception Reason', 'Bot', 'Set when a case needs a person'],
    ['Last Updated By / Last Updated On', 'Bot', 'For audit and BR-20'],
], [3.2, 2, 3.6], size=9)

d.h2('6.3 Outputs')
d.bullets([
    'Daily extract and daily master tracker (dated files, kept per retention policy).',
    'Per-user tracker files and distribution emails.',
    'First, reminder, escalation and status reply emails.',
    'VIM comments and actions on resolved documents.',
    'Stakeholder report email with pivots and commentary.',
    'Leadership slides: ageing trend, top vendors, escalations.',
    'Productivity sheet per user.',
    'Run log, exception queue and daily summary email to the process owner.',
])

# ------------------------------------------------------------------ 7 Email
d.h1('7. Email template requirements')
d.table([
    ['Template', 'To / Cc', 'Mandatory content'],
    ['Tracker distribution', 'User', 'Count of new and open cases, file link or attachment, due actions'],
    ['First email (per hold reason)', 'Requester; Cc manager', 'Invoice #, vendor, amount, currency, PO #, hold reason, action needed, invoice image'],
    ['Reminder', 'Same as first email', 'Forward of first email plus reminder line and days outstanding'],
    ['Escalation', 'Manager / escalation contact; Cc requester', 'Case summary, full email history with dates, ageing bucket, requested action and date'],
    ['Tracker request (P9)', 'All users', 'Deadline for latest tracker'],
    ['Stakeholder report', 'Distribution list', 'Pivots, commentary, highlights of bucket movements and escalations'],
    ['Status reply', 'Query sender', 'Status, hold reason, pending with, next action date'],
    ['Alert', 'Process owner / admin', 'Phase, error, case or file affected, action taken'],
], [2.2, 2.3, 4.3], size=9)
d.p('Every email subject shall contain the invoice # and VIM Document # so replies can be matched (for example "Invoice on hold: INV123 / VIM 4500001234").')

# ------------------------------------------------------------------ 8 Exceptions
d.h1('8. Exception handling')
d.table([
    ['Type', 'Example', 'Handling'],
    ['System', 'SAP login failure, SAP or Outlook unavailable, shared drive not reachable', 'Retry 3 times (BR-22), then alert and stop or skip dependent phases'],
    ['Data', 'Missing column, unmapped company code, invalid due date, OCR mismatch', 'Default value with review flag; owner notified'],
    ['Business', 'Contact not found, unclear reply, action outside authority, document not posted after re-check limit', 'Human exception queue with reason; case stays open'],
    ['Communication', 'Email bounce, no reply after escalation limit', 'Log, alert, route to process owner'],
], [1.4, 3.8, 3.6], size=9)
d.p('No exception shall end silently. Every exception creates a log entry and either an alert or a queue item.')

# ------------------------------------------------------------------ 9 NFR
d.h1('9. Non-functional requirements', new_page=True)
d.table([
    ['ID', 'Category', 'Requirement'],
    ['NFR-01', 'Schedule', 'P1 to P4 complete by 09:00 local time on working days (TBC)'],
    ['NFR-02', 'Volume', 'Handle up to ' + TBC + ' on-hold documents per day without manual intervention'],
    ['NFR-03', 'Security', 'Dedicated bot service account with least privilege; credentials in the vault; no passwords in code or logs'],
    ['NFR-04', 'Segregation of duties', 'Bot VIM actions limited by the authority matrix; bot cannot approve invoices it routed for correction'],
    ['NFR-05', 'Mailbox', 'Emails sent from a shared / delegated mailbox instead of personal mailboxes (TBC)'],
    ['NFR-06', 'Audit trail', 'Per case: every action, email, field change, user and timestamp recorded'],
    ['NFR-07', 'Retention', 'Daily extracts, masters and logs kept for ' + TBC + ' months'],
    ['NFR-08', 'Alerting', 'Critical failures alert the owner within 15 minutes'],
    ['NFR-09', 'Restartability', 'A failed run can restart from the failed phase without duplicating emails or VIM actions'],
    ['NFR-10', 'Configurability', 'Thresholds, mappings, templates and contacts changeable by the business without code changes'],
    ['NFR-11', 'Data access', 'Shared folder restricted to the AP team and bot account'],
    ['NFR-12', 'Availability', 'Automation dependent on SAP and Exchange availability; planned SAP downtime calendar respected'],
], [0.9, 1.8, 6.1], size=9)

# ------------------------------------------------------------------ 10 Reporting
d.h1('10. Reporting requirements')
d.table([
    ['Report', 'Frequency', 'Content', 'Audience'],
    ['Daily summary', 'Daily', 'Counts New / Still open / Cleared, bucket movements, exceptions, run status', 'Process owner, team lead'],
    ['Stakeholder report', 'Weekly (TBC)', 'Pivots by region, company code, bucket, hold reason, pending with; commentary', 'Stakeholders'],
    ['Leadership slides', 'Monthly (TBC)', 'Ageing trend, top vendors, escalations', 'Leadership'],
    ['Productivity sheet', 'Weekly / monthly', 'Per user: cases worked, follow-ups sent, closures', 'Team lead, managers'],
], [1.8, 1.4, 4, 1.8], size=9)

# ------------------------------------------------------------------ 11 Assumptions
d.h1('11. Assumptions, dependencies and open questions', new_page=True)
d.h2('11.1 Assumptions')
d.bullets([
    'A bot service account will be provided with access to SAP GUI scripting, /OPT/VIM_ANALYTICS, VIM workplace actions and ME23N (display).',
    'SAP GUI scripting is enabled on the bot machine and on the server.',
    'A shared or delegated mailbox will be used for outgoing and incoming case emails.',
    'Users continue to update their own trackers on the shared drive; the bot reads them back.',
    'Invoice images are linked to VIM documents and can be opened from VIM.',
    'Requirement steps were numbered 1 to 30 in the order supplied.',
])
d.h2('11.2 Dependencies')
d.bullets([
    'Configuration sheet populated and signed off (mappings, allocation matrix, KTLO list, contacts, authority matrix).',
    'Email templates approved for each hold reason.',
    'Leave calendar available in a machine-readable form.',
    'IT security approval for the service account and credential vault.',
])
d.h2('11.3 Open questions')
d.table([
    ['#', 'Question', 'Owner', 'Status'],
    ['Q1', 'What is the escalation threshold after the 2nd follow-up (proposed 3 working days)?', 'Process owner', 'Open'],
    ['Q2', 'How many escalation levels are allowed (proposed 2)?', 'Process owner', 'Open'],
    ['Q3', 'What exactly defines Invoice Type and KTLO?', 'Business SME', 'Open'],
    ['Q4', 'Which VIM actions may the bot perform without a person (route, approve, release)?', 'Controls', 'Open'],
    ['Q5', 'Which mailbox is used for sending and receiving?', 'IT / process owner', 'Open'],
    ['Q6', 'Where is the leave calendar kept, and in what format?', 'Team lead', 'Open'],
    ['Q7', 'Daily volume of on-hold documents and number of users?', 'Process owner', 'Open'],
    ['Q8', 'Reporting day and distribution lists for weekly and monthly reports?', 'Process owner', 'Open'],
    ['Q9', 'Should not-yet-due invoices count as 0 days (bucket 0-30)?', 'Business SME', 'Open'],
    ['Q10', 'Retention period for files and logs?', 'Compliance', 'Open'],
], [0.6, 5.2, 1.8, 1], size=9)

# ------------------------------------------------------------------ 12 UAT
d.h1('12. Acceptance and UAT approach')
d.bullets([
    'UAT uses a copy of real on-hold data covering every decision path shown in the solution design flows.',
    'Each functional requirement is tested against its acceptance criteria in section 4.',
    'Boundary tests cover ageing bucket limits, the 3-working-day rule across weekends and holidays, and leave rebalancing.',
    'Negative tests cover each exception in section 8.',
    'A parallel run of at least ' + TBC + ' working days compares bot output with the manual process before go-live.',
    'Go-live requires sign-off of this document, the configuration sheet and UAT results by the process owner.',
])

d.save('/projects/sandbox/VIM_Automation_Requirements_Document.docx',
       footer_text='VIM On-Hold Invoice Automation | Requirements Document v0.1 (Draft)')
print('ok')
