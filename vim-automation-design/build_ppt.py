from pptlib import *
import pptlib

slides = []


def flow_slide(name, title, tag, sub, nodes, edges, notes=()):
    s = Slide()
    header(s, title, tag, sub)
    f = Flow(s, name)
    for n in nodes:
        f.node(*n)
    for e in edges:
        a, b = e[0], e[1]
        label = e[2] if len(e) > 2 else ''
        via = e[3] if len(e) > 3 else None
        mode = e[4] if len(e) > 4 else 'hv'
        f.edge(a, b, label, via, mode)
    for (c, r, t) in notes:
        x, y = f.pos(c, r)
        s.text(x - 0.95, y - 0.3, 1.9, 0.6, t, sz=9, italic=True, bold=True, color='7F7F7F', align='c', anchor='ctr')
    f.check()
    legend(s)
    slides.append(s)


# ------------------------------------------------------------------ 1 Title
s = Slide()
s.text(0, 0, 13.333, 7.5, '', fill='1F3864')
s.text(0, 4.9, 13.333, 0.08, '', fill='FFC000')
s.text(0.8, 2.0, 11.7, 1.3, 'VIM On-Hold Invoice Management\nAutomation Solution Design', sz=38, bold=True, color='FFFFFF', anchor='b')
s.text(0.8, 3.5, 11.7, 0.9, 'End-to-end automation flow with decision logic: SAP VIM extract, tracker management, follow-up and escalation, closure and reporting',
       sz=16, color='D9E2F3')
s.text(0.8, 5.2, 11.7, 0.8, 'Proposed design for review  |  Based on 30 documented manual steps grouped into 10 automation phases', sz=13, color='FFFFFF')
slides.append(s)

# ------------------------------------------------------------------ 2 Overview
s = Slide()
header(s, 'Solution overview and scope', 'Context', 'Current process is manual across SAP, Excel and Outlook; the design below automates it daily with human review where judgement is needed')
s.text(0.4, 1.4, 6.1, 0.35, 'Objectives', sz=14, bold=True, color='1F3864')
s.text(0.4, 1.75, 6.1, 2.3,
       '• Remove repetitive SAP export, Excel clean-up, lookup and tagging work\n'
       '• Allocate new cases automatically using region, company code, workload and leave\n'
       '• Send first emails, reminders and escalations on rule-based timelines\n'
       '• Match replies to cases and keep the tracker current without manual typing\n'
       '• Apply approved corrections in VIM and close cases once documents are posted\n'
       '• Produce consolidated pivots, trend reports, productivity sheet and status replies',
       sz=11, color='222222', lsp=110000)
s.text(0.4, 4.15, 6.1, 0.35, 'Design principles', sz=14, bold=True, color='1F3864')
s.text(0.4, 4.5, 6.1, 2.4,
       '• Every decision has a Yes and No path; no case is dropped silently\n'
       '• Bot handles rule-based steps; people handle judgement (unclear replies, approvals, contacts not found)\n'
       '• All thresholds (3 working days, ageing buckets, retries) are configuration, not code\n'
       '• Every run is logged; failures raise an alert and are retried before a human is involved',
       sz=11, color='222222', lsp=110000)
s.text(6.9, 1.4, 6.0, 0.35, 'Proposed solution components (tool-agnostic)', sz=14, bold=True, color='1F3864')
comp = [
    ('Orchestrator / scheduler', 'Daily and weekly triggers, work queue, retries, run log, alerts'),
    ('SAP automation', 'SAP GUI scripting or RFC for /OPT/VIM_ANALYTICS, VIM workplace actions, ME23N reads'),
    ('Excel / data engine', 'Cleansing, lookups, tagging, ageing, allocation, per-user files, pivots'),
    ('Outlook / mail automation', 'Templated email, forward and reminders, mailbox search, reply matching'),
    ('Document reading (OCR)', 'Reads invoice image: vendor, amount, currency, PO reference'),
    ('Credential vault', 'SAP and mailbox credentials; no passwords in scripts or logs'),
    ('Shared drive + exception queue', 'Daily files, user trackers, master; queue for items needing a person'),
]
y = 1.8
for a, b in comp:
    s.text(6.9, y, 2.2, 0.62, a, sz=10, bold=True, color='1F3864', fill='DEEAF6', line='2E75B6', anchor='ctr', align='c')
    s.text(9.1, y, 3.85, 0.62, b, sz=9.5, color='222222', fill='F7F9FC', line='BFBFBF', anchor='ctr', lw=0.5, inset=0.08)
    y += 0.72
slides.append(s)

# ------------------------------------------------------------------ 3 End to end
flow_slide('e2e', 'End-to-end automation flow (overview)', 'All 10 phases',
           'Detailed decision flows for each phase follow on the next slides',
           [('st', 0, 0, 'term', 'Daily scheduler trigger'),
            ('p1', 1, 0, 'bot', 'P1  SAP VIM extract (On Hold) and save'),
            ('p2', 2, 0, 'bot', 'P2  Clean and enrich (Region, Affiliate, flags)'),
            ('p3', 3, 0, 'bot', 'P3  Compare to master, tag, ageing'),
            ('p4', 4, 0, 'bot', 'P4  Allocate cases, split and email trackers'),
            ('p5', 5, 0, 'human', 'P5  Investigate: VIM, PO, contacts, tracker'),
            ('p6', 5, 1, 'bot', 'P6  First email and reply matching'),
            ('p7', 4, 1, 'bot', 'P7  Follow-up and escalation'),
            ('d1', 3, 1, 'dec', 'Resolution received?'),
            ('p8', 2, 1, 'bot', 'P8  Apply correction in VIM'),
            ('d2', 1, 1, 'dec', 'Document posted?'),
            ('cl', 0, 1, 'bot', 'Set Status = Closed in tracker'),
            ('nx', 3, 2, 'exc', 'Next follow-up or escalate (back to P7)'),
            ('pd', 1, 2, 'exc', 'Pending: re-check on next daily run'),
            ('p9', 0, 2, 'bot', 'P9  Consolidate, pivots, reports'),
            ('p10', 0, 3, 'bot', 'P10  Productivity sheet and status queries'),
            ('en', 1, 3, 'term', 'End of run (log and notify)')],
           [('st', 'p1'), ('p1', 'p2'), ('p2', 'p3'), ('p3', 'p4'), ('p4', 'p5'), ('p5', 'p6'), ('p6', 'p7'),
            ('p7', 'd1'), ('d1', 'p8', 'Yes'), ('d1', 'nx', 'No'), ('nx', 'p7', '', [(4, 2)]),
            ('p8', 'd2'), ('d2', 'cl', 'Yes'), ('d2', 'pd', 'No'), ('pd', 'p8', '', [(2, 2)]),
            ('cl', 'p9'), ('p9', 'p10'), ('p10', 'en')])

# ------------------------------------------------------------------ 4 P1
flow_slide('P1', 'Phase 1: SAP VIM extract', 'P1  |  Req. steps 1-3',
           'Open SAP, log in, run VIM Analytics for On Hold documents, export and save with date in the file name',
           [('st', 0, 0, 'term', 'Scheduler trigger (daily, e.g. 07:00)'),
            ('lg', 1, 0, 'bot', 'Launch SAP GUI; read credentials from vault; log in'),
            ('d1', 2, 0, 'dec', 'Login successful?'),
            ('op', 3, 0, 'bot', 'Open VIM Workplace / VIM Analytics (/OPT/VIM_ANALYTICS)'),
            ('d2', 4, 0, 'dec', 'Screen opened (authorised)?'),
            ('cc', 5, 0, 'bot', 'Select company codes from config list'),
            ('x1', 2, 1, 'exc', 'Retry up to 3 times; then alert SAP admin (locked / expired password)'),
            ('x2', 4, 1, 'exc', 'Alert: no authorisation or VIM unavailable; stop run'),
            ('hl', 5, 1, 'bot', 'Filter Document Status = On Hold'),
            ('d3', 5, 2, 'dec', 'Required layout exists?'),
            ('x3', 5, 3, 'exc', 'Alert owner; run with default layout and map columns'),
            ('ex', 4, 2, 'bot', 'Select layout with required columns; Execute'),
            ('d4', 3, 2, 'dec', 'Records returned?'),
            ('x4', 3, 3, 'exc', 'Log "no on-hold items"; notify; end run'),
            ('xp', 2, 2, 'bot', 'Export > Spreadsheet'),
            ('sv', 1, 2, 'bot', 'Save to shared drive: VIM_OnHold_YYYYMMDD.xlsx'),
            ('d5', 0, 2, 'dec', 'File saved and row count = SAP?'),
            ('x5', 0, 1, 'exc', 'Retry save (3x); check share access; alert'),
            ('en', 0, 3, 'term', 'Hand-off to Phase 2')],
           [('st', 'lg'), ('lg', 'd1'), ('d1', 'op', 'Yes'), ('d1', 'x1', 'No'), ('x1', 'lg', 'Retry', [(1, 1)]),
            ('op', 'd2'), ('d2', 'cc', 'Yes'), ('d2', 'x2', 'No'), ('cc', 'hl'), ('hl', 'd3'),
            ('d3', 'ex', 'Yes'), ('d3', 'x3', 'No'), ('x3', 'ex', '', [(4, 3)]),
            ('ex', 'd4'), ('d4', 'xp', 'Yes'), ('d4', 'x4', 'No'), ('xp', 'sv'), ('sv', 'd5'),
            ('d5', 'en', 'Yes'), ('d5', 'x5', 'No'), ('x5', 'sv', 'Retry', [(1, 1)])])

# ------------------------------------------------------------------ 5 P2
flow_slide('P2', 'Phase 2: Data cleansing and enrichment', 'P2  |  Req. step 4',
           'Remove duplicates and posted documents, format dates and amounts, add Region, Affiliate, Invoice Type and KTLO flags',
           [('st', 0, 0, 'term', 'Daily extract file from Phase 1'),
            ('vl', 1, 0, 'bot', 'Open file; validate header columns'),
            ('d1', 2, 0, 'dec', 'Columns match template?'),
            ('dd', 3, 0, 'bot', 'Remove duplicates (by VIM Document #)'),
            ('d2', 4, 0, 'dec', 'Posted documents in file?'),
            ('rp', 5, 0, 'bot', 'Remove posted documents'),
            ('x1', 2, 1, 'exc', 'Alert and stop run; template owner to fix mapping'),
            ('fm', 4, 1, 'bot', 'Format dates (DD-MMM-YYYY) and amounts (2 decimals)'),
            ('lk', 4, 2, 'bot', 'Lookup Company Code in Region / Affiliate map'),
            ('d3', 3, 2, 'dec', 'Company code found in map?'),
            ('fl', 2, 2, 'bot', 'Add Invoice Type (PO / Non-PO) and KTLO flag'),
            ('d4', 1, 2, 'dec', 'Invoice type and KTLO rule matched?'),
            ('sv', 0, 2, 'bot', 'Save cleaned dataset (Stage 1)'),
            ('x2', 3, 3, 'exc', 'Region = "Unmapped"; log; email mapping owner'),
            ('x3', 1, 3, 'exc', 'Set "Other" and flag for manual review'),
            ('en', 0, 3, 'term', 'Hand-off to Phase 3')],
           [('st', 'vl'), ('vl', 'd1'), ('d1', 'dd', 'Yes'), ('d1', 'x1', 'No'), ('dd', 'd2'),
            ('d2', 'rp', 'Yes'), ('d2', 'fm', 'No'), ('rp', 'fm', '', [(5, 1)]), ('fm', 'lk'), ('lk', 'd3'),
            ('d3', 'fl', 'Yes'), ('d3', 'x2', 'No'), ('x2', 'fl', '', [(2, 3)]), ('fl', 'd4'),
            ('d4', 'sv', 'Yes'), ('d4', 'x3', 'No'), ('x3', 'en'), ('sv', 'en')])

# ------------------------------------------------------------------ 6 P3
flow_slide('P3', 'Phase 3: Compare with yesterday\'s master, tag and age', 'P3  |  Req. steps 5-6',
           'Tag each case New / Still open / Cleared, carry forward comments, calculate ageing bucket and highlight upward moves',
           [('st', 0, 0, 'term', 'Cleaned dataset from Phase 2'),
            ('lm', 1, 0, 'bot', 'Load yesterday\'s master (latest dated file)'),
            ('d1', 2, 0, 'dec', 'Master file found?'),
            ('d2', 3, 0, 'dec', 'Doc # in yesterday\'s master?'),
            ('so', 4, 0, 'bot', 'Tag Still open; carry forward comments and follow-up dates'),
            ('x1', 2, 1, 'exc', 'First run / missing: treat all as New; alert'),
            ('nw', 3, 1, 'bot', 'Tag New (blank comments and dates)'),
            ('cl', 4, 1, 'bot', 'Master Doc # missing today: tag Cleared'),
            ('dy', 5, 1, 'bot', 'Days past due = today - due date'),
            ('d3', 5, 2, 'dec', 'Due date valid?'),
            ('x2', 5, 3, 'exc', 'Days = 0; flag for review'),
            ('bk', 4, 2, 'bot', 'Assign bucket: 0-30, 31-60, 61-90, 91-120, 120+'),
            ('d4', 3, 2, 'dec', 'Bucket higher than yesterday?'),
            ('hi', 2, 2, 'bot', 'Highlight case (moved to higher bucket); add to report'),
            ('kp', 3, 3, 'bot', 'Keep standard formatting'),
            ('sv', 1, 2, 'bot', 'Save today\'s master with tags'),
            ('en', 0, 2, 'term', 'Hand-off to Phase 4')],
           [('st', 'lm'), ('lm', 'd1'), ('d1', 'd2', 'Yes'), ('d1', 'x1', 'No'), ('x1', 'nw'),
            ('d2', 'so', 'Yes'), ('d2', 'nw', 'No'), ('so', 'cl'), ('nw', 'cl'), ('cl', 'dy'), ('dy', 'd3'),
            ('d3', 'bk', 'Yes'), ('d3', 'x2', 'No'), ('x2', 'bk', '', [(4, 3)]), ('bk', 'd4'),
            ('d4', 'hi', 'Yes'), ('d4', 'kp', 'No'), ('hi', 'sv'), ('kp', 'sv', '', [(1, 3)]), ('sv', 'en')])

# ------------------------------------------------------------------ 7 P4
flow_slide('P4', 'Phase 4: Allocation and tracker distribution', 'P4  |  Req. steps 7-9',
           'Allocate new cases by region, company code and workload, rebalance for leave, send each user a tracker',
           [('st', 0, 0, 'term', 'Tagged master from Phase 3'),
            ('fn', 1, 0, 'bot', 'Filter cases tagged New'),
            ('d1', 2, 0, 'dec', 'Any new cases?'),
            ('sp', 3, 0, 'bot', 'Split by Region and Company Code (allocation matrix)'),
            ('wl', 4, 0, 'bot', 'Read open workload per user'),
            ('x1', 2, 1, 'exc', 'No new cases: skip allocation; continue to distribution'),
            ('al', 3, 1, 'bot', 'Fill "Allocated to" (lowest workload in mapped team)'),
            ('d2', 4, 1, 'dec', 'Owner mapped for Region / Co. code?'),
            ('x2', 5, 1, 'exc', 'Assign to team lead; alert allocation owner'),
            ('d3', 3, 2, 'dec', 'Allocated user on leave?'),
            ('rb', 3, 3, 'bot', 'Rebalance to backup / least-loaded user'),
            ('cf', 2, 2, 'bot', 'Confirm allocation; update master'),
            ('fu', 1, 2, 'bot', 'Filter master by user; save one Excel per user'),
            ('em', 0, 2, 'bot', 'Email each user their tracker (template)'),
            ('d4', 0, 3, 'dec', 'Email delivered?'),
            ('x3', 1, 3, 'exc', 'Retry 3x; log bounce; alert owner'),
            ('hu', 0, 4, 'human', 'User copies new cases to own tracker; re-applies formats and filters'),
            ('en', 1, 4, 'term', 'Hand-off to Phase 5')],
           [('st', 'fn'), ('fn', 'd1'), ('d1', 'sp', 'Yes'), ('d1', 'x1', 'No'), ('x1', 'fu', '', [(1, 1)]),
            ('sp', 'wl'), ('wl', 'd2'), ('d2', 'al', 'Yes'), ('d2', 'x2', 'No'), ('x2', 'd3', '', [(5, 2)]),
            ('al', 'd3'), ('d3', 'rb', 'Yes'), ('d3', 'cf', 'No'), ('rb', 'cf', '', [(2, 3)]),
            ('cf', 'fu'), ('fu', 'em'), ('em', 'd4'), ('d4', 'hu', 'Yes'), ('d4', 'x3', 'No'), ('hu', 'en')])

# ------------------------------------------------------------------ 8 P5a
flow_slide('P5a', 'Phase 5a: Case investigation (VIM document and PO)', 'P5  |  Req. steps 10-11',
           'Bot prepares evidence (image read, PO history); the user confirms the actual hold reason',
           [('st', 0, 0, 'term', 'Case assigned in user tracker'),
            ('ov', 1, 0, 'bot', 'Open VIM document; open invoice image'),
            ('d1', 2, 0, 'dec', 'Invoice image available?'),
            ('oc', 3, 0, 'bot', 'Read image (OCR): vendor, amount, currency, PO reference'),
            ('d2', 4, 0, 'dec', 'Match VIM header data?'),
            ('me', 5, 0, 'bot', 'Open PO in ME23N'),
            ('x1', 2, 1, 'exc', 'Flag "No image"; request copy from AP; manual check'),
            ('x2', 4, 1, 'exc', 'Flag mismatch / PO not found; note as hold reason'),
            ('d3', 5, 1, 'dec', 'PO found?'),
            ('ph', 5, 2, 'bot', 'Check PO history: GR posted and remaining balance'),
            ('d4', 4, 2, 'dec', 'GR posted and balance covers invoice?'),
            ('r1', 3, 2, 'human', 'Reason not GR-related (price, quantity, approval, block)'),
            ('r2', 4, 3, 'human', 'Reason: GR pending or PO balance short'),
            ('cf', 2, 2, 'human', 'User confirms actual hold reason'),
            ('en', 1, 2, 'term', 'Hand-off to Phase 5b')],
           [('st', 'ov'), ('ov', 'd1'), ('d1', 'oc', 'Yes'), ('d1', 'x1', 'No'), ('oc', 'd2'),
            ('d2', 'me', 'Yes'), ('d2', 'x2', 'No'), ('me', 'd3'), ('d3', 'ph', 'Yes'), ('d3', 'x2', 'No'),
            ('x2', 'd4'), ('ph', 'd4'), ('d4', 'r1', 'Yes'), ('d4', 'r2', 'No'), ('r1', 'cf'),
            ('r2', 'cf', '', [(2, 3)]), ('cf', 'en')])

# ------------------------------------------------------------------ 9 P5b
flow_slide('P5b', 'Phase 5b: Contact lookup and tracker update', 'P5  |  Req. steps 12-13',
           'Find requester / buyer, email address and escalation manager, then write the case details to the tracker',
           [('st', 0, 0, 'term', 'Hold reason confirmed (5a)'),
            ('fr', 1, 0, 'bot', 'Find requester / buyer on PO (ME23N)'),
            ('d1', 2, 0, 'dec', 'Requester or buyer found?'),
            ('ab', 3, 0, 'bot', 'Search Outlook address book for email'),
            ('d2', 4, 0, 'dec', 'Single email match found?'),
            ('mg', 5, 0, 'bot', 'Find requester\'s manager (escalation contact)'),
            ('x1', 2, 1, 'exc', 'Try PO creator or vendor contact'),
            ('x2', 4, 1, 'exc', 'Use fallback (AP lead / escalation list); tag "Verify contact"'),
            ('d3', 5, 1, 'dec', 'Manager found?'),
            ('tr', 5, 2, 'bot', 'Write to tracker: hold reason, description, pending with, names, emails'),
            ('d4', 5, 3, 'dec', 'All mandatory fields filled?'),
            ('x3', 5, 4, 'exc', 'Flag incomplete; add to human queue'),
            ('en', 4, 3, 'term', 'Ready for outreach (Phase 6)')],
           [('st', 'fr'), ('fr', 'd1'), ('d1', 'ab', 'Yes'), ('d1', 'x1', 'No'), ('x1', 'x2'),
            ('ab', 'd2'), ('d2', 'mg', 'Yes'), ('d2', 'x2', 'No'), ('mg', 'd3'), ('d3', 'tr', 'Yes'),
            ('d3', 'x2', 'No'), ('x2', 'tr', '', [(4, 2)]), ('tr', 'd4'), ('d4', 'en', 'Yes'), ('d4', 'x3', 'No')])

# ------------------------------------------------------------------ 10 P6
flow_slide('P6', 'Phase 6: First email and reply matching', 'P6  |  Req. steps 14-16',
           'Send templated email with invoice image, update tracker, then search mailbox and match replies to cases',
           [('st', 0, 0, 'term', 'Tracker complete; Email Sent not Yes'),
            ('d0', 1, 0, 'dec', 'Email already sent for this case?'),
            ('d1', 2, 0, 'dec', 'Template exists for hold reason?'),
            ('ph', 3, 0, 'bot', 'Fill placeholders: invoice #, vendor, amount, PO, hold reason'),
            ('d2', 4, 0, 'dec', 'Invoice image available?'),
            ('at', 5, 0, 'bot', 'Attach image; To: requester; Cc: manager'),
            ('x0', 1, 1, 'exc', 'Skip case (avoids duplicate email)'),
            ('x1', 2, 1, 'exc', 'Use generic template; flag for template owner'),
            ('x2', 4, 1, 'exc', 'Send without image; add VIM document # and flag'),
            ('sd', 5, 1, 'bot', 'Send email (user mailbox or delegated mailbox)'),
            ('d3', 5, 2, 'dec', 'Send successful?'),
            ('x3', 5, 3, 'exc', 'Retry 3x; log; alert owner'),
            ('tk', 4, 2, 'bot', 'Tracker: Email Sent = Yes; 1st email date = today'),
            ('mb', 3, 2, 'bot', 'Search mailbox by invoice # or vendor'),
            ('d4', 2, 2, 'dec', 'Reply found?'),
            ('rd', 1, 2, 'bot', 'Read reply; match to tracker case'),
            ('d5', 0, 2, 'dec', 'Exactly one case matched?'),
            ('x4', 2, 3, 'exc', 'No reply: wait; Phase 7 checks at 3 working days'),
            ('x5', 0, 1, 'exc', 'Ambiguous: send to human review queue'),
            ('lg', 0, 3, 'bot', 'Log reply in tracker; mark for Phase 7 / 8')],
           [('st', 'd0'), ('d0', 'd1', 'No'), ('d0', 'x0', 'Yes'), ('d1', 'ph', 'Yes'), ('d1', 'x1', 'No'),
            ('x1', 'ph', '', [(3, 1)]), ('ph', 'd2'), ('d2', 'at', 'Yes'), ('d2', 'x2', 'No'),
            ('at', 'sd'), ('x2', 'sd'), ('sd', 'd3'), ('d3', 'tk', 'Yes'), ('d3', 'x3', 'No'),
            ('tk', 'mb'), ('mb', 'd4'), ('d4', 'rd', 'Yes'), ('d4', 'x4', 'No'), ('rd', 'd5'),
            ('d5', 'lg', 'Yes'), ('d5', 'x5', 'No')])

# ------------------------------------------------------------------ 11 P7
flow_slide('P7', 'Phase 7: Follow-up and escalation', 'P7  |  Req. steps 17-21',
           'Daily check for cases with no resolution after 3 working days; reminders, escalation and response handling (thresholds configurable)',
           [('st', 0, 0, 'term', 'Daily run (working-day calendar)'),
            ('fl', 1, 0, 'bot', 'Filter: 1st email older than 3 working days, no resolution; sort by ageing'),
            ('d1', 2, 0, 'dec', 'Any cases due?'),
            ('so', 3, 0, 'bot', 'Find original email in Sent Items (invoice #)'),
            ('d2', 4, 0, 'dec', 'Original email found?'),
            ('fw', 5, 0, 'bot', 'Forward with reminder verbiage'),
            ('x1', 2, 1, 'term', 'No action today; end'),
            ('x2', 4, 1, 'exc', 'Send fresh reminder from template with history'),
            ('up', 5, 1, 'bot', 'Send; tracker: 2nd follow-up date; Resolution after 1st follow-up = No'),
            ('d3', 5, 2, 'dec', 'Resolved after 1st follow-up?'),
            ('rs', 5, 3, 'term', 'Read response; Resolution = Yes; to Phase 8'),
            ('d4', 4, 2, 'dec', 'Escalation threshold reached?'),
            ('x3', 4, 3, 'exc', 'Wait; re-check next run'),
            ('d5', 3, 2, 'dec', 'Escalation contact confirmed?'),
            ('x4', 3, 3, 'exc', 'Look up manager; else route to AP lead'),
            ('dr', 2, 2, 'bot', 'Draft escalation email with full history'),
            ('se', 1, 2, 'bot', 'Send; log escalation date in tracker'),
            ('d6', 0, 2, 'dec', 'Response received?'),
            ('x5', 0, 1, 'exc', 'Repeat reminder / next-level escalation (max N)'),
            ('rr', 0, 3, 'bot', 'Read response; set Resolution received Yes / No; add comments'),
            ('en', 1, 3, 'term', 'Yes to Phase 8; No stays in loop')],
           [('st', 'fl'), ('fl', 'd1'), ('d1', 'so', 'Yes'), ('d1', 'x1', 'No'), ('so', 'd2'),
            ('d2', 'fw', 'Yes'), ('d2', 'x2', 'No'), ('fw', 'up'), ('x2', 'up'), ('up', 'd3'),
            ('d3', 'rs', 'Yes'), ('d3', 'd4', 'No'), ('d4', 'd5', 'Yes'), ('d4', 'x3', 'No'),
            ('d5', 'dr', 'Yes'), ('d5', 'x4', 'No'), ('x4', 'dr', '', [(2, 3)]), ('dr', 'se'), ('se', 'd6'),
            ('d6', 'rr', 'Yes'), ('d6', 'x5', 'No'), ('rr', 'en')])

# ------------------------------------------------------------------ 12 P8
flow_slide('P8', 'Phase 8: Apply correction in VIM and close', 'P8  |  Req. steps 22-23',
           'Apply the correction agreed in the response, release or route the hold, then close the case once the document is posted',
           [('st', 0, 0, 'term', 'Resolution received = Yes'),
            ('in', 1, 0, 'bot', 'Interpret response (approve, reject, fix price / qty, GR posted, PO amended)'),
            ('d1', 2, 0, 'dec', 'Response clear and actionable?'),
            ('d2', 3, 0, 'dec', 'Action within bot authority?'),
            ('ap', 4, 0, 'bot', 'VIM: route / approve / release hold'),
            ('cm', 5, 0, 'bot', 'Add VIM comments (reason, email reference)'),
            ('x1', 2, 1, 'exc', 'Human review; ask sender to clarify'),
            ('x2', 3, 1, 'exc', 'Assign to authorised user (segregation of duties)'),
            ('wt', 4, 1, 'bot', 'Wait for posting; re-check VIM status'),
            ('d3', 5, 1, 'dec', 'Action completed in VIM?'),
            ('x3', 5, 2, 'exc', 'Retry 3x; then alert and human queue'),
            ('d4', 4, 2, 'dec', 'Document status = Posted?'),
            ('cl', 3, 2, 'bot', 'Tracker: Status = Closed; add closure date'),
            ('x4', 5, 3, 'exc', 'Re-check next daily run'),
            ('d5', 4, 3, 'dec', 'Re-check limit reached?'),
            ('x5', 3, 3, 'exc', 'Reopen follow-up (back to Phase 7)'),
            ('en', 2, 2, 'term', 'Closed; counted in reports')],
           [('st', 'in'), ('in', 'd1'), ('d1', 'd2', 'Yes'), ('d1', 'x1', 'No'), ('d2', 'ap', 'Yes'),
            ('d2', 'x2', 'No'), ('ap', 'cm'), ('cm', 'd3'), ('d3', 'wt', 'Yes'), ('d3', 'x3', 'No'),
            ('wt', 'd4'), ('d4', 'cl', 'Yes'), ('d4', 'd5', 'No'), ('d5', 'x4', 'No'), ('d5', 'x5', 'Yes'),
            ('cl', 'en')])

# ------------------------------------------------------------------ 13 P9
flow_slide('P9', 'Phase 9: Tracker consolidation and reporting', 'P9  |  Req. steps 24-28',
           'Collect latest user trackers, rebuild master and pivots, reconcile with SAP, then send reports and leadership slides',
           [('st', 0, 0, 'term', 'Weekly / scheduled trigger'),
            ('rq', 1, 0, 'bot', 'Email users for latest tracker; wait for files'),
            ('d1', 2, 0, 'dec', 'File received within deadline?'),
            ('sf', 3, 0, 'bot', 'Save to shared folder (per user)'),
            ('d2', 4, 0, 'dec', 'Columns and formats match template?'),
            ('cp', 5, 0, 'bot', 'Copy tracker rows into master'),
            ('x1', 2, 1, 'exc', 'Send reminder; use last version flagged "stale"; alert lead'),
            ('x2', 4, 1, 'exc', 'Auto-map headers and formats; log differences; then copy'),
            ('dp', 5, 1, 'bot', 'Remove duplicates (latest user update wins)'),
            ('pv', 5, 2, 'bot', 'Refresh / rebuild pivot tables'),
            ('d3', 4, 2, 'dec', 'Pivot totals = SAP extract?'),
            ('x3', 4, 3, 'exc', 'Investigate variance; correct; re-run pivots'),
            ('rp', 3, 2, 'bot', 'Copy pivots into report template; add commentary'),
            ('d4', 2, 2, 'dec', 'Commentary reviewed and approved?'),
            ('x4', 2, 3, 'human', 'Reviewer edits commentary'),
            ('sn', 1, 2, 'bot', 'Send to stakeholders (distribution list)'),
            ('sl', 0, 2, 'bot', 'Build ageing trend, top vendors, escalations; prepare slides'),
            ('ld', 0, 3, 'human', 'Review and share with leadership'),
            ('en', 1, 3, 'term', 'End of reporting cycle')],
           [('st', 'rq'), ('rq', 'd1'), ('d1', 'sf', 'Yes'), ('d1', 'x1', 'No'), ('x1', 'sf', '', [(3, 1)]),
            ('sf', 'd2'), ('d2', 'cp', 'Yes'), ('d2', 'x2', 'No'), ('cp', 'dp'), ('x2', 'dp'), ('dp', 'pv'),
            ('pv', 'd3'), ('d3', 'rp', 'Yes'), ('d3', 'x3', 'No'), ('x3', 'pv', '', [(5, 3)]),
            ('rp', 'd4'), ('d4', 'sn', 'Yes'), ('d4', 'x4', 'No'), ('x4', 'rp', '', [(3, 3)]),
            ('sn', 'sl'), ('sl', 'ld'), ('ld', 'en')])

# ------------------------------------------------------------------ 14 P10
flow_slide('P10', 'Phase 10: Productivity reporting and status queries', 'P10  |  Req. steps 29-30',
           'Two independent flows: productivity sheet from all trackers (top) and invoice status replies (bottom)',
           [('st', 0, 0, 'term', 'Week / month-end trigger'),
            ('rt', 1, 0, 'bot', 'Read all user trackers from shared folder'),
            ('d1', 2, 0, 'dec', 'All trackers readable?'),
            ('cn', 3, 0, 'bot', 'Count per user: cases worked, follow-ups sent, closures'),
            ('d2', 4, 0, 'dec', 'Counts reconcile with master?'),
            ('ps', 5, 0, 'bot', 'Prepare productivity sheet; email to managers'),
            ('x1', 2, 1, 'exc', 'Skip user; flag; notify team lead'),
            ('x2', 4, 1, 'exc', 'Flag variance; review before sending'),
            ('st2', 0, 2, 'term', 'Status query email received'),
            ('pq', 1, 2, 'bot', 'Parse invoice # and vendor from email'),
            ('d3', 2, 2, 'dec', 'Invoice # identified?'),
            ('sr', 3, 2, 'bot', 'Search master trackers and mailbox for status'),
            ('d4', 4, 2, 'dec', 'Case found?'),
            ('rp', 5, 2, 'bot', 'Draft reply: status, hold reason, pending with, next date; send'),
            ('x3', 2, 3, 'exc', 'Ask sender for invoice #'),
            ('x4', 4, 3, 'exc', 'Reply "not on hold list"; check VIM; route to AP'),
            ('hr', 5, 3, 'human', 'Human approves reply if case is escalated')],
           [('st', 'rt'), ('rt', 'd1'), ('d1', 'cn', 'Yes'), ('d1', 'x1', 'No'), ('x1', 'cn', '', [(3, 1)]),
            ('cn', 'd2'), ('d2', 'ps', 'Yes'), ('d2', 'x2', 'No'),
            ('st2', 'pq'), ('pq', 'd3'), ('d3', 'sr', 'Yes'), ('d3', 'x3', 'No'), ('sr', 'd4'),
            ('d4', 'rp', 'Yes'), ('d4', 'x4', 'No'), ('rp', 'hr')],
           notes=[(0, 1, 'Lane A: productivity'), (0, 3, 'Lane B: status queries')])

# ------------------------------------------------------------------ 15 Matrix
s = Slide()
header(s, 'Automation scope by phase', 'Summary', 'Mapping of the 30 manual steps to automation approach, human involvement and key decisions')
rows = [['Phase', 'Req. steps', 'Automation approach', 'Human role', 'Key decisions'],
        ['P1 SAP extract', '1-3', 'SAP GUI script / RFC; export; save dated file', 'None (alerts only)', 'Login, access, layout, records, save check'],
        ['P2 Clean and enrich', '4', 'Excel engine: dedup, formats, lookups, flags', 'Review "Unmapped" items', 'Columns, posted docs, code in map, rule match'],
        ['P3 Tag and age', '5-6', 'Lookup vs master; New / Still open / Cleared; buckets', 'None', 'Master found, in master, due date, bucket up'],
        ['P4 Allocate and send', '7-9', 'Allocation rules; leave calendar; per-user files; email', 'User updates own tracker', 'New cases, owner mapped, leave, delivery'],
        ['P5 Investigate', '10-13', 'OCR of invoice, ME23N read, address book search', 'Confirms hold reason and contacts', 'Image, match, PO, GR / balance, contacts'],
        ['P6 First email', '14-16', 'Template email, attach image, send, reply matching', 'Ambiguous replies', 'Duplicate, template, image, send, match'],
        ['P7 Follow-up', '17-21', 'Working-day filter; forward; escalation; read response', 'Manager not found', 'Due, original email, resolved, threshold'],
        ['P8 Resolve and close', '22-23', 'VIM route / approve / release; status check; close', 'Unclear or restricted actions', 'Clear, authority, completed, posted'],
        ['P9 Consolidate', '24-28', 'Collect trackers, master, pivots, reconcile, report', 'Approves commentary, leadership', 'Received, format, totals, approval'],
        ['P10 Productivity / queries', '29-30', 'Counts per user; search and draft status replies', 'Approves escalated replies', 'Readable, reconcile, invoice #, found']]
table(s, 0.4, 1.4, [2.2, 1.0, 4.1, 2.6, 2.7], rows, [0.4] + [0.52] * 10, sz=9.5)
slides.append(s)

# ------------------------------------------------------------------ 16 Exceptions
s = Slide()
header(s, 'Exception handling and controls', 'Controls', 'Applies to every phase; no failure ends silently')
rows = [['Exception', 'Detection', 'Automatic handling', 'Escalation'],
        ['SAP login or access failure', 'Login / T-code error', 'Retry 3x with back-off', 'Alert SAP admin and process owner'],
        ['Zero records or count mismatch', 'Row count vs SAP', 'Log and stop dependent phases', 'Notify process owner'],
        ['Template or mapping gap', 'Header / code not found', 'Default value plus flag ("Unmapped", "Other")', 'Mapping owner emailed'],
        ['Contact not found', 'Address book returns none / many', 'Fallback contact; tag "Verify contact"', 'Human queue'],
        ['Email failure or bounce', 'Send error / NDR', 'Retry 3x; log', 'Alert owner'],
        ['Ambiguous reply match', 'More than one candidate case', 'Park reply', 'Human review queue'],
        ['Action outside bot authority', 'Authority matrix check', 'Reassign to authorised user', 'Team lead'],
        ['Report totals do not match SAP', 'Pivot vs extract reconciliation', 'Hold report; re-run pivots', 'Reviewer investigates']]
table(s, 0.4, 1.4, [3.1, 3.0, 3.6, 2.9], rows, [0.42] + [0.55] * 8, sz=10)
s.text(0.4, 6.3, 12.5, 0.7, 'Controls: credentials in vault only; full run log per case; dedup guard before every email; segregation of duties for VIM actions; '
       'all thresholds held in a configuration sheet.', sz=11, italic=True, color='404040')
slides.append(s)

# ------------------------------------------------------------------ 17 Assumptions
s = Slide()
header(s, 'Configurable parameters, assumptions and open points', 'Next steps', 'Items to confirm with the process owner before build')
s.text(0.4, 1.4, 6.1, 0.35, 'Configurable parameters (defaults)', sz=14, bold=True, color='1F3864')
s.text(0.4, 1.8, 6.1, 4.9,
       '• Run schedule: daily 07:00; consolidation weekly\n'
       '• Company codes in scope and VIM layout name\n'
       '• Ageing buckets: 0-30, 31-60, 61-90, 91-120, 120+ days\n'
       '• Follow-up trigger: 1st email older than 3 working days\n'
       '• Escalation trigger: after 2nd follow-up with no resolution (default, to confirm)\n'
       '• Retry count: 3 for SAP, file and email actions\n'
       '• Allocation matrix: region, company code, team, backup\n'
       '• Leave calendar source and holiday calendar\n'
       '• Email templates per hold reason; escalation list\n'
       '• Report distribution lists',
       sz=11, color='222222', lsp=110000)
s.text(6.9, 1.4, 6.0, 0.35, 'Assumptions and open points', sz=14, bold=True, color='1F3864')
s.text(6.9, 1.8, 6.0, 4.9,
       '• Bot has a service account for SAP and VIM, with read access to ME23N\n'
       '• Emails sent from a delegated or shared mailbox instead of personal mailboxes (confirm)\n'
       '• Release or approval in VIM is limited to actions the authority matrix allows\n'
       '• The bot checks the posted status again on each daily run; it does not wait inside one run\n'
       '• Users keep working in their own tracker, which the bot reads back from the shared folder\n'
       '• The escalation threshold is not stated in the requirement; the default above needs sign-off\n'
       '• Requirement lines were numbered 1-30 in the order given',
       sz=11, color='222222', lsp=110000)
slides.append(s)

save('/projects/sandbox/VIM_Automation_Solution_Design.pptx', slides)
print('slides', len(slides))
for w in pptlib.WARN:
    print('WARN', w)
