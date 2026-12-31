"""Builds Blocked_Invoice_Automation_SDD.pptx (python-pptx). Run: python build_sdd_deck.py"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

NAVY = RGBColor(0x1F, 0x38, 0x64); ACC = RGBColor(0x5B, 0xC0, 0xDE)
DARK = RGBColor(0x26, 0x26, 0x26); GREY = RGBColor(0x59, 0x59, 0x59)
WHITE = RGBColor(255, 255, 255)
STYLE = {  # fill, border
    'start': (NAVY, NAVY), 'end': (NAVY, NAVY),
    'bot': (RGBColor(0xDC, 0xEE, 0xF8), RGBColor(0x2E, 0x75, 0xB6)),
    'human': (RGBColor(0xFF, 0xF2, 0xCC), RGBColor(0xBF, 0x90, 0x00)),
    'dec': (RGBColor(0xFF, 0xD9, 0x66), RGBColor(0xBF, 0x90, 0x00)),
    'exc': (RGBColor(0xF8, 0xD7, 0xDA), RGBColor(0xC0, 0x00, 0x00)),
    'manual': (RGBColor(0xED, 0xED, 0xED), RGBColor(0x7F, 0x7F, 0x7F)),
}
prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
TOTAL = []  # slide counter


def tb(s, x, y, w, h, text, size=11, bold=False, color=DARK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    t = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = t.text_frame
    tf.word_wrap = True; tf.vertical_anchor = anchor
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'): setattr(tf, m, Inches(0.03))
    lines = text if isinstance(text, list) else [text]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align; r = p.add_run(); r.text = ln
        r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = color; r.font.name = 'Calibri'
    return t


def slide(title, subtitle=None, legend=False):
    s = prs.slides.add_slide(BLANK); TOTAL.append(s)
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.78))
    bar.fill.solid(); bar.fill.fore_color.rgb = NAVY; bar.line.fill.background()
    acc = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(0.78), prs.slide_width, Inches(0.05))
    acc.fill.solid(); acc.fill.fore_color.rgb = ACC; acc.line.fill.background()
    tb(s, 0.4, 0.08, 10.5, 0.4, title, 22, True, WHITE)
    if subtitle: tb(s, 0.4, 0.46, 12, 0.3, subtitle, 11, False, RGBColor(0xDD, 0xEA, 0xF5))
    tb(s, 0.4, 7.15, 8, 0.25, 'SDD | Blocked Invoice Reports Automation & R-Block Case Management | Draft v0.1', 8, False, GREY)
    tb(s, 12.2, 7.15, 0.8, 0.25, str(len(TOTAL)), 8, False, GREY, PP_ALIGN.RIGHT)
    if legend: draw_legend(s)
    return s


def draw_legend(s):
    items = [('bot', 'Automated (BOT)'), ('human', 'Manual (HUMAN)'), ('dec', 'Decision'),
             ('exc', 'Exception'), ('manual', 'AS-IS manual step')]
    x = 7.6
    for k, lab in items:
        r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE if k != 'dec' else MSO_SHAPE.DIAMOND, Inches(x), Inches(0.9), Inches(0.22), Inches(0.16))
        r.fill.solid(); r.fill.fore_color.rgb = STYLE[k][0]; r.line.color.rgb = STYLE[k][1]; r.line.width = Pt(0.75)
        tb(s, x + 0.25, 0.86, 1.1, 0.25, lab, 8, False, GREY); x += 1.12 if k != 'manual' else 1.3


# ---------------- tables / bullets ----------------
def table(s, x, y, w, colw, rows, size=10, rowh=0.3, hdr=NAVY):
    n = len(rows); m = len(rows[0])
    gs = s.shapes.add_table(n, m, Inches(x), Inches(y), Inches(w), Inches(rowh * n))
    t = gs.table
    for j, cw in enumerate(colw): t.columns[j].width = Inches(cw)
    for i, row in enumerate(rows):
        t.rows[i].height = Inches(rowh)
        for j, val in enumerate(row):
            c = t.cell(i, j); c.text = ''
            c.margin_left = c.margin_right = Inches(0.06); c.margin_top = c.margin_bottom = Inches(0.025)
            p = c.text_frame.paragraphs[0]; r = p.add_run(); r.text = str(val)
            r.font.size = Pt(size); r.font.name = 'Calibri'
            c.fill.solid()
            if i == 0:
                c.fill.fore_color.rgb = hdr; r.font.bold = True; r.font.color.rgb = WHITE
            else:
                c.fill.fore_color.rgb = RGBColor(0xF2, 0xF6, 0xFA) if i % 2 == 0 else WHITE
                r.font.color.rgb = DARK
    return t


def bullets(s, x, y, w, h, items, size=12, title=None):
    if title:
        tb(s, x, y, w, 0.3, title, size + 1, True, NAVY); y += 0.34; h -= 0.34
    t = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf = t.text_frame; tf.word_wrap = True
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        r = p.add_run(); r.text = '\u2022 ' + it; r.font.size = Pt(size); r.font.color.rgb = DARK; r.font.name = 'Calibri'
        p.space_after = Pt(4)


def box(s, x, y, w, h, text, fill, line, size=10, bold=False, color=DARK, shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    b = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    b.fill.solid(); b.fill.fore_color.rgb = fill; b.line.color.rgb = line; b.line.width = Pt(1)
    tf = b.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for m in ('margin_left', 'margin_right'): setattr(tf, m, Inches(0.05))
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    lines = text if isinstance(text, list) else [text]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = ln; r.font.size = Pt(size); r.font.bold = bold if i == 0 else False
        r.font.color.rgb = color; r.font.name = 'Calibri'
    return b


# ---------------- flow engine ----------------
X0, PX, Y0, PY = 1.3, 2.1, 1.55, 2.5
BW, BH, DW, DH, BRH = 1.72, 0.8, 1.95, 1.0, 0.72


class Flow:
    def __init__(self, s):
        self.s = s; self.n = {}; self.segs = []

    def node(self, id, col, row, kind, text, x=None, y=None, w=None, h=None):
        cx = x if x is not None else X0 + col * PX
        cy = y if y is not None else Y0 + row * PY
        if kind == 'dec': w = w or DW; h = h or DH
        else: w = w or BW; h = h or (BRH if kind in ('exc',) or (row % 1) else BH)
        l, t = cx - w / 2, cy - h / 2
        if kind == 'dec':
            sh = box(self.s, l, t, w, h, text, *STYLE[kind], size=8, shape=MSO_SHAPE.DIAMOND)
            sh.text_frame.margin_left = sh.text_frame.margin_right = Inches(0.0)
        elif kind in ('start', 'end'):
            sh = box(self.s, l, t, w, h, text, *STYLE[kind], size=9, bold=True, color=WHITE, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            sh.adjustments[0] = 0.5
        else:
            sh = box(self.s, l, t, w, h, text, *STYLE[kind], size=8.5)
            sh.adjustments[0] = 0.12
        self.n[id] = dict(cx=cx, cy=cy, w=w, h=h, kind=kind)

    # anchors
    def L(self, i): n = self.n[i]; return (n['cx'] - n['w'] / 2, n['cy'])
    def R(self, i): n = self.n[i]; return (n['cx'] + n['w'] / 2, n['cy'])
    def T(self, i): n = self.n[i]; return (n['cx'], n['cy'] - n['h'] / 2)
    def B(self, i): n = self.n[i]; return (n['cx'], n['cy'] + n['h'] / 2)

    def line(self, pts, label=None, lpos=None, ends=(None, None)):
        for k in range(len(pts) - 1):
            (x1, y1), (x2, y2) = pts[k], pts[k + 1]
            c = self.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
            c.line.color.rgb = RGBColor(0x40, 0x40, 0x40); c.line.width = Pt(1.25)
            if k == len(pts) - 2:
                ln = c.line._get_or_add_ln()
                te = etree.SubElement(ln, qn('a:tailEnd')); te.set('type', 'triangle'); te.set('w', 'med'); te.set('len', 'med')
            self.segs.append(((x1, y1), (x2, y2), ends))
        if label:
            if lpos is None:
                (x1, y1), (x2, y2) = pts[0], pts[1]
                lpos = ((x1 + x2) / 2 - 0.2, (y1 + y2) / 2 - 0.23) if abs(y1 - y2) < 1e-6 else ((x1 + x2) / 2 + 0.04, (y1 + y2) / 2 - 0.1)
            tb(self.s, lpos[0], lpos[1], 0.9, 0.22, label, 8, True, RGBColor(0x9C, 0x00, 0x06) if label.lower().startswith('no') else RGBColor(0x37, 0x56, 0x23))

    def E(self, a, b, mode='h', label=None, pts=None, lpos=None, ret_y=None):
        ends = (a, b)
        if mode == 'h':
            right = self.n[b]['cx'] > self.n[a]['cx']
            p1 = self.R(a) if right else self.L(a); p2 = self.L(b) if right else self.R(b)
            self.line([p1, (p2[0], p1[1])], label, lpos, ends)
        elif mode == 'v':
            down = self.n[b]['cy'] > self.n[a]['cy']
            p1 = self.B(a) if down else self.T(a); p2 = self.T(b) if down else self.B(b)
            self.line([p1, (p1[0], p2[1])], label, lpos, ends)
        elif mode == 'rejoin':
            p1 = self.R(a); p2 = self.B(b); self.line([p1, (p2[0], p1[1]), p2], label, lpos, ends)
        elif mode == 'back':
            p1 = self.L(a); p2 = self.B(b); self.line([p1, (p2[0], p1[1]), p2], label, lpos, ends)
        elif mode == 'ret':
            p1 = self.R(a); p2 = self.T(b)
            ry = ret_y if ret_y is not None else self.n[a]['cy'] + 1.8
            self.line([p1, (12.95, p1[1]), (12.95, ry), (p2[0], ry), p2], label, lpos, ends)
        elif mode == 'pts':
            self.line(pts, label, lpos, ends)

    def check(self, name):
        for (p1, p2, ends) in self.segs:
            for id, n in self.n.items():
                if id in ends: continue
                l, r, t, b = n['cx'] - n['w'] / 2, n['cx'] + n['w'] / 2, n['cy'] - n['h'] / 2, n['cy'] + n['h'] / 2
                x1, x2 = sorted((p1[0], p2[0])); y1, y2 = sorted((p1[1], p2[1]))
                if x2 > l + 0.02 and x1 < r - 0.02 and y2 > t + 0.02 and y1 < b - 0.02:
                    print(f'  WARN [{name}] segment {p1}->{p2} crosses node {id}')


def rows3(f, r):  # ret y for row r
    return Y0 + r * PY + 1.75


# ====================== SLIDES ======================
# 1 Title
s = prs.slides.add_slide(BLANK); TOTAL.append(s)
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height); bg.fill.solid(); bg.fill.fore_color.rgb = NAVY; bg.line.fill.background()
ac = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(3.55), prs.slide_width, Inches(0.07)); ac.fill.solid(); ac.fill.fore_color.rgb = ACC; ac.line.fill.background()
tb(s, 0.8, 1.6, 11.5, 0.9, 'Solution Design Document', 40, True, WHITE)
tb(s, 0.8, 2.5, 11.5, 0.9, 'Blocked Invoice Reports Automation and R-Block Case Management', 24, False, ACC)
tb(s, 0.8, 3.9, 11.5, 1.6, ['AS-IS and TO-BE process flows | Automation scope | Architecture | Rules | Testing',
                            'Source: Blocked_Invoice_Requirements_9_Section_BRD.docx (Draft for business validation)',
                            'Version 0.1 Draft'], 14, False, WHITE)

# 2 Executive summary
s = slide('Executive Summary', 'What the BRD asks for and what this design delivers')
bullets(s, 0.4, 1.0, 6.2, 5.8, [
    'Stream A: Packaging, Raw Material and TP blocked-invoice reports are built by hand with Excel VBA macros and refreshed about every two weeks.',
    'Stream B: the daily R-block tracker (reconcile, classify, age, allocate, consolidate) is built by copy, VLOOKUP and manual SAP extracts.',
    'Design principle: automate deterministic, repetitive work. Keep allocation, hold-reason diagnosis and follow-up recipient choice with people.',
    'Every unapproved BRD rule becomes a configurable parameter with a proposed default, and every failed lookup is logged instead of failing silently.',
    'Delivery in three phases. Phase 1 gives the daily core without new SAP or SharePoint integration.',
], 12, 'Context and approach')
table(s, 6.9, 1.05, 6.05, [1.35, 2.35, 2.35], [
    ['Area', 'AS-IS', 'TO-BE'],
    ['Reports (A)', 'About 2-week refresh; 30-40 min manual SAP extract', 'Daily or on-demand unattended run'],
    ['R-block (B)', 'Daily copy, VLOOKUP, SAP lookups, pivot and trend edits', 'Automated build, classification, actionability, aging'],
    ['Allocation', 'Manual filter and diff against prior file', 'New actionable cases appended; assignee stays manual'],
    ['Consolidation', '13-14 team returns merged by hand', 'Automated merge on VIM Document (Phase 2)'],
    ['Audit', 'No systematic trail', 'Run log, row counts, exception register'],
], 10, 0.62)

# 3 Scope
s = slide('Scope and Boundaries', 'From BRD Section 2')
bullets(s, 0.4, 1.0, 6.2, 5.8, [
    'Stream A: validate 5 inputs; load tabs; run macros; enrich blank owners; TP rework correction; remove cancelled rows; escalation/helper columns; MB51 batch check; refresh 5 pivots/charts; publish dated output; log and notify.',
    'Stream A phase 1 reads files placed manually. SharePoint auto-download and SAP Delivery extract are later-mode.',
    'Stream B: filter Accenture/R-block; roll prior tracker; move released cases to Completed; append new cases by VIM Document; classify POs; EKET delivery dates; actionability, aging, accountability, buckets; pivots and Trends.',
    'Stream B: allocation-ready sheets (new actionable cases only) and consolidation of team returns.',
    'Conditional: requester / MRP / quality contact columns by PO, after mappings are approved.',
], 11, 'In scope')
bullets(s, 6.9, 1.0, 6.0, 5.8, [
    'Prakash\'s upstream AP backlog extract and tracker.',
    'Assigning staff, affiliate/vendor workload balancing, reallocation.',
    'Automated root-cause diagnosis, SAP investigation judgment, choice of follow-up recipient without an approved scenario matrix.',
    'Automatic follow-up email or reminder workflow (parked; CSS may cover; boundary to confirm).',
    'Quality POC lookup where no authoritative mapping exists; unresolved owners stay blank.',
    'Changes to the scheduled SAP source-report generation.',
], 11, 'Out of scope')

# 4 Automation matrix A
s = slide('Automation Scope: Stream A (Macro Reports)', 'Each BRD step classified for automation; phase shows when it is delivered')
table(s, 0.4, 1.0, 12.5, [0.9, 3.5, 2.0, 0.7, 5.4], [
    ['BRD step', 'Activity', 'Class', 'Phase', 'Notes'],
    ['A01-A02', 'Collect 5 inputs from agreed folder', 'Automate', '1', 'Manual drop in phase 1'],
    ['A02', 'Auto-download latest files from SharePoint', 'Automate (later)', '2', 'Graph API or Power Automate'],
    ['A02', 'SAP Delivery extract (30-40 min)', 'Automate (later)', '2', 'Needs SAP scripting access; not confirmed for initial release'],
    ['A02', 'Input validation (exists, headers, content, currency)', 'Automate', '1', 'Fail fast and name the missing item'],
    ['A03-A05', 'Load tabs, run date, plant numeric, macro sequence', 'Automate', '1', 'Reuse existing VBA logic or reimplement; verify macro names and order'],
    ['A06', 'Blank Owner Name lookup (SQVI, ME23N)', 'Automate (assisted)', '1', 'Unresolved owners stay blank and are logged'],
    ['A07-A09', 'Output file, TP rework fix, cancelled rows, helper/escalation columns', 'Automate', '1', 'Column positions AE/AF/AG to verify'],
    ['A10', 'MB51 movement 101 batch check', 'Automate', '1', 'Unmatched highlighted red'],
    ['A11', 'Re-point and refresh 5 pivots/charts', 'Automate', '1', ''],
    ['A12', 'Save dated output, log, notify', 'Automate', '1', 'AP Governance report-type/month folder'],
], 10, 0.46)

# 5 Automation matrix B
s = slide('Automation Scope: Stream B (Daily R-Block)', 'Automate the deterministic steps; keep judgment with the team')
table(s, 0.4, 1.0, 12.5, [0.9, 3.5, 2.2, 0.7, 5.2], [
    ['BRD step', 'Activity', 'Class', 'Phase', 'Notes'],
    ['B01-B05', 'Filter R-block, roll tracker, reconcile by VIM Document, populate fields', 'Automate', '1', 'Completed archive and no duplicates'],
    ['B06', 'PO classification by prefix', 'Automate', '1', 'Unknown goes to review queue'],
    ['B07', 'EKET delivery dates (SE16N)', 'Automate', '1', 'Rule needed for missing or multiple lines'],
    ['B08-B09', 'Actionability, aging, buckets, Genpact tag, USD flag', 'Automate', '1', 'Direct rule needs sign-off'],
    ['B10-B11', 'Pivots and weekly Trends', 'Automate', '1', 'Mon-Fri view'],
    ['B12', 'Allocation-ready sheet', 'Automate', '1', 'Append newly actionable only; assignee blank'],
    ['B13', 'Assign cases to team members', 'Manual', 'n/a', 'Out of scope per BRD'],
    ['B14', 'Investigate hold reason in SAP/VIM', 'Manual', 'n/a', 'Human judgment'],
    ['B14', 'Candidate contact columns (requester, MRP, quality)', 'Conditional automate', '3', 'After mapping sign-off'],
    ['B15', 'Follow-up emails', 'Manual (CSS may cover)', 'n/a', 'Reminder workflow parked'],
    ['B16', 'Consolidate team returns and dashboard', 'Automate', '2', 'Needs standard return template'],
], 10, 0.43)

# 6 Phasing
s = slide('Phasing Roadmap', 'Value first, integrations later')
for i, (ttl, items) in enumerate([
    ('Phase 1: Core', ['Stream A with manual input drop', 'Stream B daily build (B01-B12)', 'Run log, exception register, notifications', 'Config-driven rules with proposed defaults', 'Parallel run against manual output']),
    ('Phase 2: Extended', ['SharePoint auto-pickup of inputs', 'SAP Delivery extract automation', 'Team-return consolidation and dashboard (B16)', 'Standard return template']),
    ('Phase 3: Conditional', ['Contact enrichment (requester, MRP, quality)', 'Only after field provenance and decision rules are approved', 'CSS integration if confirmed', 'No duplication of CSS reminders'])]):
    x = 0.4 + i * 4.2
    box(s, x, 1.1, 4.0, 0.6, ttl, NAVY, NAVY, 16, True, WHITE)
    bullets(s, x + 0.1, 1.85, 3.8, 4.5, items, 12)

# 7 AS-IS A
s = slide('AS-IS: Stream A Macro Report Preparation', 'Manual, about every two weeks, per report type (Packaging, Raw Material, TP)', True)
f = Flow(s)
f.node('s', 0, 0, 'start', 'Start: report cycle (~2 weeks)')
f.node('a1', 1, 0, 'manual', 'Open SharePoint folders; collect Agreement, Prices, Report')
f.node('a2', 2, 0, 'manual', 'Run SAP Delivery extract manually (30-40 min); fetch Previous report')
f.node('d1', 3, 0, 'dec', '5 inputs available and current?')
f.node('x1', 3, 0.52, 'manual', 'Chase / re-download files')
f.node('a3', 4, 0, 'manual', 'Paste 5 tabs into macro workbook; set run date; plant numeric')
f.node('a4', 5, 0, 'manual', 'Run macros in sequence')
f.node('d2', 0, 1, 'dec', 'Blank Owner Names?')
f.node('x2', 0, 1.52, 'manual', 'Manual SQVI / ME23N lookups; update master; blanks left')
f.node('a5', 1, 1, 'manual', 'Create output workbook')
f.node('d3', 2, 1, 'dec', 'Report type = TP?')
f.node('x3', 2, 1.52, 'manual', 'Fix rework material via ME23N')
f.node('a6', 3, 1, 'manual', 'Remove cancelled rows; add helper/escalation cols; MB51 export, batch lookup')
f.node('d4', 4, 1, 'dec', 'Batch matched?')
f.node('x4', 4, 1.52, 'manual', 'Highlight red')
f.node('a7', 5, 1, 'manual', 'Re-point and refresh 5 pivots / charts')
f.node('a8', 0, 2, 'manual', 'Save dated file to AP Governance; email stakeholders manually')
f.node('e', 1, 2, 'end', 'End')
for a, b in [('s', 'a1'), ('a1', 'a2'), ('a2', 'd1')]: f.E(a, b)
f.E('d1', 'a3', 'h', 'Yes'); f.E('d1', 'x1', 'v', 'No'); f.E('x1', 'a1', 'back'); f.E('a3', 'a4')
f.E('a4', 'd2', 'ret', ret_y=rows3(f, 0))
f.E('d2', 'a5', 'h', 'No'); f.E('d2', 'x2', 'v', 'Yes'); f.E('x2', 'a5', 'rejoin')
f.E('a5', 'd3'); f.E('d3', 'a6', 'h', 'No'); f.E('d3', 'x3', 'v', 'Yes'); f.E('x3', 'a6', 'rejoin')
f.E('a6', 'd4'); f.E('d4', 'a7', 'h', 'Yes'); f.E('d4', 'x4', 'v', 'No'); f.E('x4', 'a7', 'rejoin')
f.E('a7', 'a8', 'ret', ret_y=rows3(f, 1)); f.E('a8', 'e'); f.check('asis-A')

# 8 AS-IS B
s = slide('AS-IS: Stream B Daily R-Block Process', 'Daily, manual copy / lookup / reconcile / allocate / consolidate', True)
f = Flow(s)
f.node('s', 0, 0, 'start', 'Start: daily')
f.node('b1', 1, 0, 'manual', 'Receive Prakash AP backlog extract')
f.node('b2', 2, 0, 'manual', 'Filter Responsibility = Accenture and Payment Block = R')
f.node('b3', 3, 0, 'manual', 'Copy prior-day tracker to new dated workbook')
f.node('d1', 4, 0, 'dec', 'Previous case still in R-block?')
f.node('x1', 4, 0.52, 'manual', 'Move to Completed; remove from Data')
f.node('b4', 5, 0, 'manual', 'Compare current VIM Documents with tracker')
f.node('d2', 0, 1, 'dec', 'New VIM Document?')
f.node('x2', 0, 1.52, 'manual', 'Append new case at bottom of Data')
f.node('b5', 1, 1, 'manual', 'Populate fields; classify PO by prefix (35/45/55/*)')
f.node('d3', 2, 1, 'dec', 'Category known?')
f.node('x3', 2, 1.52, 'manual', 'Send for business review')
f.node('b6', 3, 1, 'manual', 'SE16N EKET lookup (Multiple PO excluded); VLOOKUP')
f.node('b7', 4, 1, 'manual', 'Compute actionability, aging, accountability, flags, buckets')
f.node('b8', 5, 1, 'manual', 'Update pivot ranges, refresh; copy Trends manually')
f.node('c1', 0, 2, 'manual', 'Filter actionable; diff vs previous allocation by hand')
f.node('c2', 1, 2, 'human', 'Manager assigns cases manually')
f.node('c3', 2, 2, 'human', 'Members investigate SAP/VIM; follow up')
f.node('c4', 3, 2, 'human', 'Return EOD sheets by email / Teams')
f.node('c5', 4, 2, 'manual', 'Consolidate 13-14 returns manually')
f.node('e', 5, 2, 'end', 'End')
f.E('s', 'b1'); f.E('b1', 'b2'); f.E('b2', 'b3'); f.E('b3', 'd1')
f.E('d1', 'b4', 'h', 'Yes: keep'); f.E('d1', 'x1', 'v', 'No'); f.E('x1', 'b4', 'rejoin')
f.E('b4', 'd2', 'ret', ret_y=rows3(f, 0))
f.E('d2', 'b5', 'h', 'No: tracked'); f.E('d2', 'x2', 'v', 'Yes'); f.E('x2', 'b5', 'rejoin')
f.E('b5', 'd3'); f.E('d3', 'b6', 'h', 'Yes'); f.E('d3', 'x3', 'v', 'No'); f.E('x3', 'b6', 'rejoin')
f.E('b6', 'b7'); f.E('b7', 'b8'); f.E('b8', 'c1', 'ret', ret_y=rows3(f, 1))
for a, b in [('c1', 'c2'), ('c2', 'c3'), ('c3', 'c4'), ('c4', 'c5'), ('c5', 'e')]: f.E(a, b)
f.check('asis-B')

# 9 Pain points to design response
s = slide('AS-IS Pain Points and TO-BE Response', 'BRD Section 7 mapped to the design')
table(s, 0.4, 1.0, 12.5, [5.6, 6.9], [
    ['Pain point (AS-IS)', 'TO-BE design response'],
    ['Three reports built by hand; refreshed about every two weeks', 'Scheduled or on-demand run per report type; same logic every time'],
    ['SAP Delivery extract takes 30-40 minutes; knowledge sits with one person', 'Phase 2 scripted extract; documented, configurable'],
    ['Stale or wrong latest-file selection', 'Input validation of presence, headers and file date; run stops with a named error'],
    ['Repeated SAP lookups for blank Owner Names; missing Quality POC', 'Lookup order automated; unresolved owners left blank and logged (E03)'],
    ['Batch mismatches need manual attention', 'MB51 batch check in bulk; unmatched rows red and counted (E04)'],
    ['Daily copy, VLOOKUP, number conversion, pivot range and trend edits', 'Single automated pipeline with config-driven rules'],
    ['Prior vs current reconciliation must keep comments', 'Set difference by VIM Document; history preserved; released cases archived'],
    ['Allocation depends on country, vendor, workload', 'Bot prepares data only; assignee left blank for the business'],
    ['13-14 returns consolidated by hand', 'Standard return template and automated merge (Phase 2)'],
    ['No complete approved scenario or contact matrix', 'Hold-reason and recipient stay manual; contacts only as candidates (Phase 3)'],
], 10, 0.5)

# 10 TO-BE A part 1
s = slide('TO-BE: Stream A Part 1, Inputs and Owner Enrichment', 'Automated report generation; humans only review exceptions', True)
f = Flow(s)
f.node('s', 0, 0, 'start', 'Trigger: schedule or on-demand')
f.node('t1', 1, 0, 'bot', 'Load run config; collect 5 inputs (Ph2: auto-download from SharePoint)')
f.node('d1', 2, 0, 'dec', '5 inputs present, headers valid, file current?')
f.node('x1', 2, 0.52, 'exc', 'Log, notify owner, stop run (E01)')
f.node('t2', 3, 0, 'bot', 'Delivery: use supplied file (Ph1) or SAP extract (Ph2)')
f.node('t3', 4, 0, 'bot', 'Load tabs; set run date; plant to numeric')
f.node('t4', 5, 0, 'bot', 'Execute macro sequence or equivalent logic')
f.node('d2', 0, 1, 'dec', 'Blank Owner Names?')
f.node('x2', 0, 1.52, 'bot', 'SQVI (MRP); ME23N PG (GSR) / Requisitioner (Indirect); unresolved stays blank, logged (E03)')
f.node('t5', 1, 1, 'bot', 'Apply results; update stakeholder master')
f.node('n', 2, 1, 'end', 'Next: Build and publish')
f.E('s', 't1'); f.E('t1', 'd1'); f.E('d1', 't2', 'h', 'Yes'); f.E('d1', 'x1', 'v', 'No'); f.E('t2', 't3'); f.E('t3', 't4')
f.E('t4', 'd2', 'ret', ret_y=rows3(f, 0))
f.E('d2', 't5', 'h', 'No'); f.E('d2', 'x2', 'v', 'Yes'); f.E('x2', 't5', 'rejoin'); f.E('t5', 'n')
f.check('tobe-A1')

# 11 TO-BE A part 2
s = slide('TO-BE: Stream A Part 2, Build, Validate and Publish', 'TP-specific correction, batch check, pivots, publish', True)
f = Flow(s)
f.node('s', 0, 0, 'start', 'From Part 1')
f.node('t1', 1, 0, 'bot', 'Create output workbook')
f.node('d1', 2, 0, 'dec', 'Report type = TP?')
f.node('x1', 2, 0.52, 'bot', 'Correct rework material from next valid PO line (ME23N)')
f.node('t2', 3, 0, 'bot', 'Remove cancelled rows; add helper, escalation and batch columns; MB51 101 lookup')
f.node('d2', 4, 0, 'dec', 'Batch matched?')
f.node('x2', 4, 0.52, 'exc', 'Highlight red; count in run log (E04)')
f.node('t3', 5, 0, 'bot', 'Re-point 5 pivots; refresh pivots and charts; date headers')
f.node('d3', 0, 1, 'dec', 'Output validation passed? (row counts, pivot totals)')
f.node('x3', 0, 1.52, 'exc', 'Quarantine file; alert (E08)')
f.node('t4', 1, 1, 'bot', 'Save dated file to AP Governance report-type / month folder')
f.node('t5', 2, 1, 'bot', 'Write run log; send summary and exception notice')
f.node('h1', 3, 1, 'human', 'Review exceptions; update mappings if needed')
f.node('e', 4, 1, 'end', 'End')
f.E('s', 't1'); f.E('t1', 'd1'); f.E('d1', 't2', 'h', 'No'); f.E('d1', 'x1', 'v', 'Yes'); f.E('x1', 't2', 'rejoin')
f.E('t2', 'd2'); f.E('d2', 't3', 'h', 'Yes'); f.E('d2', 'x2', 'v', 'No'); f.E('x2', 't3', 'rejoin')
f.E('t3', 'd3', 'ret', ret_y=rows3(f, 0)); f.E('d3', 't4', 'h', 'Yes'); f.E('d3', 'x3', 'v', 'No')
f.E('t4', 't5'); f.E('t5', 'h1'); f.E('h1', 'e'); f.check('tobe-A2')

# 12 TO-BE B part 1
s = slide('TO-BE: Stream B Part 1, Reconcile and Classify', 'Daily after the Prakash extract lands; key is VIM Document', True)
f = Flow(s)
f.node('s', 0, 0, 'start', 'Trigger: daily, extract available')
f.node('d0', 1, 0, 'dec', 'Extract and prior tracker present, headers valid?')
f.node('x0', 1, 0.52, 'exc', 'Alert; retry or stop (E01)')
f.node('t1', 2, 0, 'bot', 'Filter Responsibility = Accenture AND Payment Block = R')
f.node('t2', 3, 0, 'bot', 'Copy prior tracker to dated workbook')
f.node('d1', 4, 0, 'dec', 'Previous case still in R-block?')
f.node('x1', 4, 0.52, 'bot', 'Move to Completed; remove from Data')
f.node('t3', 5, 0, 'bot', 'Compare current extract with active cases')
f.node('d2', 0, 1, 'dec', 'VIM Document already active?')
f.node('x2', 0, 1.52, 'bot', 'Append new case; fill extract fields')
f.node('t4', 1, 1, 'bot', 'Classify PO: 35 Indirect, 45 Direct, 55 Scheduling, * / 41 Multiple')
f.node('d3', 2, 1, 'dec', 'Category known?')
f.node('x3', 2, 1.52, 'exc', 'Review queue; non-actionable until resolved (E05)')
f.node('t5', 3, 1, 'bot', 'Normalize PO number formats')
f.node('t6', 4, 1, 'bot', 'Bulk SE16N EKET extract (Multiple PO excluded)')
f.node('n', 5, 1, 'end', 'Next: Actionability')
f.E('s', 'd0'); f.E('d0', 't1', 'h', 'Yes'); f.E('d0', 'x0', 'v', 'No'); f.E('t1', 't2'); f.E('t2', 'd1')
f.E('d1', 't3', 'h', 'Yes: keep'); f.E('d1', 'x1', 'v', 'No'); f.E('x1', 't3', 'rejoin')
f.E('t3', 'd2', 'ret', ret_y=rows3(f, 0))
f.E('d2', 't4', 'h', 'Yes: skip dup'); f.E('d2', 'x2', 'v', 'No'); f.E('x2', 't4', 'rejoin')
f.E('t4', 'd3'); f.E('d3', 't5', 'h', 'Yes'); f.E('d3', 'x3', 'v', 'No'); f.E('x3', 't5', 'rejoin')
f.E('t5', 't6'); f.E('t6', 'n'); f.check('tobe-B1')

# 13 TO-BE B part 2 (decision tree)
s = slide('TO-BE: Stream B Part 2, Actionability Decision Logic', 'Rules are config-driven; Direct rule and EKET fallbacks need business sign-off', True)
f = Flow(s)
f.node('s', 0, 0, 'start', 'EKET dates merged to cases', x=0.9, y=3.7)
f.node('d1', 0, 0, 'dec', 'One valid delivery date?', x=2.9, y=3.7)
f.node('x1', 0, 0, 'exc', 'Apply eket rule: missing = flag; multiple = earliest (E06)', x=2.9, y=5.55, h=0.8)
f.node('d2', 0, 0, 'dec', 'PO category?', x=5.3, y=3.7)
f.node('sc', 0, 0, 'bot', 'Scheduling: actionable; date = posting date; owner = Accenture Ops', x=8.3, y=1.5, w=2.4, h=0.8)
f.node('mp', 0, 0, 'bot', 'Multiple PO: actionable; date = posting date; owner = CC', x=8.3, y=2.65, w=2.4, h=0.8)
f.node('di', 0, 0, 'dec', 'Due date < report date?', x=7.7, y=4.0, w=2.1)
f.node('rin', 0, 0, 'bot', 'Indirect: actionable; date = due date; owner = CC', x=10.35, y=4.0, w=2.3, h=0.8)
f.node('dd', 0, 0, 'dec', 'Due < report date AND delivery cutoff met?', x=7.7, y=5.6, w=2.4, h=1.15)
f.node('rdi', 0, 0, 'bot', 'Direct: actionable; date = MAX(due, delivery - 30d); owner = CC', x=10.35, y=5.6, w=2.3, h=0.8)
f.node('na', 0, 0, 'exc', 'Non-actionable: date, aging, owner = NA', x=12.0, y=2.9, w=1.5, h=0.9)
f.E('s', 'd1', 'h'); f.E('d1', 'd2', 'h', 'Yes'); f.E('d1', 'x1', 'v', 'No'); f.E('x1', 'd2', 'pts', pts=[f.R('x1'), (5.3, 5.55), f.B('d2')])
xm = 6.4
f.line([f.R('d2'), (xm, 3.7), (xm, 1.5), f.L('sc')], 'Scheduling', (6.45, 1.28), ('d2', 'sc'))
f.line([f.R('d2'), (xm, 3.7), (xm, 2.65), f.L('mp')], 'Multiple', (6.45, 2.43), ('d2', 'mp'))
f.line([f.R('d2'), (xm, 3.7), (xm, 4.0), f.L('di')], 'Indirect', (6.45, 3.78), ('d2', 'di'))
f.line([(xm, 3.7), (xm, 5.6), f.L('dd')], 'Direct', (6.45, 4.9), ('d2', 'dd'))
f.E('di', 'rin', 'h', 'Yes'); f.E('dd', 'rdi', 'h', 'Yes')
# No paths into the NA box
f.line([f.B('di'), (7.7, 4.85), (12.0, 4.85), (12.0, 3.35)], 'No', (7.75, 4.62), ('di', 'na'))
f.line([f.B('dd'), (7.7, 6.5), (12.0, 6.5), (12.0, 3.35)], None, None, ('dd', 'na'))
tb(s, 7.75, 6.28, 0.5, 0.22, 'No', 8, True, RGBColor(0x9C, 0x00, 0x06))
tb(s, 0.4, 6.75, 12.4, 0.35, 'All outcomes then feed aging, buckets and flags (next slide). Report date = business date of the run.', 10, False, GREY)
f.check('tobe-B2')

# 14 TO-BE B part 3
s = slide('TO-BE: Stream B Part 3, Reporting, Allocation and Consolidation', 'Bot prepares data; people assign, investigate and follow up', True)
f = Flow(s)
f.node('s', 0, 0, 'start', 'From actionability')
f.node('t1', 1, 0, 'bot', 'Aging = report date - actionable date; buckets 0-5, 6-10, >10; Genpact tag; USD 5K flag')
f.node('t2', 2, 0, 'bot', 'Refresh pivots; update weekly Trends (Mon-Fri) from AP backlog tracker')
f.node('d1', 3, 0, 'dec', 'Newly actionable vs prior allocation file?')
f.node('x1', 3, 0.52, 'bot', 'Append to allocation sheet; keep headers; assignee blank')
f.node('t3', 4, 0, 'bot', 'Publish tracker and allocation file; send run summary')
f.node('h1', 5, 0, 'human', 'Assign cases by affiliate, vendor specialty, workload')
f.node('h2', 0, 1, 'human', 'Investigate SAP/VIM; set hold reason, pending-with; follow up')
f.node('d2', 1, 1, 'dec', 'Case released or resolved?')
f.node('x2', 1, 1.52, 'human', 'Mark released; moves to Completed next run')
f.node('h3', 2, 1, 'human', 'Update status and comments; return EOD sheet')
f.node('t4', 3, 1, 'bot', 'Ph2: consolidate 13-14 returns by VIM Document')
f.node('d3', 4, 1, 'dec', 'Template valid, key matches?')
f.node('x3', 4, 1.52, 'exc', 'Reject row; notify member (E09)')
f.node('t5', 5, 1, 'bot', 'Update master tracker and dashboard')
f.E('s', 't1'); f.E('t1', 't2'); f.E('t2', 'd1'); f.E('d1', 't3', 'h', 'No: nothing new'); f.E('d1', 'x1', 'v', 'Yes'); f.E('x1', 't3', 'rejoin')
f.E('t3', 'h1'); f.E('h1', 'h2', 'ret', ret_y=rows3(f, 0)); f.E('h2', 'd2')
f.E('d2', 'h3', 'h', 'No'); f.E('d2', 'x2', 'v', 'Yes'); f.E('x2', 'h3', 'rejoin')
f.E('h3', 't4'); f.E('t4', 'd3'); f.E('d3', 't5', 'h', 'Yes'); f.E('d3', 'x3', 'v', 'No'); f.E('x3', 't5', 'rejoin')
f.check('tobe-B3')

# 15 Architecture
s = slide('Solution Architecture', 'Logical components and integrations')
box(s, 0.4, 1.0, 3.2, 0.4, 'Sources and triggers', NAVY, NAVY, 11, True, WHITE)
for i, t in enumerate(['Scheduler / on-demand trigger', 'SharePoint Direct Procurement (5 inputs)', 'Prakash AP backlog extract and tracker', 'Stakeholder Mapping workbook', 'Prior tracker, allocation file, team returns']):
    box(s, 0.4, 1.5 + i * 0.85, 3.2, 0.7, t, STYLE['manual'][0], STYLE['manual'][1], 10)
box(s, 4.3, 1.0, 4.7, 0.4, 'Automation engine', NAVY, NAVY, 11, True, WHITE)
for i, (t, d) in enumerate([('Orchestrator', 'sequencing, retries, run state, idempotency'), ('Input Validator', 'existence, headers, file currency'),
                            ('SAP Connector', 'SQVI, ME23N, MB51, SE16N/EKET in bulk'), ('Transform Engine', 'classification, actionability, aging, flags'),
                            ('Report Builder', 'workbooks, pivots, charts, dated outputs'), ('Notifier', 'email / Teams summary and alerts')]):
    box(s, 4.3, 1.5 + i * 0.7, 4.7, 0.6, [t, d], STYLE['bot'][0], STYLE['bot'][1], 9, True)
box(s, 9.7, 1.0, 3.2, 0.4, 'Outputs', NAVY, NAVY, 11, True, WHITE)
for i, t in enumerate(['3 dated reports (AP Governance)', 'Daily R-block tracker and Completed archive', 'Allocation file (assignee blank)', 'Master tracker and dashboard (Ph2)', 'Run log and exception register']):
    box(s, 9.7, 1.5 + i * 0.85, 3.2, 0.7, t, STYLE['human'][0], STYLE['human'][1], 10)
for y in (3.2,):
    for (x1, x2) in ((3.6, 4.3), (9.0, 9.7)):
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y), Inches(x2), Inches(y)); c.line.width = Pt(2); c.line.color.rgb = NAVY
        ln = c.line._get_or_add_ln(); te = etree.SubElement(ln, qn('a:tailEnd')); te.set('type', 'triangle')
box(s, 0.4, 5.9, 4.0, 0.9, ['SAP (read-only role)', 'SQVI, ME23N, MB51, SE16N/EKET'], STYLE['exc'][0], STYLE['exc'][1], 10, True)
box(s, 4.7, 5.9, 4.0, 0.9, ['Credential vault', 'no secrets in macros or config'], STYLE['exc'][0], STYLE['exc'][1], 10, True)
box(s, 9.0, 5.9, 3.9, 0.9, ['Config and rule tables', 'versioned; editable without code change'], STYLE['exc'][0], STYLE['exc'][1], 10, True)

# 16 Options
s = slide('Solution Options', 'Recommended: option B, with optional RPA for SAP screens')
table(s, 0.4, 1.0, 12.5, [3.4, 3.2, 3.4, 2.5], [
    ['Option', 'Pros', 'Cons', 'Verdict'],
    ['A. Keep Excel VBA and add a scheduler', 'Lowest change; reuses macros', 'Needs a desktop session; fragile; weak audit', 'Interim only'],
    ['B. Python orchestration plus SAP GUI scripting; Excel through library or COM', 'Testable, version-controlled, configurable rules, good logging', 'Build effort; macro logic must be ported or wrapped', 'Recommended'],
    ['C. RPA tool end to end (for example UiPath)', 'Familiar for SAP UI steps', 'Heavy for data transforms; licence cost', 'Only for SAP screens if policy requires'],
], 11, 1.0)
tb(s, 0.4, 5.3, 12.5, 0.8, 'Tool choice is open and depends on client standards. Decision needed from Client IT and SAP SME.', 12, False, GREY)

# 17 Rules / config
s = slide('Business Rules and Configurable Parameters', 'Unapproved BRD rules become config with a proposed default; defaults need sign-off before go-live')
table(s, 0.4, 1.0, 12.5, [2.6, 4.2, 5.7], [
    ['Parameter', 'Proposed default', 'BRD open item'],
    ['direct_cutoff_mode', 'MAX(due date, delivery - 30 days)', '30 days vs prior calendar month; confirm formula'],
    ['genpact_cutoff_date', '10 Aug (year to set)', 'Cutoff year and ongoing applicability'],
    ['usd_flag_threshold', '5,000; exactly 5,000 treated as "No"', 'Equality case unspecified'],
    ['multi_po_markers', '"*" and prefix 41', 'Exact source representation'],
    ['eket_missing_rule', 'Flag; treat as non-actionable', 'Missing EKET data'],
    ['eket_multi_rule', 'Earliest schedule line', 'Multiple EKET lines'],
    ['unknown_category_rule', 'Review queue; non-actionable', 'Blank or unknown PO'],
    ['escalation_columns', 'AE / AF / AG', 'Positions to verify against workbook'],
    ['Case key and filter', 'VIM Document; Responsibility = Accenture AND Payment Block = R', 'Approved in BRD'],
    ['Accountability', 'Scheduling = Accenture Ops; Multiple, Indirect, Direct = CC', 'Approved in BRD'],
], 10, 0.5)

# 18 Exceptions
s = slide('Exception Handling', 'Fail loudly on blockers; log and continue on data gaps. Runs are idempotent')
table(s, 0.4, 1.0, 12.5, [0.8, 5.2, 6.5], [
    ['Code', 'Condition', 'Action'],
    ['E01', 'Missing or invalid input', 'Stop, notify, name the file'],
    ['E02', 'SAP login or transaction failure', 'Retry twice, then stop and notify'],
    ['E03', 'Owner unresolved', 'Leave blank, log, continue'],
    ['E04', 'Batch not found', 'Highlight red, log, continue'],
    ['E05', 'PO category unknown', 'Review queue; non-actionable until resolved'],
    ['E06', 'EKET missing or multiple lines', 'Apply configured rule, log'],
    ['E07', 'Duplicate VIM Document in extract', 'Keep the first, log the rest'],
    ['E08', 'Output validation failure', 'Quarantine file, notify'],
    ['E09', 'Invalid team return', 'Reject the row, notify the sender'],
], 11, 0.5)

# 19 Security and NFR
s = slide('Security, Compliance and Non-Functional Requirements')
bullets(s, 0.4, 1.0, 6.2, 5.9, [
    'Least-privilege SAP role: display only for SQVI, ME23N, MB51, SE16N/EKET.',
    'SharePoint: read-only on inputs; write only to output folders.',
    'Credentials in an approved vault; none in macros, scripts or config.',
    'No production SAP data for development without authorization; approved sample data and a test SharePoint.',
    'Audit per run: timestamps, input/output provenance, SAP transactions, row counts, failed lookups, exceptions.',
    'Completed and released records and comments retained; no duplicate active cases.',
    'Retention, privacy and client-security policy to be confirmed by Business and IT before go-live.',
], 11, 'Security and compliance')
table(s, 6.9, 1.0, 6.0, [2.3, 3.7], [
    ['NFR', 'Target (proposed)'],
    ['Stream B daily run', 'Under 30 min after inputs available'],
    ['Stream A run (extract supplied)', 'Under 20 min per report type'],
    ['Reliability', 'Retries on SAP and SharePoint; no partial publish'],
    ['Maintainability', 'Rules in config; unit-tested transforms'],
    ['Observability', 'Run log and failure alert for every run'],
], 10, 0.55)

# 20 Testing
s = slide('Testing and Rollout')
table(s, 0.4, 1.0, 12.5, [2.2, 10.3], [
    ['Level', 'Coverage'],
    ['Unit', 'PO classification; actionability per category; aging buckets; USD flag edge (exactly 5,000); Genpact cutoff'],
    ['Integration', 'SAP lookups on test data; SharePoint read and write'],
    ['Parallel run', 'Bot output vs manual output for the same date, 5-10 business days per stream'],
    ['UAT', 'Business sign-off per report type and for the R-block tracker'],
    ['Negative', 'Missing file, bad headers, duplicate VIM Document, missing EKET, SAP outage'],
], 11, 0.6)
bullets(s, 0.4, 4.9, 12.5, 1.8, [
    'Assumptions: phase 1 inputs are placed manually; existing macro logic is available for review; a SAP service account can be provisioned.',
    'Dependencies: SAP and SharePoint access, test data and test SharePoint, mapping approvals, vendor-category confirmation.',
], 11, 'Assumptions and dependencies')

# 21 Open items
s = slide('Open Items and Decisions Required', 'From BRD Validation Notes; none are treated as approved rules')
table(s, 0.4, 1.0, 12.5, [0.5, 6.0, 3.5, 2.5], [
    ['#', 'Open item', 'Owner', 'Impact'],
    ['1', 'Exact macro names, order, column positions (AE/AF/AG)', 'Deepak Sharma', 'Stream A build'],
    ['2', 'Direct PO date logic (30 days vs prior month)', 'Amit Sharma', 'Actionability'],
    ['3', 'Multiple-PO indicator in source', 'Amit Sharma', 'Classification'],
    ['4', 'Genpact 10 Aug cutoff year', 'Nikhil Chakraborty', 'Tagging'],
    ['5', 'USD exactly 5,000', 'Business', 'Flag'],
    ['6', 'Missing or multiple EKET lines', 'Amit Sharma', 'Delivery date'],
    ['7', 'Mapping provenance for contacts', 'Nikhil Chakraborty', 'Phase 3'],
    ['8', 'Dashboard fields', 'Vaishnavi Acharya', 'Phase 2'],
    ['9', 'SharePoint URLs and access (two locations)', 'Sushil Kumar', 'All'],
    ['10', 'CSS reminder overlap', 'Client', 'Follow-up scope'],
    ['11', 'Retention and privacy policy', 'Client IT', 'Go-live'],
], 10, 0.46)

prs.save('Blocked_Invoice_Automation_SDD.pptx')
print('saved', len(TOTAL), 'slides')
