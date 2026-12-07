"""Minimal PPTX writer (no third-party deps): shapes, text, orthogonal flow connectors."""
import zipfile
from xml.sax.saxutils import escape

EMU = 914400
def E(v): return int(round(v * EMU))

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')

STYLE = {  # fill, line, text
    'bot':  ('DEEAF6', '2E75B6', '1F3864'),
    'human': ('E2F0D9', '548235', '254117'),
    'dec':  ('FFF2CC', 'BF9000', '3B2F00'),
    'exc':  ('FADBD8', 'C00000', '5A0F0F'),
    'term': ('1F3864', '1F3864', 'FFFFFF'),
}


class Slide:
    def __init__(self):
        self.shapes = []
        self.nid = 2

    def _id(self):
        self.nid += 1
        return self.nid

    def text(self, x, y, w, h, text, sz=10, bold=False, color='222222', fill=None, line=None,
             align='l', anchor='t', prst='rect', italic=False, lw=1.0, inset=0.05, bullet=False, lsp=None):
        i = self._id()
        fillx = f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>' if fill else '<a:noFill/>'
        linex = (f'<a:ln w="{int(lw*12700)}"><a:solidFill><a:srgbClr val="{line}"/></a:solidFill></a:ln>'
                 if line else '<a:ln><a:noFill/></a:ln>')
        paras = []
        for ln in str(text).split('\n'):
            b = bold
            if ln.startswith('**'):
                ln = ln[2:]; b = True
            algn = {'l': 'l', 'c': 'ctr', 'r': 'r'}[align]
            sp = f'<a:lnSpc><a:spcPct val="{lsp}"/></a:lnSpc>' if lsp else ''
            paras.append(
                f'<a:p><a:pPr algn="{algn}">{sp}</a:pPr><a:r><a:rPr lang="en-US" sz="{int(sz*100)}" b="{1 if b else 0}" '
                f'i="{1 if italic else 0}" dirty="0"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
                f'<a:latin typeface="Calibri"/><a:cs typeface="Calibri"/></a:rPr><a:t>{escape(ln)}</a:t></a:r></a:p>')
        ins = E(inset)
        self.shapes.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="Shape {i}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{E(x)}" y="{E(y)}"/><a:ext cx="{E(w)}" cy="{E(h)}"/></a:xfrm>'
            f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fillx}{linex}</p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square" lIns="{ins}" tIns="{ins}" rIns="{ins}" bIns="{ins}" anchor="{anchor}"><a:noAutofit/></a:bodyPr>'
            f'<a:lstStyle/>{"".join(paras)}</p:txBody></p:sp>')

    def line(self, x1, y1, x2, y2, color='404040', w=1.25, arrow=False):
        i = self._id()
        fh = ' flipH="1"' if x2 < x1 else ''
        fv = ' flipV="1"' if y2 < y1 else ''
        tail = '<a:tailEnd type="triangle" w="med" len="med"/>' if arrow else ''
        self.shapes.append(
            f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{i}" name="Connector {i}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
            f'<p:spPr><a:xfrm{fh}{fv}><a:off x="{E(min(x1,x2))}" y="{E(min(y1,y2))}"/>'
            f'<a:ext cx="{E(abs(x2-x1))}" cy="{E(abs(y2-y1))}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
            f'<a:ln w="{int(w*12700)}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>{tail}</a:ln></p:spPr></p:cxnSp>')

    def xml(self):
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld {NS}><p:cSld><p:spTree>'
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                + ''.join(self.shapes) +
                '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')


# ---------------------------------------------------------------- flow layout
X0, Y0, DX, DY = 1.3, 1.75, 2.15, 1.2
RW, RH = 1.7, 0.66     # rect size
DW, DH = 1.95, 1.0     # diamond size
WARN = []


class Flow:
    def __init__(self, slide, name):
        self.s = slide
        self.name = name
        self.nodes = {}
        self.segs = []

    def pos(self, c, r): return (X0 + c * DX, Y0 + r * DY)

    def size(self, kind):
        return (DW, DH) if kind == 'dec' else (RW, RH)

    def node(self, nid, c, r, kind, text):
        self.nodes[nid] = (c, r, kind, text)
        x, y = self.pos(c, r)
        w, h = self.size(kind)
        lim = 40 if kind == 'dec' else 95
        if len(text) > lim:
            WARN.append(f'[{self.name}] text too long ({len(text)}>{lim}) in {nid}: {text}')
        sz = 8 if kind == 'dec' else 9
        aw = (w / 2 if kind == 'dec' else w - 0.1) - 0.04
        ah = (h / 2 if kind == 'dec' else h - 0.06)
        cpl = max(1, int(aw / (sz * 0.5 / 72 * (1.08 if kind in ('term', 'dec') else 1.0))))
        words, lines, cur = text.split(), 1, 0
        for wd in words:
            if cur and cur + 1 + len(wd) > cpl:
                lines += 1; cur = len(wd)
            else:
                cur += (1 if cur else 0) + len(wd)
        if lines * sz * 1.2 / 72 > ah:
            WARN.append(f'[{self.name}] may overflow ({lines} lines, cpl {cpl}) in {nid}: {text}')
        st = STYLE[kind]
        prst = {'dec': 'diamond', 'term': 'flowChartTerminator', 'bot': 'roundRect',
                'human': 'roundRect', 'exc': 'rect'}[kind]
        self.s.text(x - w / 2, y - h / 2, w, h, text, sz=8 if kind == 'dec' else 9, bold=(kind in ('term', 'dec')),
                    color=st[2], fill=st[0], line=st[1], align='c', anchor='ctr', prst=prst,
                    inset=0.0 if kind == 'dec' else 0.04, lw=1.25)

    def edge(self, a, b, label='', via=None, mode='hv'):
        ca, ra, ka, _ = self.nodes[a]
        cb, rb, kb, _ = self.nodes[b]
        pa, pb = self.pos(ca, ra), self.pos(cb, rb)
        if via is None:
            if abs(pa[0] - pb[0]) < 1e-6 or abs(pa[1] - pb[1]) < 1e-6:
                via = []
            elif mode == 'hv':
                via = [(cb, ra)]
            else:
                via = [(ca, rb)]
        pts = [pa] + [self.pos(*v) for v in via] + [pb]
        for p, q in zip(pts, pts[1:]):
            if abs(p[0] - q[0]) > 1e-6 and abs(p[1] - q[1]) > 1e-6:
                WARN.append(f'[{self.name}] non-orthogonal edge {a}->{b}')
        wa, ha = self.size(ka); wb, hb = self.size(kb)

        def trim(p, q, w, h):  # move p to boundary of node (centred at p) toward q
            if abs(p[0] - q[0]) > abs(p[1] - q[1]):
                return (p[0] + (w / 2 if q[0] > p[0] else -w / 2), p[1])
            return (p[0], p[1] + (h / 2 if q[1] > p[1] else -h / 2))
        pts[0] = trim(pts[0], pts[1], wa, ha)
        pts[-1] = trim(pts[-1], pts[-2], wb, hb)
        for k, (p, q) in enumerate(zip(pts, pts[1:])):
            self.s.line(p[0], p[1], q[0], q[1], arrow=(k == len(pts) - 2))
            self.segs.append((a, b, p, q))
        if label:
            p, q = pts[0], pts[1]
            lw_, lh = 0.42, 0.22
            if abs(p[0] - q[0]) > abs(p[1] - q[1]):  # horizontal
                x = p[0] + 0.03 if q[0] > p[0] else p[0] - 0.03 - lw_
                self.s.text(x, p[1] - lh - 0.01, lw_, lh, label, sz=8, bold=True, color='1F3864',
                            align='l' if q[0] > p[0] else 'r', anchor='b', inset=0.01)
            else:
                y = p[1] + 0.02 if q[1] > p[1] else p[1] - 0.02 - lh
                self.s.text(p[0] + 0.05, y, lw_, lh, label, sz=8, bold=True, color='1F3864',
                            align='l', anchor='ctr', inset=0.01)

    def check(self):
        boxes = {}
        for n, (c, r, k, t) in self.nodes.items():
            x, y = self.pos(c, r); w, h = self.size(k)
            boxes[n] = (x - w / 2, y - h / 2, x + w / 2, y + h / 2)
        for a, b, p, q in self.segs:
            x1, x2 = sorted((p[0], q[0])); y1, y2 = sorted((p[1], q[1]))
            for n, (bx1, by1, bx2, by2) in boxes.items():
                if n in (a, b):
                    continue
                if x1 < bx2 - 0.02 and x2 > bx1 + 0.02 and y1 < by2 - 0.02 and y2 > by1 + 0.02:
                    WARN.append(f'[{self.name}] edge {a}->{b} crosses node {n}')


def legend(s, y=7.12):
    items = [('bot', 'Automated (bot) step'), ('human', 'Human / assisted step'), ('dec', 'Decision'),
             ('exc', 'Exception / alert'), ('term', 'Start / End / Hand-off')]
    x = 0.4
    for k, t in items:
        st = STYLE[k]
        s.text(x, y + 0.03, 0.28, 0.18, '', fill=st[0], line=st[1],
               prst='diamond' if k == 'dec' else 'rect')
        s.text(x + 0.33, y, 1.7, 0.24, t, sz=9, color='404040', anchor='ctr', inset=0.0)
        x += 2.15


def header(s, title, tag, sub=None):
    s.text(0, 0, 13.333, 0.85, '', fill='1F3864')
    s.text(0.4, 0.08, 10.2, 0.7, title, sz=22, bold=True, color='FFFFFF', anchor='ctr')
    if tag:
        s.text(10.4, 0.2, 2.6, 0.45, tag, sz=11, bold=True, color='1F3864', fill='FFC000', align='c',
               anchor='ctr', prst='roundRect')
    if sub:
        s.text(0.4, 0.9, 12.5, 0.4, sub, sz=11, italic=True, color='404040', anchor='ctr')


def table(s, x, y, colw, rows, rowh, header_fill='1F3864', sz=9, first_bold=True):
    yy = y
    for ri, row in enumerate(rows):
        h = rowh[ri] if isinstance(rowh, list) else rowh
        xx = x
        for ci, cell in enumerate(row):
            if ri == 0:
                s.text(xx, yy, colw[ci], h, cell, sz=sz + 1, bold=True, color='FFFFFF', fill=header_fill,
                       line='FFFFFF', anchor='ctr', inset=0.06)
            else:
                s.text(xx, yy, colw[ci], h, cell, sz=sz, bold=(first_bold and ci == 0), color='222222',
                       fill='F2F6FA' if ri % 2 else 'FFFFFF', line='BFBFBF', anchor='ctr', inset=0.06, lw=0.5)
            xx += colw[ci]
        yy += h


# ---------------------------------------------------------------- package
THEME = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>
<a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F3864"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="2E75B6"/></a:accent1><a:accent2><a:srgbClr val="BF9000"/></a:accent2><a:accent3><a:srgbClr val="548235"/></a:accent3><a:accent4><a:srgbClr val="C00000"/></a:accent4><a:accent5><a:srgbClr val="7030A0"/></a:accent5><a:accent6><a:srgbClr val="ED7D31"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
</a:themeElements></a:theme>'''

GRP = ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
       '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>')
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'


def save(path, slides):
    n = len(slides)
    z = zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED)
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
          '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
          + ''.join(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' for i in range(1, n + 1))
          + '</Types>')
    z.writestr('[Content_Types].xml', ct)
    z.writestr('_rels/.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="ppt/presentation.xml"/></Relationships>')
    sl = ''.join(f'<p:sldId id="{255+i}" r:id="rId{i+1}"/>' for i in range(1, n + 1))
    z.writestr('ppt/presentation.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>{sl}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>')
    rels = f'<Relationship Id="rId1" Type="{REL}/slideMaster" Target="slideMasters/slideMaster1.xml"/>' + ''.join(
        f'<Relationship Id="rId{i+1}" Type="{REL}/slide" Target="slides/slide{i}.xml"/>' for i in range(1, n + 1)) + \
        f'<Relationship Id="rId{n+2}" Type="{REL}/theme" Target="theme/theme1.xml"/>'
    z.writestr('ppt/_rels/presentation.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>')
    z.writestr('ppt/theme/theme1.xml', THEME)
    z.writestr('ppt/slideMasters/slideMaster1.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster {NS}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>{GRP}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>')
    z.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="{REL}/theme" Target="../theme/theme1.xml"/></Relationships>')
    z.writestr('ppt/slideLayouts/slideLayout1.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout {NS} type="blank"><p:cSld name="Blank"><p:spTree>{GRP}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')
    z.writestr('ppt/slideLayouts/_rels/slideLayout1.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>')
    for i, s in enumerate(slides, 1):
        z.writestr(f'ppt/slides/slide{i}.xml', s.xml())
        z.writestr(f'ppt/slides/_rels/slide{i}.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>')
    z.close()
