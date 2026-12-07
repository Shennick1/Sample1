"""Minimal DOCX writer (no third-party deps): headings, paragraphs, bullets, tables, footer page numbers."""
import zipfile
from xml.sax.saxutils import escape

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CONTENT_W = 9026  # A4 width minus 1" margins, in twips


def _runs(text, bold=False, italic=False, size=None, color=None):
    out = []
    # **bold** segments inside text
    parts = text.split('**')
    for i, part in enumerate(parts):
        if not part:
            continue
        b = bold or (i % 2 == 1)
        rpr = ''
        if b: rpr += '<w:b/>'
        if italic: rpr += '<w:i/>'
        if color: rpr += f'<w:color w:val="{color}"/>'
        if size: rpr += f'<w:sz w:val="{int(size*2)}"/><w:szCs w:val="{int(size*2)}"/>'
        out.append(f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{escape(part)}</w:t></w:r>')
    return ''.join(out)


class Doc:
    def __init__(self):
        self.body = []

    def p(self, text='', style=None, bold=False, italic=False, size=None, color=None, align=None,
          space_after=None, keep_next=False, page_break_before=False):
        ppr = ''
        if style: ppr += f'<w:pStyle w:val="{style}"/>'
        if keep_next: ppr += '<w:keepNext/>'
        if page_break_before: ppr += '<w:pageBreakBefore/>'
        if space_after is not None: ppr += f'<w:spacing w:after="{space_after}"/>'
        if align: ppr += f'<w:jc w:val="{align}"/>'
        self.body.append(f'<w:p><w:pPr>{ppr}</w:pPr>{_runs(text, bold, italic, size, color)}</w:p>')

    def h1(self, t, new_page=False): self.p(t, 'Heading1', page_break_before=new_page)
    def h2(self, t): self.p(t, 'Heading2')
    def h3(self, t): self.p(t, 'Heading3')

    def bullets(self, items, marker=None):
        for i, it in enumerate(items, 1):
            m = f'{i}.' if marker == 'num' else '\u2022'
            self.body.append(f'<w:p><w:pPr><w:pStyle w:val="ListBullet"/></w:pPr>'
                             f'<w:r><w:t>{m}</w:t></w:r><w:r><w:tab/></w:r>{_runs(it)}</w:p>')

    def numbered(self, items):
        self.bullets(items, 'num')

    def page_break(self):
        self.body.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')

    def table(self, rows, widths, header=True, size=9, shade_first_col=False):
        tot = sum(widths)
        widths = [int(w * CONTENT_W / tot) for w in widths]
        grid = ''.join(f'<w:gridCol w:w="{w}"/>' for w in widths)
        b = '<w:{0} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>'
        borders = '<w:tblBorders>' + ''.join(b.format(x) for x in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) + '</w:tblBorders>'
        xml = [f'<w:tbl><w:tblPr><w:tblW w:w="{CONTENT_W}" w:type="dxa"/>{borders}<w:tblLayout w:type="fixed"/>'
               f'<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar>'
               f'</w:tblPr><w:tblGrid>{grid}</w:tblGrid>']
        for ri, row in enumerate(rows):
            is_h = header and ri == 0
            trpr = '<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>' if is_h else '<w:trPr><w:cantSplit/></w:trPr>'
            xml.append(f'<w:tr>{trpr}')
            for ci, cell in enumerate(row):
                fill = '1F3864' if is_h else ('DEEAF6' if (shade_first_col and ci == 0) else ('F2F6FA' if ri % 2 == 0 else 'FFFFFF'))
                paras = []
                for line in str(cell).split('\n'):
                    paras.append(f'<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>'
                                 f'{_runs(line, bold=is_h or (shade_first_col and ci == 0), size=size, color="FFFFFF" if is_h else None)}</w:p>')
                xml.append(f'<w:tc><w:tcPr><w:tcW w:w="{widths[ci]}" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="{fill}"/></w:tcPr>{"".join(paras)}</w:tc>')
            xml.append('</w:tr>')
        xml.append('</w:tbl>')
        self.body.append(''.join(xml))
        self.p('', space_after=60)

    def save(self, path, footer_text=''):
        sect = ('<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/>'
                '<w:pgMar w:top="1300" w:right="1440" w:bottom="1300" w:left="1440" w:header="600" w:footer="600" w:gutter="0"/></w:sectPr>')
        doc = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {W}><w:body>{"".join(self.body)}{sect}</w:body></w:document>'
        footer = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr {W}><w:p><w:pPr><w:pStyle w:val="Footer"/>'
                  f'<w:tabs><w:tab w:val="right" w:pos="{CONTENT_W}"/></w:tabs></w:pPr>{_runs(footer_text)}'
                  '<w:r><w:tab/><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                  '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                  '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>')
        z = zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED)
        z.writestr('[Content_Types].xml',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                   '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
                   '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
                   '</Types>')
        z.writestr('_rels/.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr('word/_rels/document.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="rId1" Type="{REL}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="{REL}/footer" Target="footer1.xml"/></Relationships>')
        z.writestr('word/document.xml', doc)
        z.writestr('word/styles.xml', STYLES)
        z.writestr('word/footer1.xml', footer)
        z.close()


def _style(sid, name, size, color='222222', bold=False, before=0, after=120, based='Normal', extra_ppr='', outline=None):
    ol = f'<w:outlineLvl w:val="{outline}"/>' if outline is not None else ''
    return (f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/><w:basedOn w:val="{based}"/><w:next w:val="Normal"/><w:qFormat/>'
            f'<w:pPr><w:keepNext/><w:spacing w:before="{before}" w:after="{after}"/>{extra_ppr}{ol}</w:pPr>'
            f'<w:rPr>{"<w:b/>" if bold else ""}<w:color w:val="{color}"/><w:sz w:val="{size*2}"/><w:szCs w:val="{size*2}"/></w:rPr></w:style>')


STYLES = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {W}>'
          '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/>'
          '<w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault>'
          '<w:pPrDefault><w:pPr><w:spacing w:after="100" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
          + _style('Title', 'Title', 26, '1F3864', True, 0, 120)
          + _style('Heading1', 'heading 1', 15, '1F3864', True, 280, 120,
                   extra_ppr='<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="2" w:color="2E75B6"/></w:pBdr>', outline=0)
          + _style('Heading2', 'heading 2', 12, '2E75B6', True, 200, 80, outline=1)
          + _style('Heading3', 'heading 3', 11, '1F3864', True, 140, 60, outline=2)
          + '<w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/><w:basedOn w:val="Normal"/>'
            '<w:pPr><w:spacing w:after="40"/><w:ind w:left="567" w:hanging="283"/></w:pPr></w:style>'
          + '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/>'
            '<w:rPr><w:color w:val="7F7F7F"/><w:sz w:val="16"/></w:rPr></w:style>'
          + '</w:styles>')
