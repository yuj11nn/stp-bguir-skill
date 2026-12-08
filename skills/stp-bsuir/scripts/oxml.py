"""Низкоуровневые помощники: порядок элементов по схеме, поля, границы, сноски."""
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement as OE, parse_xml
from docx.oxml.ns import nsdecls, qn

ORDER = {
    'pPr': 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd '
           'tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi '
           'adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection '
           'textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange',
    'tblPr': 'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc '
             'tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription',
    'tcPr': 'cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark',
    'rPr': 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof '
           'snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText '
           'vertAlign rtl cs em lang eastAsianLayout specVanish oMath',
    'sectPr': 'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType '
              'pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid',
}


def fix_order(root):
    """Word строг к порядку вложенных элементов: расставляем их по схеме."""
    for tag, seq in ORDER.items():
        pos = {qn('w:' + x): i for i, x in enumerate(seq.split())}
        for e in root.iter(qn('w:' + tag)):
            kids = sorted(list(e), key=lambda c: pos.get(c.tag, 999))
            for c in list(e):
                e.remove(c)
            for c in kids:
                e.append(c)


def el(xml):
    return parse_xml(xml.replace('>', f' {nsdecls("w")}>', 1) if '/>' not in xml.split('>')[0] + '>'
                     else xml.replace('/>', f' {nsdecls("w")}/>', 1))


def fld_char(p, kind):
    r = p.add_run()
    c = OE('w:fldChar')
    c.set(qn('w:fldCharType'), kind)
    r._r.append(c)


def fld_code(p, code):
    r = p.add_run()
    i = OE('w:instrText')
    i.set(qn('xml:space'), 'preserve')
    i.text = code
    r._r.append(i)


def field(p, code, shown='1'):
    fld_char(p, 'begin')
    fld_code(p, code)
    fld_char(p, 'separate')
    p.add_run(shown)
    fld_char(p, 'end')


W = nsdecls('w')
FN = (f'<w:footnotes {W}>'
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:before="0" w:after="0"/>'
      '<w:ind w:firstLine="0"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p>'
      '</w:footnote></w:footnotes>')


class Footnotes:
    """Настоящие сноски Word: знак «1)» надстрочный, текст под чертой с абзацного отступа (СТП 2.9.1, 2.9.2)."""

    def __init__(self, doc):
        self.doc, self.root, self.n = doc, None, 0

    def add(self, p, text):
        from xml.sax.saxutils import escape
        if self.root is None:
            self.root = parse_xml(FN)
        self.n += 1
        sup = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
        self.root.append(parse_xml(
            f'<w:footnote {W} w:id="{self.n}"><w:p><w:pPr><w:jc w:val="both"/></w:pPr>'
            f'<w:r>{sup}<w:footnoteRef/></w:r><w:r>{sup}<w:t>)</w:t></w:r>'
            f'<w:r><w:t xml:space="preserve"> {escape(text)}</w:t></w:r></w:p></w:footnote>'))
        p._p.append(parse_xml(f'<w:r {W}>{sup}<w:footnoteReference w:id="{self.n}"/></w:r>'))
        p._p.append(parse_xml(f'<w:r {W}>{sup}<w:t>)</w:t></w:r>'))

    def save(self):
        if self.root is None:
            return
        from lxml import etree
        blob = etree.tostring(self.root, xml_declaration=True, encoding='UTF-8', standalone=True)
        part = Part(PackURI('/word/footnotes.xml'),
                    'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
                    blob, self.doc.part.package)
        self.doc.part.relate_to(part, RT.FOOTNOTES)
