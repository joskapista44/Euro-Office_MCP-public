#!/usr/bin/env python3
"""
GH #488 U3 LIVE harness fixture: a TWO-section .docx whose section-0/section-1 BOUNDARY paragraph is a HEADING (the case remove_section_break handles since GH #488 U2: a
heading closing a section). Derived from the GH #382 two-section fixture (the same sections, columns, orientation and footers), with:
  - a Heading1 paragraph style carrying its own run formatting (bold, colour, size), keepNext and a style-level NUMBERING link (numId 1, a decimal "%1." list), so the
    heading is numbered through its STYLE;
  - the boundary paragraph (the one whose own pPr carries section 0's sectPr) = style Heading1, ONE first run with DIRECT bold + italic formatting, text 'GH488fixture heading closer'.

Body paragraphs, in order:
  P0  'GH488fixture section0 body'       -- plain, section 0
  P1  'GH488fixture heading closer'      -- Heading1, direct bold+italic first run; carries section 0's sectPr (the BOUNDARY)
  P2  'GH488fixture section1 body'       -- plain, section 1

Usage: make-gh488-heading-boundary-docx.py [--unnumbered | --list-item] <out.docx>
  default: the NUMBERED variant (Heading1 carries the style-level numbering link, numId 1). --unnumbered: the SAME two sections and body, Heading1 WITHOUT any numbering
  (no numPr in the style, no numbering part) -- the variant the product's plain-heading branch handles; a numbered heading is classified as a list item (boundary-kind-unsupported:list_item).
  --list-item (GH #488 U4): the boundary paragraph is a LIST ITEM with DIRECT numbering: paragraph style ListParagraph + <w:numPr> numId 1 ilvl 0 in its own pPr (the decimal list lives in the numbering part,
  NOT linked to any style), text 'GH488fixture list item closer'; Heading1 stays defined (no numbering link) but is unused. The first run keeps the direct bold + italic.
Regeneration check: byte-for-byte reproducible (fixed zipfile mtimes, deterministic string building, no randomness).
"""
import sys
import zipfile

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'

P_S0_BODY = 'GH488fixture section0 body'
P_S0_CLOSER = 'GH488fixture heading closer'
P_S1_BODY = 'GH488fixture section1 body'
F_S0 = 'GH488fixture section0 footer'
F_S1 = 'GH488fixture section1 footer'


def build_content_types():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="%s">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
            '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
            '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
            '<Override PartName="/word/footer2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
            '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
            '</Types>') % CT_NS


def build_pkg_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
            '</Relationships>') % PKG_REL_NS


def build_doc_rels():
    rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/%s'
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rIdStyles" Type="%s" Target="styles.xml"/>'
            '<Relationship Id="rIdNumbering" Type="%s" Target="numbering.xml"/>'
            '<Relationship Id="rIdFooter1" Type="%s" Target="footer1.xml"/>'
            '<Relationship Id="rIdFooter2" Type="%s" Target="footer2.xml"/>'
            '</Relationships>') % (PKG_REL_NS, rel % 'styles', rel % 'numbering', rel % 'footer', rel % 'footer')


def plain_run(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def footer_xml(text):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:ftr xmlns:w="%s"><w:p>%s</w:p></w:ftr>') % (W, plain_run(text))


def sect_pr(footer_rid, width, height, orient, cols, is_final):
    """A sectPr block: footerReference (default) + pgSz (+orient if landscape) + pgMar + cols."""
    orient_attr = ' w:orient="landscape"' if orient == 'landscape' else ''
    pg_sz = '<w:pgSz w:w="%d" w:h="%d"%s/>' % (width, height, orient_attr)
    pg_mar = '<w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>'
    cols_xml = '<w:cols w:num="%d" w:space="708"/>' % cols
    type_xml = '' if is_final else '<w:type w:val="nextPage"/>'
    return ('<w:sectPr><w:footerReference w:type="default" r:id="%s"/>%s%s%s%s</w:sectPr>'
            % (footer_rid, type_xml, pg_sz, pg_mar, cols_xml))


def build_document_xml():
    p0 = '<w:p>%s</w:p>' % plain_run(P_S0_BODY)
    # the SECTION-0/SECTION-1 BOUNDARY paragraph: its OWN pPr carries section 0's sectPr
    p1 = '<w:p><w:pPr><w:pStyle w:val="Heading1"/>%s</w:pPr><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r></w:p>' % (
        sect_pr('rIdFooter1', 11906, 16838, 'portrait', 1, is_final=False), P_S0_CLOSER)
    p2 = '<w:p>%s</w:p>' % plain_run(P_S1_BODY)
    # section 1 (the FINAL section): its sectPr is the body's own trailing child, not in any w:pPr
    final_sect_pr = sect_pr('rIdFooter2', 16838, 11906, 'landscape', 2, is_final=True)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="%s" xmlns:r="%s">'
            '<w:body>%s%s%s%s</w:body></w:document>') % (W, R_NS, p0, p1, p2, final_sect_pr)


def build_styles_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:styles xmlns:w="%s">'
            '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>'
            '<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>'
            '<w:pPr><w:keepNext/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr>'
            '<w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="32"/></w:rPr></w:style>'
            '</w:styles>') % W


def build_numbering_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:numbering xmlns:w="%s">'
            '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>'
            '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%%1."/><w:lvlJc w:val="left"/></w:lvl>'
            '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>') % W


def build_core_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>GH488fixture</dc:title></cp:coreProperties>')


def build_app_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"/>')


NUMBERING_CT = '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
NUMBERING_REL = '<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
STYLE_NUMPR = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'


def unnumbered(parts):
    """The UNNUMBERED variant: the SAME document, Heading1 without the style-level numPr, no numbering part, no content-type override, no relationship."""
    out = dict(parts)
    out.pop('word/numbering.xml')
    for name, needle in (('[Content_Types].xml', NUMBERING_CT), ('word/_rels/document.xml.rels', NUMBERING_REL), ('word/styles.xml', STYLE_NUMPR)):
        assert needle in out[name], name
        out[name] = out[name].replace(needle, '')
    return out


LIST_ITEM_TEXT = 'GH488fixture list item closer'
DIRECT_NUMPR = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'


def list_item(parts):
    """The LIST-ITEM variant: the boundary paragraph is a ListParagraph with DIRECT numbering (numId 1, ilvl 0); the numbering is not linked to any style (the Heading1 numPr and the abstractNum pStyle link are removed)."""
    out = dict(parts)
    doc = out['word/document.xml']
    assert '<w:pStyle w:val="Heading1"/>' in doc and P_S0_CLOSER in doc
    doc = doc.replace('<w:pStyle w:val="Heading1"/>', '<w:pStyle w:val="ListParagraph"/>' + DIRECT_NUMPR).replace(P_S0_CLOSER, LIST_ITEM_TEXT)
    out['word/document.xml'] = doc
    st = out['word/styles.xml']
    assert STYLE_NUMPR in st
    st = st.replace(STYLE_NUMPR, '')
    st = st.replace('</w:styles>', '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:left="720"/></w:pPr></w:style></w:styles>')
    out['word/styles.xml'] = st
    num = out['word/numbering.xml']
    assert '<w:pStyle w:val="Heading1"/>' in num
    out['word/numbering.xml'] = num.replace('<w:pStyle w:val="Heading1"/>', '')
    return out


def main(out_path, variant_unnumbered=False, variant_list_item=False):
    parts = {
        '[Content_Types].xml': build_content_types(),
        '_rels/.rels': build_pkg_rels(),
        'word/_rels/document.xml.rels': build_doc_rels(),
        'word/document.xml': build_document_xml(),
        'word/styles.xml': build_styles_xml(),
        'word/numbering.xml': build_numbering_xml(),
        'word/footer1.xml': footer_xml(F_S0),
        'word/footer2.xml': footer_xml(F_S1),
        'docProps/core.xml': build_core_xml(),
        'docProps/app.xml': build_app_xml(),
    }
    if variant_unnumbered:
        parts = unnumbered(parts)
    if variant_list_item:
        parts = list_item(parts)
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 11, 9, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data.encode('utf-8'))


if __name__ == '__main__':
    args = sys.argv[1:]
    flag = '--unnumbered' in args
    list_flag = '--list-item' in args
    assert not (flag and list_flag), 'choose one variant'
    args = [a for a in args if a not in ('--unnumbered', '--list-item')]
    main(args[0], flag, list_flag)
