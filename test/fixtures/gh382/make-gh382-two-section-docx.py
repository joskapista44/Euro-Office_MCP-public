#!/usr/bin/env python3
"""
GH #382 U2 LIVE probe fixture: a TWO-section .docx, each section carrying DIFFERENT columns,
page orientation, and its own footer -- the exact combination the card asks about ("mit tortenik
a szakaszonkenti fejlec/lablec-gel, a hasabokkal es a page setup-pal osszevonaskor").

Section 0 (the sectPr sits in the LAST paragraph of this section's own w:pPr -- the SAME place
GH #313's own CreateSection(anchor) embeds a NEW break, per section-break-insert.cjs's own finding):
  1 column, A4 PORTRAIT (11906 x 16838), its OWN footer ("GH382fixture section0 footer").
Section 1 (the FINAL section -- its sectPr is the body's own trailing child, never inside a
paragraph's pPr):
  2 columns, A4 LANDSCAPE (16838 x 11906), its OWN, DIFFERENT footer ("GH382fixture section1 footer").

Body paragraphs, in order:
  P0  'GH382fixture section0 body'         -- plain, section 0
  P1  'GH382fixture section0 closer'       -- EMPTY-ish; this is the paragraph CARRYING w:sectPr in
                                               its own w:pPr (the section-0/section-1 BOUNDARY) --
                                               the probe's primary target for the merge hypothesis
  P2  'GH382fixture section1 body'         -- plain, section 1

Usage: make-gh382-two-section-docx.py <out.docx>
Regeneration check: byte-for-byte reproducible (fixed zipfile mtimes, deterministic string
building, no randomness) -- re-running this script on the same Python must produce an identical
file (sha256 match).
"""
import sys
import zipfile

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'

P_S0_BODY = 'GH382fixture section0 body'
P_S0_CLOSER = 'GH382fixture section0 closer'
P_S1_BODY = 'GH382fixture section1 body'
F_S0 = 'GH382fixture section0 footer'
F_S1 = 'GH382fixture section1 footer'


def build_content_types():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="%s">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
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
            '<Relationship Id="rIdFooter1" Type="%s" Target="footer1.xml"/>'
            '<Relationship Id="rIdFooter2" Type="%s" Target="footer2.xml"/>'
            '</Relationships>') % (PKG_REL_NS, rel % 'styles', rel % 'footer', rel % 'footer')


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
    p1 = '<w:p><w:pPr>%s</w:pPr>%s</w:p>' % (
        sect_pr('rIdFooter1', 11906, 16838, 'portrait', 1, is_final=False), plain_run(P_S0_CLOSER))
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
            '</w:styles>') % W


def build_core_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>GH382fixture</dc:title></cp:coreProperties>')


def build_app_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"/>')


def main(out_path):
    parts = {
        '[Content_Types].xml': build_content_types(),
        '_rels/.rels': build_pkg_rels(),
        'word/_rels/document.xml.rels': build_doc_rels(),
        'word/document.xml': build_document_xml(),
        'word/styles.xml': build_styles_xml(),
        'word/footer1.xml': footer_xml(F_S0),
        'word/footer2.xml': footer_xml(F_S1),
        'docProps/core.xml': build_core_xml(),
        'docProps/app.xml': build_app_xml(),
    }
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 11, 9, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data.encode('utf-8'))


if __name__ == '__main__':
    main(sys.argv[1])
