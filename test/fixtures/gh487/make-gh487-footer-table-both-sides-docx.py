#!/usr/bin/env python3
"""
GH #487 U4: a NEW fixture, built because the EXISTING footer-table.docx (make-gh487-footer-table-
docx.py) only has a paragraph BEFORE the table -- it cannot measure whether a full-part write that
keeps the table also preserves the table's POSITION when paragraphs exist on BOTH sides of it (the
case a maintainer's own kiosztas names explicitly, internal tracker: "egy reszen, ahol a tablazat ELOTT es
UTAN is van bekezdes").

Offline structural analysis (done before writing this fixture, not guessed): the ONLY previously
measured mechanism for a table-adjacent header/footer rebuild (U1 ROUND5, read-only, never saved)
is RemoveElement (skip the table) + Push -- and `Push` APPENDS AT THE PART'S END. On the EXISTING
footer-table.docx (paragraph BEFORE the table), that mechanism would REMOVE the paragraph, leaving
just [table], then Push the new paragraph AFTER it -- flipping the table from LAST to FIRST. This
fixture exists to let a LIVE probe measure what actually happens to the MIDDLE case, where no
single append-at-end call can be right for both sides at once -- confirming whether `AddElement
(index, element)` (LIVE-proven on the document BODY by several OTHER families -- table-insert.cjs,
image-insert.cjs, paragraphs-insert.cjs, chart-insert.cjs, section-break-remove.cjs -- but NEVER
tried on a header/footer part's own content object) is even available there, and if so, whether it
can correctly re-insert new paragraphs on EACH side of the table independently.

FOOTER (in this order):
  P_BEFORE  'GH487fixture table both-sides before'   -- paragraph 0, BEFORE the table
  TABLE     1 row, 1 cell, text 'GH487fixture both-sides table cell'
  P_AFTER   'GH487fixture table both-sides after'     -- paragraph 1, AFTER the table (raw element
                                                           index 2; `at` in the normalized inventory
                                                           read is 1 -- strictly between 0 and
                                                           paras.length (2), the structural signature
                                                           of "paragraphs on both sides")

HEADER: unused by this fixture (kept minimal -- a single plain paragraph, same convention as the
existing footer-table.docx, so read_headers_footers has something unremarkable to read there too).

No public editor API call builds a <w:tbl> INSIDE a header/footer part in one session (the SAME
reason make-gh487-footer-table-docx.py and make-gh381-rich-header-docx.py are both raw OOXML) --
this fixture is therefore raw OOXML too, uploaded as a disposable copy, the SAME v2 broker `put`
convention every sibling probe in this card uses.

Usage: make-gh487-footer-table-both-sides-docx.py <out.docx>
Regeneration check: byte-for-byte reproducible (fixed zipfile mtimes, deterministic string
building, no randomness) -- re-running this script on the same Python must produce an identical
file (sha256 match), the SAME discipline every sibling fixture generator in this card uses.
"""
import sys
import zipfile

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'

P_BEFORE = 'GH487fixture table both-sides before'
T_CELL = 'GH487fixture both-sides table cell'
P_AFTER = 'GH487fixture table both-sides after'
H_PLAIN = 'GH487fixture both-sides header plain text'


def build_content_types():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="%s">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
            '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
            '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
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
            '<Relationship Id="rIdHeader1" Type="%s" Target="header1.xml"/>'
            '<Relationship Id="rIdFooter1" Type="%s" Target="footer1.xml"/>'
            '</Relationships>') % (PKG_REL_NS, rel % 'styles', rel % 'header', rel % 'footer')


def plain_run(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def table_xml(cell_text):
    """A minimal, valid 1x1 <w:tbl> -- SAME shape as make-gh487-footer-table-docx.py's own table_xml."""
    return (
        '<w:tbl>'
        '<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>'
        '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'
        '<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>'
        '<w:p>%s</w:p>'
        '</w:tc></w:tr>'
        '</w:tbl>'
    ) % plain_run(cell_text)


def build_footer_xml():
    p_before = '<w:p>%s</w:p>' % plain_run(P_BEFORE)
    tbl = table_xml(T_CELL)
    p_after = '<w:p>%s</w:p>' % plain_run(P_AFTER)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:ftr xmlns:w="%s" xmlns:r="%s">%s%s%s</w:ftr>') % (W, R_NS, p_before, tbl, p_after)


def build_header_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:hdr xmlns:w="%s"><w:p>%s</w:p></w:hdr>') % (W, plain_run(H_PLAIN))


def build_document_xml():
    body_p = '<w:p><w:r><w:t>GH487fixture both-sides body text</w:t></w:r></w:p>'
    sect_pr = ('<w:sectPr>'
               '<w:headerReference w:type="default" r:id="rIdHeader1"/>'
               '<w:footerReference w:type="default" r:id="rIdFooter1"/>'
               '<w:pgSz w:w="11906" w:h="16838"/>'
               '<w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>'
               '</w:sectPr>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="%s" xmlns:r="%s">'
            '<w:body>%s%s</w:body></w:document>') % (W, R_NS, body_p, sect_pr)


def build_styles_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:styles xmlns:w="%s">'
            '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>'
            '<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>'
            '</w:styles>') % W


def build_core_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>GH487fixture-both-sides</dc:title></cp:coreProperties>')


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
        'word/header1.xml': build_header_xml(),
        'word/footer1.xml': build_footer_xml(),
        'docProps/core.xml': build_core_xml(),
        'docProps/app.xml': build_app_xml(),
    }
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 11, 21, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data if isinstance(data, bytes) else data.encode('utf-8'))


if __name__ == '__main__':
    main(sys.argv[1])
