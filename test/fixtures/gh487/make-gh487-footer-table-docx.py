#!/usr/bin/env python3
"""
GH #487 U1 LIVE probe fixture: a ONE-section .docx whose FOOTER (default variant) holds a PLAIN
paragraph (P0, the paragraph-mode edit TARGET -- GH #289 H-05 says a table "is left as it is, not
counted, not entered" by paragraph mode, so P0 should stay index 0/1 even with the table present)
followed by a 1x1 TABLE (the paragraph-mode-safe, full-mode-refused content #487 case (c) names).
The HEADER (default variant) holds a single PLAIN-TEXT paragraph -- the NEG CONTROL target at the
same section, same shape as GH #381's own fixture.

FOOTER (in this order):
  P0     'GH487fixture plain paragraph'       -- the paragraph-mode edit TARGET; of=1 (the table
                                                  is not counted per paragraphCountOf/GH #289 H-05)
  TABLE  1 row, 1 cell, text 'GH487fixture table cell' -- the full-mode-refusing content; untouched
                                                  witness (paragraph mode must leave it exactly as is)

HEADER:
  H0  'GH487fixture header plain text'        -- NEG CONTROL target (no table, no rich content)

No public editor API call builds a <w:tbl> INSIDE a header/footer part in one session the way a
body table is built (Api.CreateTable + section insertion has no header/footer analogue) -- the SAME
reason test/fixtures/gh381/make-gh381-rich-header-docx.py gives for its own image/field/mixed-run
paragraphs. This fixture is therefore raw OOXML, uploaded as a disposable copy, the SAME convention.

Usage: make-gh487-footer-table-docx.py <out.docx>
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

P_PLAIN = 'GH487fixture plain paragraph'
T_CELL = 'GH487fixture table cell'
H_PLAIN = 'GH487fixture header plain text'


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
    """A minimal, valid 1x1 <w:tbl>: w:tblPr (grid-less border style omitted -- not needed for
    parsing), w:tblGrid with one column, one w:tr holding one w:tc with one paragraph."""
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
    p0 = '<w:p>%s</w:p>' % plain_run(P_PLAIN)
    tbl = table_xml(T_CELL)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:ftr xmlns:w="%s" xmlns:r="%s">%s%s</w:ftr>') % (W, R_NS, p0, tbl)


def build_header_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:hdr xmlns:w="%s"><w:p>%s</w:p></w:hdr>') % (W, plain_run(H_PLAIN))


def build_document_xml():
    body_p = '<w:p><w:r><w:t>GH487fixture body text</w:t></w:r></w:p>'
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
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>GH487fixture</dc:title></cp:coreProperties>')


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
