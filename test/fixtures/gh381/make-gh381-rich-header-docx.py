#!/usr/bin/env python3
"""
GH #381 U2 LIVE probe fixture: a ONE-section .docx whose FOOTER (default variant) holds FOUR
paragraphs -- plain text, an inline image, a PAGE field, and a mixed-formatting (two-run)
paragraph -- the exact combination U1's card description names ("kep, tablazat, tobb bekezdes,
vegyes formazas, mezo (PAGE)", minus a table: a table's full-mode refusal is already read-proven
by U1 finding #2, not re-measured live here). The HEADER (default variant) holds a single
PLAIN-TEXT paragraph -- the NEG CONTROL target at "the same spot" (the same, one, section).

FOOTER paragraphs (0-indexed, this order):
  P0  'GH381fixture plain paragraph'              -- the paragraph-mode edit TARGET
  P1  an inline image (no text)                    -- untouched-content witness #1
  P2  a PAGE complex field (fldChar begin/instrText/separate/placeholder/end), no plain text
                                                     -- untouched-content witness #2
  P3  two text runs, DIFFERENT formatting: 'GH381fixture bold' (bold) + 'GH381fixture italic' (italic)
                                                     -- untouched-content witness #3, AND the
                                                     paragraph-mode "exactly one text run" refusal's
                                                     own NEG fixture (U1 finding #3)

HEADER paragraph:
  H0  'GH381fixture header plain text'              -- NEG CONTROL target (no rich content at all)

No public editor API call can construct an image/field/mixed-run paragraph INSIDE a header/footer
part in one session the way GH #380's own in-session SETUP builds body content -- the SAME reason
test/fixtures/gh378/make-gh378-link-nested-docx.py gives for its own raw-OOXML approach. This
fixture is therefore raw OOXML, uploaded as a disposable copy, the SAME convention.

Usage: make-gh381-rich-header-docx.py <out.docx>
Regeneration check: byte-for-byte reproducible (fixed zipfile mtimes, deterministic string
building, no randomness, a fixed raw PNG) -- re-running this script on the same Python must
produce an identical file (sha256 match).
"""
import struct
import sys
import zipfile
import zlib

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'

P_PLAIN = 'GH381fixture plain paragraph'
P_BOLD = 'GH381fixture bold'
P_ITALIC = 'GH381fixture italic'
H_PLAIN = 'GH381fixture header plain text'


def raw_png_2x2():
    """A minimal, deterministic 2x2 RGB PNG built with stdlib only (zlib/struct), the SAME
    technique the build-docx-no-libs skill documents: no filter (byte 0 per scanline), 8-bit RGB."""
    width, height = 2, 2
    def chunk(tag, data):
        c = tag + data
        return struct.pack('>I', len(data)) + c + struct.pack('>I', zlib.crc32(c) & 0xffffffff)
    sig = b'\x89PNG\r\n\x1a\n'
    ihdr = chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0))
    raw = b''
    row = bytes([0xC8, 0x3C, 0x3C]) * width  # a flat reddish fill, per row
    for _ in range(height):
        raw += b'\x00' + row
    idat = chunk(b'IDAT', zlib.compress(raw))
    iend = chunk(b'IEND', b'')
    return sig + ihdr + idat + iend


def build_content_types():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="%s">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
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


def build_footer_rels():
    rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rIdImg1" Type="%s" Target="media/image1.png"/>'
            '</Relationships>') % (PKG_REL_NS, rel)


def plain_run(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def bold_run(text):
    return '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>' % text


def italic_run(text):
    return '<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">%s</w:t></w:r>' % text


def field_run(instr_text):
    """A minimal fldChar begin/instrText/separate/placeholder/end sequence, each its own <w:r>
    (the SAME shape test/fixtures/gh378/make-gh378-link-nested-docx.py already uses for PAGE)."""
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> %s </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>1</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>' % instr_text
    )


def image_run():
    """An inline drawing run (no text) -- a MINIMAL <w:drawing><wp:inline>...<pic:pic> referencing
    media/image1.png via rIdImg1 (the footer's OWN rels)."""
    emu = 254000  # ~0.2cm per side, tiny -- presence is the point, not appearance
    return (
        '<w:r><w:drawing>'
        '<wp:inline xmlns:wp="%s" distT="0" distB="0" distL="0" distR="0">'
        '<wp:extent cx="%d" cy="%d"/>'
        '<wp:docPr id="1" name="GH381fixtureImage"/>'
        '<a:graphic xmlns:a="%s">'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic xmlns:pic="%s">'
        '<pic:nvPicPr><pic:cNvPr id="1" name="GH381fixtureImage"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill><a:blip r:embed="rIdImg1" xmlns:r="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
    ) % (WP_NS, emu, emu, A_NS, PIC_NS, R_NS, emu, emu)


def build_footer_xml():
    p0 = '<w:p>%s</w:p>' % plain_run(P_PLAIN)
    p1 = '<w:p>%s</w:p>' % image_run()
    p2 = '<w:p>%s</w:p>' % field_run('PAGE')
    p3 = '<w:p>%s%s</w:p>' % (bold_run(P_BOLD), italic_run(P_ITALIC))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:ftr xmlns:w="%s" xmlns:r="%s">%s%s%s%s</w:ftr>') % (W, R_NS, p0, p1, p2, p3)


def build_header_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:hdr xmlns:w="%s"><w:p>%s</w:p></w:hdr>') % (W, plain_run(H_PLAIN))


def build_document_xml():
    body_p = '<w:p><w:r><w:t>GH381fixture body text</w:t></w:r></w:p>'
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
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>GH381fixture</dc:title></cp:coreProperties>')


def build_app_xml():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"/>')


def main(out_path):
    parts = {
        '[Content_Types].xml': build_content_types(),
        '_rels/.rels': build_pkg_rels(),
        'word/_rels/document.xml.rels': build_doc_rels(),
        'word/_rels/footer1.xml.rels': build_footer_rels(),
        'word/document.xml': build_document_xml(),
        'word/styles.xml': build_styles_xml(),
        'word/header1.xml': build_header_xml(),
        'word/footer1.xml': build_footer_xml(),
        'docProps/core.xml': build_core_xml(),
        'docProps/app.xml': build_app_xml(),
    }
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 11, 9, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data if isinstance(data, bytes) else data.encode('utf-8'))
        img = zipfile.ZipInfo('word/media/image1.png', date_time=(2026, 11, 9, 0, 0, 0))
        img.compress_type = zipfile.ZIP_DEFLATED
        z.writestr(img, raw_png_2x2())


if __name__ == '__main__':
    main(sys.argv[1])
