#!/usr/bin/env python3
"""
GH #497 U1 LIVE technique-probe fixture: ONE .docx with TWO externally LINKED images (r:link + TargetMode="External") and a separate plain write-target paragraph.

Body paragraphs, in order:
  P0  'GH497fixture intro'                      -- plain
  P1  'GH497fixture linked image reachable'     -- one inline picture, <a:blip r:link="rIdLinkOk">   -> external Target = REACHABLE_PLACEHOLDER
  P2  'GH497fixture linked image unreachable'   -- one inline picture, <a:blip r:link="rIdLinkBad">  -> external Target = UNREACHABLE_URL (RFC 2606 .invalid, never resolvable)
  P3  'GH497fixture write target'               -- plain; the paragraph the probe's WRITE is aimed at (a DIFFERENT paragraph than both images)

The committed bytes carry a REACHABLE_PLACEHOLDER (also .invalid) as the reachable image's Target: the LIVE probe replaces that one Target at upload time with a URL the
document server can really fetch (EURO_M4_ACCESSIBLE_LINK_URL), so the committed bytes stay reproducible and secret-free. No embedded media part exists in the seed
(every image is external), so ANY word/media/* part in a stored package is the editor's own embedding.

Usage: make-gh497-linked-images-docx.py <out.docx>
Regeneration check: byte-for-byte reproducible (fixed zipfile mtimes, deterministic string building, no randomness).
"""
import sys
import zipfile

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'

REACHABLE_PLACEHOLDER = 'https://gh497-reachable-placeholder.invalid/img-ok.png'
UNREACHABLE_URL = 'https://gh497-disposable-nonexistent.invalid/no-such-image.png'

P_INTRO = 'GH497fixture intro'
P_OK = 'GH497fixture linked image reachable'
P_BAD = 'GH497fixture linked image unreachable'
P_TARGET = 'GH497fixture write target'


def drawing(did, name, rid):
    return ('<w:drawing><wp:inline xmlns:wp="%s" distT="0" distB="0" distL="0" distR="0">'
            '<wp:extent cx="914400" cy="914400"/><wp:docPr id="%d" name="%s"/>'
            '<a:graphic xmlns:a="%s"><a:graphicData uri="%s">'
            '<pic:pic xmlns:pic="%s"><pic:nvPicPr><pic:cNvPr id="%d" name="%s"/><pic:cNvPicPr/></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:link="%s" xmlns:r="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
            '</a:graphicData></a:graphic></wp:inline></w:drawing>') % (WP, did, name, A_NS, PIC, PIC, did, name, rid, R_NS)


def para(text, dr=None):
    return '<w:p><w:r><w:t>%s</w:t></w:r>%s</w:p>' % (text, ('<w:r>%s</w:r>' % dr) if dr else '')


def build_document_xml():
    body = (para(P_INTRO)
            + para(P_OK, drawing(1, 'LinkedReachable', 'rIdLinkOk'))
            + para(P_BAD, drawing(2, 'LinkedUnreachable', 'rIdLinkBad'))
            + para(P_TARGET))
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="%s"><w:body>%s</w:body></w:document>' % (W, body)


def build_doc_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rIdLinkOk" Type="%s/image" Target="%s" TargetMode="External"/>'
            '<Relationship Id="rIdLinkBad" Type="%s/image" Target="%s" TargetMode="External"/>'
            '</Relationships>') % (PKG_REL_NS, R_NS, REACHABLE_PLACEHOLDER, R_NS, UNREACHABLE_URL)


def build_content_types():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="%s">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '</Types>') % CT_NS


def build_pkg_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="%s">'
            '<Relationship Id="rId1" Type="%s/officeDocument" Target="word/document.xml"/>'
            '</Relationships>') % (PKG_REL_NS, R_NS)


def main(out_path):
    parts = {
        '[Content_Types].xml': build_content_types(),
        '_rels/.rels': build_pkg_rels(),
        'word/_rels/document.xml.rels': build_doc_rels(),
        'word/document.xml': build_document_xml(),
    }
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 11, 22, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data.encode('utf-8'))


if __name__ == '__main__':
    assert len(sys.argv) == 2, 'usage: make-gh497-linked-images-docx.py <out.docx>'
    main(sys.argv[1])
