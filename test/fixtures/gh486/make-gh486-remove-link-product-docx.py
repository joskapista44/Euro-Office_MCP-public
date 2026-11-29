#!/usr/bin/env python3
"""GH #486 U2b (owner review, same card as U1/U2a) -- a SEPARATE fixture for the U2 LIVE product
harness, starting from #486 U1's own landed generator (test/fixtures/gh486/make-gh486-link-
removal-docx.py, test/fixtures/gh486/link-removal.docx -- that pair is a MEASURED, LANDED
artifact and stays byte-UNCHANGED by this patch) and additively extending it with two new
paragraphs this harness needs that U1's own nine never covered: an ENDNOTE-reference-containing
link (U1g's own open item), and a hyperlink ADJACENT to a PAGE field (the NEG control for "a
sibling field survives a removal", the SAME shape test/fixtures/gh378/make-gh378-link-nested-
docx.py's own P_FIELD_ADJ uses). Writing to a NEW output file (remove-link-product.docx, via a
NEW generator script) rather than mutating U1's own pair avoids re-deriving a measured fixture
whose sha256 other artifacts (release/public/policy.json's binaryAllowlist, the U1 LIVE evidence)
already reference.

Every one of U1's original nine paragraphs below is reproduced VERBATIM (same anchor text, same
URL, same XML-building functions) -- this file is NOT a divergent fork, it is U1's own generator
plus two new paragraphs and the two new parts (word/endnotes.xml, the two new content-types/
relationship entries) they need.

Eleven paragraphs, each with ONE globally-unique anchor text:
  P_FIELD_SIMPLE    (U1, unchanged) a `<w:fldSimple w:instr="HYPERLINK ...">` HYPERLINK field --
                    the SIMPLE field form. NOT a <w:hyperlink> element at all.
  P_FIELD_COMPLEX   (U1, unchanged) the SAME HYPERLINK field, written as the COMPLEX form instead.
  P_NOTEIN          (U1, unchanged) GH #378's OWN known shape: a <w:hyperlink> whose content is
                    the visible text run followed by a footnote-reference run.
  P_NOTEIN_END      NEW (U2b): the SAME shape as P_NOTEIN, but the reference run is an
                    <w:endnoteReference> styled `w:rStyle w:val="EndnoteReference"` instead --
                    #486 U1g's own open item (the note-safe unwrap was only LIVE-measured for a
                    footnote; this paragraph is what closes that gap).
  P_SCOPE_1/2/3     (U1, unchanged) three ordinary, independently-resolvable <w:hyperlink>
                    paragraphs.
  P_SCOPE_OUTSIDE   (U1, unchanged) a fourth ordinary hyperlink, placed BEFORE P_SCOPE_1.
  P_PLAIN_CONTROL   (U1, unchanged) one more ordinary hyperlink, OUTSIDE every scope.
  P_FIELD_PAGE_ADJ  NEW (U2b): a PAGE complex field (fldChar begin/instrText/separate/
                    placeholder/end) placed BEFORE a hyperlink in the SAME paragraph, as a
                    SIBLING, never nested inside it -- the NEG control: removing the adjacent link
                    must leave the PAGE field untouched.

Usage: make-gh486-remove-link-product-docx.py <out.docx>
Regeneration check: byte-for-byte reproducible (fixed zipfile mtimes, deterministic string
building, no randomness) -- re-running this script on the same Python must produce an identical
file (sha256 match), the SAME discipline test/fixtures/gh378/make-gh378-link-nested-docx.py and
test/fixtures/gh486/make-gh486-link-removal-docx.py both use.
"""
import sys
import zipfile

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'

P_FIELD_SIMPLE = 'GH486fixture fldSimple HYPERLINK field'
P_FIELD_COMPLEX = 'GH486fixture fldChar HYPERLINK field'
P_NOTEIN = 'GH486fixture link with footnote inside'
P_NOTEIN_END = 'GH486fixture link with endnote inside'
P_SCOPE_OUTSIDE = 'GH486fixture scope outside before'
P_SCOPE_1 = 'GH486fixture scope target one'
P_SCOPE_2 = 'GH486fixture scope target two'
P_SCOPE_3 = 'GH486fixture scope target three'
P_PLAIN_CONTROL = 'GH486fixture plain control after scope'
P_FIELD_PAGE_ADJ_PREFIX = 'FIELDMARK486 '
P_FIELD_PAGE_ADJ = 'GH486fixture link field adjacent'

URL_FIELD_SIMPLE = 'https://example.invalid/gh486/fieldsimple'
URL_FIELD_COMPLEX = 'https://example.invalid/gh486/fieldcomplex'
URL_NOTEIN = 'https://example.invalid/gh486/notein'
URL_NOTEIN_END = 'https://example.invalid/gh486/noteinend'
URL_SCOPE_OUTSIDE = 'https://example.invalid/gh486/scopeoutside'
URL_SCOPE_1 = 'https://example.invalid/gh486/scope1'
URL_SCOPE_2 = 'https://example.invalid/gh486/scope2'
URL_SCOPE_3 = 'https://example.invalid/gh486/scope3'
URL_PLAIN_CONTROL = 'https://example.invalid/gh486/plaincontrol'
URL_FIELD_PAGE_ADJ = 'https://example.invalid/gh486/fieldpageadj'


def hyperlink(rid, inner_xml):
    return '<w:hyperlink r:id="%s">%s</w:hyperlink>' % (rid, inner_xml)


def plain_run(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def footnote_ref_run(note_id):
    """GH #378's own shape (make-gh378-link-nested-docx.py's footnote_ref_run), reused, byte-
    identical to U1's own make-gh486-link-removal-docx.py."""
    return ('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
            '<w:footnoteReference w:id="%d"/></w:r>' % note_id)


def endnote_ref_run(note_id):
    """NEW (U2b): the SAME shape as footnote_ref_run, the endnote counterpart -- a run styled
    `w:rStyle w:val="EndnoteReference"` carrying an <w:endnoteReference> instead."""
    return ('<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr>'
            '<w:endnoteReference w:id="%d"/></w:r>' % note_id)


def field_simple(instr, display_text):
    """A SIMPLE field: one element, the instruction as an attribute, the cached display as its
    own child run -- the form Word writes for a field nobody has edited since the last update."""
    return '<w:fldSimple w:instr="%s">%s</w:fldSimple>' % (instr, plain_run(display_text))


def field_complex(instr, display_text):
    """A COMPLEX field: begin/instrText/separate/<display run(s)>/end, each its own <w:r> -- the
    SAME shape test/fixtures/gh378/make-gh378-link-nested-docx.py's field_run() uses for the PAGE
    field, specialised to a HYPERLINK instruction with a real cached display run."""
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> %s </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '%s'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>' % (instr, plain_run(display_text))
    )


def field_run(instr_text):
    """A minimal fldChar begin/instrText/separate/placeholder/end PAGE field -- the EXACT shape
    test/fixtures/gh378/make-gh378-link-nested-docx.py's own field_run() uses, reused verbatim."""
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> %s </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>1</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>' % instr_text
    )


def build_document_xml():
    note_id = 2  # 0/1 reserved (separator/continuationSeparator), the gh226/gh378 fixtures' own convention

    p_field_simple = '<w:p>%s</w:p>' % field_simple(
        'HYPERLINK &quot;%s&quot;' % URL_FIELD_SIMPLE, P_FIELD_SIMPLE)
    p_field_complex = '<w:p>%s</w:p>' % field_complex(
        'HYPERLINK "%s"' % URL_FIELD_COMPLEX, P_FIELD_COMPLEX)
    p_notein = '<w:p>%s</w:p>' % hyperlink(
        'rIdLinkNotein', plain_run(P_NOTEIN) + footnote_ref_run(note_id))
    # NEW (U2b): the SAME note_id (2) is reused on the endnote side too -- footnotes.xml and
    # endnotes.xml are separate parts/id-spaces, so this does not collide with the footnote above.
    p_notein_end = '<w:p>%s</w:p>' % hyperlink(
        'rIdLinkNoteinEnd', plain_run(P_NOTEIN_END) + endnote_ref_run(note_id))
    p_scope_outside = '<w:p>%s</w:p>' % hyperlink('rIdScopeOutside', plain_run(P_SCOPE_OUTSIDE))
    p_scope_1 = '<w:p>%s</w:p>' % hyperlink('rIdScope1', plain_run(P_SCOPE_1))
    p_scope_2 = '<w:p>%s</w:p>' % hyperlink('rIdScope2', plain_run(P_SCOPE_2))
    p_scope_3 = '<w:p>%s</w:p>' % hyperlink('rIdScope3', plain_run(P_SCOPE_3))
    p_plain_control = '<w:p>%s</w:p>' % hyperlink('rIdPlainControl', plain_run(P_PLAIN_CONTROL))
    # NEW (U2b): the PAGE field sits BEFORE the hyperlink, as a SIBLING in the same paragraph,
    # never nested inside it -- the SAME shape #378's own P_FIELD_ADJ uses.
    p_field_page_adj = '<w:p>%s%s%s</w:p>' % (
        plain_run(P_FIELD_PAGE_ADJ_PREFIX),
        field_run('PAGE'),
        hyperlink('rIdLinkFieldPageAdj', plain_run(P_FIELD_PAGE_ADJ)))

    body = (p_field_simple + p_field_complex + p_notein + p_notein_end
            + p_scope_outside + p_scope_1 + p_scope_2 + p_scope_3 + p_plain_control
            + p_field_page_adj)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="%s" xmlns:r="%s"><w:body>%s'
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>'
        % (W, R_NS, body)
    )


def build_footnotes_xml():
    reserved = (
        '<w:footnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="1"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    )
    custom = (
        '<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r>'
        '<w:r><w:t xml:space="preserve"> GH486fixture footnote content</w:t></w:r></w:p></w:footnote>'
    )
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="%s">%s%s</w:footnotes>'
            % (W, reserved, custom))


def build_endnotes_xml():
    """NEW (U2b): the endnote counterpart of build_footnotes_xml(), same reserved id convention
    (0/1 separator/continuationSeparator), one custom endnote (id 2) carrying its own body text."""
    reserved = (
        '<w:endnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>'
        '<w:endnote w:type="continuationSeparator" w:id="1"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>'
    )
    custom = (
        '<w:endnote w:id="2"><w:p><w:r><w:endnoteRef/></w:r>'
        '<w:r><w:t xml:space="preserve"> GH486fixture endnote content</w:t></w:r></w:p></w:endnote>'
    )
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:endnotes xmlns:w="%s">%s%s</w:endnotes>'
            % (W, reserved, custom))


def build_styles_xml():
    """The SAME minimal style set test/fixtures/gh378/make-gh378-link-nested-docx.py's rev6f
    revision added, reused unchanged -- the 'footnote reference' name P_NOTEIN's own style-based
    classify() read (and the Bridge's rev6d check) both compare against. NEW (U2b):
    'EndnoteReference' -> 'endnote reference', the SAME shape for P_NOTEIN_END."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="%s">'
        '<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/></w:style>'
        '<w:style w:type="character" w:styleId="EndnoteReference"><w:name w:val="endnote reference"/></w:style>'
        '</w:styles>' % W
    )


def build_content_types():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="%s">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
        '<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>'
        '</Types>' % CT_NS
    )


def build_pkg_rels():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
        '<Relationship Id="rId1" Type="%s/officeDocument" Target="word/document.xml"/>'
        '</Relationships>' % (PKG_REL_NS, R_NS)
    )


def build_doc_rels():
    hyperlink_rel = lambda rid, url: (
        '<Relationship Id="%s" Type="%s/hyperlink" Target="%s" TargetMode="External"/>' % (rid, R_NS, url))
    links = ''.join([
        hyperlink_rel('rIdLinkNotein', URL_NOTEIN),
        hyperlink_rel('rIdLinkNoteinEnd', URL_NOTEIN_END),
        hyperlink_rel('rIdScopeOutside', URL_SCOPE_OUTSIDE),
        hyperlink_rel('rIdScope1', URL_SCOPE_1),
        hyperlink_rel('rIdScope2', URL_SCOPE_2),
        hyperlink_rel('rIdScope3', URL_SCOPE_3),
        hyperlink_rel('rIdPlainControl', URL_PLAIN_CONTROL),
        hyperlink_rel('rIdLinkFieldPageAdj', URL_FIELD_PAGE_ADJ),
    ])
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
        '<Relationship Id="rId1" Type="%s/footnotes" Target="footnotes.xml"/>'
        '<Relationship Id="rId2" Type="%s/styles" Target="styles.xml"/>'
        '<Relationship Id="rId3" Type="%s/endnotes" Target="endnotes.xml"/>'
        '%s'
        '</Relationships>' % (PKG_REL_NS, R_NS, R_NS, R_NS, links)
    )


def main(out_path):
    parts = {
        '[Content_Types].xml': build_content_types(),
        '_rels/.rels': build_pkg_rels(),
        'word/_rels/document.xml.rels': build_doc_rels(),
        'word/document.xml': build_document_xml(),
        'word/styles.xml': build_styles_xml(),
        'word/footnotes.xml': build_footnotes_xml(),
        'word/endnotes.xml': build_endnotes_xml(),
    }
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 11, 19, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data)


if __name__ == '__main__':
    main(sys.argv[1])
