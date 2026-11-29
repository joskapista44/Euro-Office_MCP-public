#!/usr/bin/env python3
"""GH #486 U1 -- a DOCX whose links exercise the three cases the issue (follow-up #378, rejected
2026-11-19) names, written as raw OOXML (the SAME minimal, dependency-free technique
test/fixtures/gh378/make-gh378-link-nested-docx.py already uses -- some paragraphs below are a
direct, intentional REUSE of that generator's shapes, to keep the two fixtures' known-behaviour
comparable).

Nine paragraphs, each with ONE globally-unique anchor text:
  P_FIELD_SIMPLE   a `<w:fldSimple w:instr="HYPERLINK ...">` HYPERLINK field -- the SIMPLE field
                   form (no begin/separate/end run sequence; Word writes this for an unedited
                   field). NOT a <w:hyperlink> element at all. Case (1) of the issue.
  P_FIELD_COMPLEX  the SAME HYPERLINK field, written as the COMPLEX form instead: fldChar
                   begin -> instrText "HYPERLINK \"...\"" -> fldChar separate -> the displayed
                   run -> fldChar end. The two sub-shapes Word itself can produce for the SAME
                   field type -- case (1), the other half.
  P_NOTEIN         GH #378's OWN known shape, byte-for-byte: a <w:hyperlink> whose content is the
                   visible text run followed by a footnote-reference run, styled
                   `w:rStyle w:val="FootnoteReference"`. REUSED, not reinvented, so this probe's
                   result is directly comparable to the already-measured rev6d/rev6e refusal
                   (docx-link-contains-note-reference-unsupported) -- case (2) BASELINE, a
                   regression check, not a new fix attempt.
  P_SCOPE_1/2/3    three ordinary, independently-resolvable <w:hyperlink> paragraphs (ADJACENT,
                   same shape as #378's P_PLAIN) -- the in-scope targets for case (3), "remove
                   every link in a scope".
  P_SCOPE_OUTSIDE  a fourth ordinary hyperlink, placed BEFORE P_SCOPE_1 (outside the probe's own
                   bounded scope, which starts at P_SCOPE_1) -- proves a bounded-scope removal
                   stops at its own boundary, never touching a link outside it.
  P_PLAIN_CONTROL  one more ordinary hyperlink, OUTSIDE every scope this probe defines (after
                   P_SCOPE_3) -- the probe's own POSITIVE control for "an ordinary ,
                   already-measured removal still works", independent of the three new cases.

Usage: make-gh486-link-removal-docx.py <out.docx>
Regeneration check: byte-for-byte reproducible (fixed zipfile mtimes, deterministic string
building, no randomness) -- re-running this script on the same Python must produce an identical
file (sha256 match), the SAME discipline test/fixtures/gh378/make-gh378-link-nested-docx.py uses.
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
P_SCOPE_OUTSIDE = 'GH486fixture scope outside before'
P_SCOPE_1 = 'GH486fixture scope target one'
P_SCOPE_2 = 'GH486fixture scope target two'
P_SCOPE_3 = 'GH486fixture scope target three'
P_PLAIN_CONTROL = 'GH486fixture plain control after scope'

URL_FIELD_SIMPLE = 'https://example.invalid/gh486/fieldsimple'
URL_FIELD_COMPLEX = 'https://example.invalid/gh486/fieldcomplex'
URL_NOTEIN = 'https://example.invalid/gh486/notein'
URL_SCOPE_OUTSIDE = 'https://example.invalid/gh486/scopeoutside'
URL_SCOPE_1 = 'https://example.invalid/gh486/scope1'
URL_SCOPE_2 = 'https://example.invalid/gh486/scope2'
URL_SCOPE_3 = 'https://example.invalid/gh486/scope3'
URL_PLAIN_CONTROL = 'https://example.invalid/gh486/plaincontrol'


def hyperlink(rid, inner_xml):
    return '<w:hyperlink r:id="%s">%s</w:hyperlink>' % (rid, inner_xml)


def plain_run(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def footnote_ref_run(note_id):
    """GH #378's own shape (make-gh378-link-nested-docx.py's footnote_ref_run), reused."""
    return ('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
            '<w:footnoteReference w:id="%d"/></w:r>' % note_id)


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


def build_document_xml():
    note_id = 2  # 0/1 reserved (separator/continuationSeparator), the gh226/gh378 fixtures' own convention

    p_field_simple = '<w:p>%s</w:p>' % field_simple(
        'HYPERLINK &quot;%s&quot;' % URL_FIELD_SIMPLE, P_FIELD_SIMPLE)
    p_field_complex = '<w:p>%s</w:p>' % field_complex(
        'HYPERLINK "%s"' % URL_FIELD_COMPLEX, P_FIELD_COMPLEX)
    p_notein = '<w:p>%s</w:p>' % hyperlink(
        'rIdLinkNotein', plain_run(P_NOTEIN) + footnote_ref_run(note_id))
    p_scope_outside = '<w:p>%s</w:p>' % hyperlink('rIdScopeOutside', plain_run(P_SCOPE_OUTSIDE))
    p_scope_1 = '<w:p>%s</w:p>' % hyperlink('rIdScope1', plain_run(P_SCOPE_1))
    p_scope_2 = '<w:p>%s</w:p>' % hyperlink('rIdScope2', plain_run(P_SCOPE_2))
    p_scope_3 = '<w:p>%s</w:p>' % hyperlink('rIdScope3', plain_run(P_SCOPE_3))
    p_plain_control = '<w:p>%s</w:p>' % hyperlink('rIdPlainControl', plain_run(P_PLAIN_CONTROL))

    body = (p_field_simple + p_field_complex + p_notein
            + p_scope_outside + p_scope_1 + p_scope_2 + p_scope_3 + p_plain_control)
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


def build_styles_xml():
    """The SAME minimal style set test/fixtures/gh378/make-gh378-link-nested-docx.py's rev6f
    revision added, reused unchanged -- the 'footnote reference' name P_NOTEIN's own style-based
    classify() read (and the Bridge's rev6d check) both compare against."""
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="%s">'
        '<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/></w:style>'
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
        hyperlink_rel('rIdScopeOutside', URL_SCOPE_OUTSIDE),
        hyperlink_rel('rIdScope1', URL_SCOPE_1),
        hyperlink_rel('rIdScope2', URL_SCOPE_2),
        hyperlink_rel('rIdScope3', URL_SCOPE_3),
        hyperlink_rel('rIdPlainControl', URL_PLAIN_CONTROL),
    ])
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
        '<Relationship Id="rId1" Type="%s/footnotes" Target="footnotes.xml"/>'
        '<Relationship Id="rId2" Type="%s/styles" Target="styles.xml"/>'
        '%s'
        '</Relationships>' % (PKG_REL_NS, R_NS, R_NS, links)
    )


def main(out_path):
    parts = {
        '[Content_Types].xml': build_content_types(),
        '_rels/.rels': build_pkg_rels(),
        'word/_rels/document.xml.rels': build_doc_rels(),
        'word/document.xml': build_document_xml(),
        'word/styles.xml': build_styles_xml(),
        'word/footnotes.xml': build_footnotes_xml(),
    }
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 11, 19, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data)


if __name__ == '__main__':
    main(sys.argv[1])
