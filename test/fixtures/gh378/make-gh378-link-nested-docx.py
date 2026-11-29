#!/usr/bin/env python3
"""GH #378 U2b-2 -- a DOCX whose hyperlinks carry what the #378 U2b-1 LIVE probe could NOT construct through
the public editor API (a maintainer's comment #ref: 'komment/labjegyzet a link BELSEJEBEN publikus API-val nem
gyarthato -- keszits egy OOXML-bol epitett .docx-et'), written as raw OOXML, the SAME minimal, dependency-free
technique test/fixtures/gh226/make-multinote-docx.py and test/fixtures/gh225/make-multilevel-docx.py use.

Five paragraphs, each with ONE globally-unique anchor text (so a the production host harness can locate them by text alone):
  P_PLAIN    a plain external hyperlink, no extras.
  P_FMT      a hyperlink whose run carries bold+italic+a character style name ('Strong') DIRECTLY ON THE RUN,
             so a remove_link candidate's "other run-formatting survives" check has something non-default to
             verify (the hyperlink's own RStyle/'Hyperlink' override is SEPARATE from this).
  P_NOTEIN   a hyperlink whose OWN content (inside <w:hyperlink>...</w:hyperlink>) is TWO runs: the visible
             text, then a run carrying <w:footnoteReference>, its run styled `w:rStyle w:val="FootnoteReference"`
             (now RESOLVABLE to the name "footnote reference" via word/styles.xml, rev6f -- the typical Word
             document shape: the adapter's own classify() style-based containsNoteRef read sees it and refuses
             BEFORE any dispatch to the driver). The footnote-reference run physically sits INSIDE the
             hyperlink wrapper -- the nested case the U2b-1 probe's SETUP could not build through
             AddHyperlink + AddFootnote (a maintainer's SEED_DIAG finding), and the STRICTER test of a candidate's
             content-loop than a sibling footnote ever was.
  P_NOTEIN_NOSTYLE  rev6f (GH #378, a maintainer's the production host R3 rev6e finding): the SAME nested-footnote shape as P_NOTEIN,
             but the reference run carries NO `w:rStyle` at all (bare `<w:footnoteReference>`, no `w:rPr`) --
             a style-based read (the adapter's classify() AND the Bridge's rev6d check alike) sees nothing to
             classify, so this is the ONLY fixture paragraph that reaches the Bridge's rev6e element-Type
             (57/73) guard as the SOLE line of defense before RemoveHyperlink.
  P_COMMENTIN a hyperlink whose OWN content contains <w:commentRangeStart>, the text run, <w:commentRangeEnd>,
             AND the <w:commentReference> run -- i.e. the ENTIRE comment anchor (start, end, and the
             reference mark) nested inside the hyperlink, not merely overlapping it from outside.
  P_FIELD_ADJ a PAGE complex field (fldChar begin/instrText/separate/placeholder/end) placed BEFORE a
             hyperlink in the SAME paragraph, NOT nested inside it -- the sibling-survival case.

rev6f also adds word/styles.xml -- MINIMAL, two character styles only (`FootnoteReference` -> w:name
"footnote reference", `EndnoteReference` -> w:name "endnote reference", the SAME names docx-driver.cjs's
own style-name read and the Bridge's rev6d check both compare against). `Strong` and `CommentReference`
(referenced by P_FMT / P_COMMENTIN) stay UNDEFINED, unchanged from before this patch -- out of this
task's scope, and their checks never depended on the style NAME resolving.

Usage: make-gh378-link-nested-docx.py <out.docx>
Regeneration check: byte-for-byte reproducible (fixed zipfile mtimes, deterministic string building, no
randomness) -- re-running this script on the same Python must produce an identical file (sha256 match).
"""
import sys
import zipfile

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'

P_PLAIN = 'GH378fixture link plain'
P_FMT = 'GH378fixture link formatted'
P_NOTEIN = 'GH378fixture link with footnote inside'
P_NOTEIN_NOSTYLE = 'GH378fixture link with footnote inside no style'
P_COMMENTIN = 'GH378fixture link with comment inside'
P_FIELD_ADJ_PREFIX = 'FIELDMARK378 '
P_FIELD_ADJ = 'GH378fixture link field adjacent'

URL_PLAIN = 'https://example.invalid/gh378/plain'
URL_FMT = 'https://example.invalid/gh378/fmt'
URL_NOTEIN = 'https://example.invalid/gh378/notein'
URL_NOTEIN_NOSTYLE = 'https://example.invalid/gh378/noteinnostyle'
URL_COMMENTIN = 'https://example.invalid/gh378/commentin'
URL_FIELD_ADJ = 'https://example.invalid/gh378/fieldadj'

COMMENT_TEXT = 'GH378fixture comment inside the link'
COMMENT_AUTHOR = 'gh378-fixture'
COMMENT_DATE = '2026-11-09T00:00:00Z'


def hyperlink(rid, inner_xml):
    return '<w:hyperlink r:id="%s">%s</w:hyperlink>' % (rid, inner_xml)


def plain_run(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def formatted_run(text):
    return ('<w:r><w:rPr><w:rStyle w:val="Strong"/><w:b/><w:i/></w:rPr>'
            '<w:t xml:space="preserve">%s</w:t></w:r>' % text)


def footnote_ref_run(note_id):
    return ('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>'
            '<w:footnoteReference w:id="%d"/></w:r>' % note_id)


def footnote_ref_run_no_style(note_id):
    """rev6f (GH #378): the SAME marker, but with NO w:rPr/w:rStyle at all -- a style-based read has
    nothing to resolve. Only the engine's own content-element Type (57) identifies this run."""
    return '<w:r><w:footnoteReference w:id="%d"/></w:r>' % note_id


def comment_reference_run(comment_id):
    return ('<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>'
            '<w:commentReference w:id="%d"/></w:r>' % comment_id)


def field_run(instr_text):
    """A minimal fldChar begin/instrText/separate/placeholder/end sequence, each its own <w:r>
    (the standard Word shape -- field codes do not share a run with surrounding text)."""
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> %s </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>1</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>' % instr_text
    )


def build_document_xml():
    note_id = 2  # 0/1 reserved (separator/continuationSeparator), the gh226 fixture's own convention
    note_id_nostyle = 3  # rev6f (GH #378): a second, distinct footnote for P_NOTEIN_NOSTYLE
    comment_id = 0

    # P_PLAIN
    p_plain = '<w:p>%s</w:p>' % hyperlink('rIdLinkPlain', plain_run(P_PLAIN))

    # P_FMT -- bold+italic+'Strong' DIRECTLY on the hyperlink's own run, so a removal candidate's
    # "other run-formatting survives" check has a non-default property to verify.
    p_fmt = '<w:p>%s</w:p>' % hyperlink('rIdLinkFmt', formatted_run(P_FMT))

    # P_NOTEIN -- the footnote-reference run is a CHILD of the hyperlink, not a sibling after it.
    p_notein = '<w:p>%s</w:p>' % hyperlink(
        'rIdLinkNotein', plain_run(P_NOTEIN) + footnote_ref_run(note_id))

    # P_NOTEIN_NOSTYLE -- rev6f: the SAME nested shape, but the reference run carries no rStyle --
    # only the Bridge's rev6e element-Type check (not a style-name read) can see it.
    p_notein_nostyle = '<w:p>%s</w:p>' % hyperlink(
        'rIdLinkNoteinNoStyle', plain_run(P_NOTEIN_NOSTYLE) + footnote_ref_run_no_style(note_id_nostyle))

    # P_COMMENTIN -- commentRangeStart, the text, commentRangeEnd, AND the reference run are all
    # children of the SAME hyperlink.
    p_commentin = '<w:p>%s</w:p>' % hyperlink(
        'rIdLinkCommentin',
        '<w:commentRangeStart w:id="%d"/>' % comment_id
        + plain_run(P_COMMENTIN)
        + '<w:commentRangeEnd w:id="%d"/>' % comment_id
        + comment_reference_run(comment_id))

    # P_FIELD_ADJ -- the PAGE field sits BEFORE the hyperlink, as a SIBLING in the same paragraph,
    # never inside the <w:hyperlink> element.
    p_field_adj = '<w:p>%s%s%s</w:p>' % (
        plain_run(P_FIELD_ADJ_PREFIX),
        field_run('PAGE'),
        hyperlink('rIdLinkFieldAdj', plain_run(P_FIELD_ADJ)))

    body = p_plain + p_fmt + p_notein + p_notein_nostyle + p_commentin + p_field_adj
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
        '<w:r><w:t xml:space="preserve"> GH378fixture footnote content</w:t></w:r></w:p></w:footnote>'
    )
    # rev6f (GH #378): a second, distinct footnote body for P_NOTEIN_NOSTYLE's reference (w:id=3).
    custom_nostyle = (
        '<w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r>'
        '<w:r><w:t xml:space="preserve"> GH378fixture second footnote content</w:t></w:r></w:p></w:footnote>'
    )
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="%s">%s%s%s</w:footnotes>'
            % (W, reserved, custom, custom_nostyle))


def build_comments_xml():
    comment = (
        '<w:comment w:id="0" w:author="%s" w:date="%s" w:initials="GHF">'
        '<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p></w:comment>'
        % (COMMENT_AUTHOR, COMMENT_DATE, COMMENT_TEXT)
    )
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="%s">%s</w:comments>'
            % (W, comment))


def build_styles_xml():
    """rev6f (GH #378): MINIMAL -- only the two character styles this task needs, by the SAME names
    docx-driver.cjs's own style-name read and the Bridge's rev6d check both compare against ('footnote
    reference' / 'endnote reference'). 'Strong' and 'CommentReference' (used by P_FMT / P_COMMENTIN)
    stay UNDEFINED, exactly as before this patch -- out of scope, their checks never needed the name."""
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
        '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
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
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
        '<Relationship Id="rId1" Type="%s/footnotes" Target="footnotes.xml"/>'
        '<Relationship Id="rId2" Type="%s/comments" Target="comments.xml"/>'
        '<Relationship Id="rId3" Type="%s/styles" Target="styles.xml"/>'
        '%s%s%s%s%s%s'
        '</Relationships>' % (
            PKG_REL_NS, R_NS, R_NS, R_NS,
            hyperlink_rel('rIdLinkPlain', URL_PLAIN),
            hyperlink_rel('rIdLinkFmt', URL_FMT),
            hyperlink_rel('rIdLinkNotein', URL_NOTEIN),
            hyperlink_rel('rIdLinkNoteinNoStyle', URL_NOTEIN_NOSTYLE),
            hyperlink_rel('rIdLinkCommentin', URL_COMMENTIN),
            hyperlink_rel('rIdLinkFieldAdj', URL_FIELD_ADJ),
        )
    )


def main(out_path):
    parts = {
        '[Content_Types].xml': build_content_types(),
        '_rels/.rels': build_pkg_rels(),
        'word/_rels/document.xml.rels': build_doc_rels(),
        'word/document.xml': build_document_xml(),
        'word/styles.xml': build_styles_xml(),
        'word/footnotes.xml': build_footnotes_xml(),
        'word/comments.xml': build_comments_xml(),
    }
    with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            info = zipfile.ZipInfo(name, date_time=(2026, 11, 9, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data)


if __name__ == '__main__':
    main(sys.argv[1])
