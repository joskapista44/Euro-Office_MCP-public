#!/usr/bin/env python3
"""
GH #479 U11.2c-B / U11.2c-A (parent #467) -- OFFLINE build of the euro-office-bridge-word-v1 patchVersion /10 CANDIDATE, EXTENDED with TWO more capabilities:

  docx.hyperlink.remove.tracked.write/v1   (kind WRITE, mutation TARGETED)   -- U11.2c-B
  docx.hyperlink.add.tracked.write/v1      (kind WRITE, mutation TARGETED)   -- U11.2c-A (this script's FOURTH and FIFTH substitution parts: the manifest entry and the helper/impl both grow, the anchors are the SAME two)

The /10 block the rev10-candidate build already produces (group-child image resize + replace) is the INPUT here, sha pinned; this script only ADDS the two tracked link capabilities to it by
exact substitutions (two anchors, each asserted to occur exactly once) and never touches the rev10-candidate files. patchVersion stays /10 (the capability joins the same revision). Deterministic: same input
-> same output sha.

What the capability is (the MEASURED technique, LIVE q-v101: remove.tracked-replace-sibling, reversible 2/2 -- reject_all == the state before, accept_all == the track-OFF remove):
  with track mode ON (the CALLER's tracked bracket sets it; this handler never switches the document's track flag on, it refuses `track-mode-off` -- it only flips it OFF for the property copy
  and back), the displayed text of the plain hyperlink is added as a NEW run at the paragraph END, OUTSIDE the wrapper, with the link run's own direct run properties copied on and the hyperlink
  style / colour / underline cleared (so the plain text looks plain), explicitly marked as an insertion (ParaRun.SetReviewType(2)); then the hyperlink's own range is deleted (a tracked deletion of the
  wrapper's runs). Reject restores the link, accept leaves the plain text. This reaches ENGINE-INTERNAL members (the raw run, Get_TextPr / Set_Pr / SetReviewType) -- the reason it lives in the Bridge.
  Named limits (refused, never guessed): the link must be the LAST element of its paragraph; a HYPERLINK field-code link and a link that contains a footnote / endnote reference are not handled here.

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE. The LIVE (the harness MODE=v10) is the acceptance gate before any patchVersion bump ships.

Usage:
  build-rev10b.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import json
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def atomic_write_bytes(path, data):
    """write_bytes() truncates in place -- a concurrent reader (another test file's own build-rev10b.py
    run, racing in a separate npm-test worker) can observe a partial/empty file mid-write. A temp file
    in the SAME directory + os.replace() is atomic on a POSIX filesystem: any reader sees either the
    old complete file or the new one, never a partial one. internal tracker."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)
V10_FILE = HERE.parent / "rev10-candidate" / "bridge-block.js"
V10_FILE_SHA = "8f24c74045d13bfbccb899c36e5a4e35b00cadb9b3f275279dbbb8e682eee279"
V10_FILE_SIZE = 62348


def sha(b):
    return hashlib.sha256(b).hexdigest()


REASONS = ("bad-args, document-unavailable, target-not-found, target-ambiguous, track-mode-off, internal-missing, "
           "tracked-remove-unsupported-target, tracked-remove-link-not-last, added-run-missing, write-threw")

ENTRY = (
    '{ id: "docx.hyperlink.remove.tracked.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one plain hyperlink, resolved by { text, matchText? } exactly like docx.hyperlink.remove.write/v1 (text = the exact text of the hosting paragraph, matchText = the link displayed text when '
    'the paragraph has several). REQUIRES the document track mode to be ON (the caller sets it; refused track-mode-off otherwise). The link displayed text is added as a NEW run at the paragraph END, OUTSIDE the '
    'wrapper, carrying the link run own direct run properties with the hyperlink style / colour / underline cleared, explicitly marked an insertion (ParaRun.SetReviewType(2)); then the link own range is deleted '
    '(a tracked deletion of the wrapper runs), so rejecting every change restores the link and accepting leaves the plain text. '
    'Named limits, refused: the link must be the LAST element of its paragraph that carries content -- trailing EMPTY runs (the engine keeps one after a link: LIVE test server /10, elementsCount 3 = run, hyperlink, empty run; an ApiRun has NO GetElementsCount there) are skipped; any other trailing element refuses (tracked-remove-link-not-last); a HYPERLINK field-code link or a link containing a footnote / endnote reference is '
    'tracked-remove-unsupported-target. There is NO post-write re-check of the link listing: after a TRACKED deletion the wrapper may well still be listed (unmeasured), so the handler proves only that the engine accepted the delete (range.Delete() === true); the product proves the write from the stored revisions. reasons: ' + REASONS + ' (GH #479 U11.2c-B, word /10)" }, '
)

HELPER = (
    'function eoHyperlinkRemoveTracked(args) { '
    'if (!args || typeof args !== "object" || typeof args.text !== "string" || args.text === "") return { ok: false, reason: "bad-args" }; '
    'if (args.matchText !== undefined && (typeof args.matchText !== "string" || args.matchText === "")) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetElementsCount !== "function" || typeof doc.GetElement !== "function" || typeof doc.IsTrackRevisions !== "function" || typeof doc.SetTrackRevisions !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var trackOn; try { trackOn = doc.IsTrackRevisions(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (trackOn !== true) return { ok: false, reason: "track-mode-off" }; '
    'var n; try { n = doc.GetElementsCount(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'var para = null, ambiguous = false; '
    'for (var i = 0; i < n; i += 1) { var el; try { el = doc.GetElement(i); } catch (e) { el = null; } '
    'if (el && typeof el.GetClassType === "function" && el.GetClassType() === "paragraph") { '
    'var t; try { t = String(el.GetText({ Numbering: false }) || "").replace(/\\r\\n$/, ""); } catch (e) { t = null; } '
    'if (t !== null && t === args.text) { if (para) ambiguous = true; else para = el; } } } '
    'if (ambiguous) return { ok: false, reason: "target-ambiguous" }; '
    'if (!para) return { ok: false, reason: "target-not-found" }; '
    'var hits = findHyperlinks(para); if (hits === null) return { ok: false, reason: "internal-missing" }; '
    'var fieldHits = findHyperlinkFieldsByContent(para); '
    'var target = null; '
    'if (args.matchText !== undefined) { for (var k = 0; k < hits.length; k += 1) { var lt; try { lt = hits[k].GetDisplayedText(); } catch (e) { lt = null; } if (lt === args.matchText) { if (target) return { ok: false, reason: "target-ambiguous" }; target = hits[k]; } } '
    'for (var fk = 0; fk < fieldHits.length; fk += 1) { if (fieldHits[fk].text === args.matchText) return { ok: false, reason: "tracked-remove-unsupported-target" }; } '
    'if (!target) return { ok: false, reason: "target-not-found" }; } '
    'else { if (fieldHits.length > 0) return { ok: false, reason: "tracked-remove-unsupported-target" }; if (hits.length === 0) return { ok: false, reason: "target-not-found" }; if (hits.length > 1) return { ok: false, reason: "target-ambiguous" }; target = hits[0]; } '
    'if (hasNoteReference(target)) return { ok: false, reason: "tracked-remove-unsupported-target" }; '
    'var raw; try { raw = typeof target.private_GetImpl === "function" ? target.private_GetImpl() : null; } catch (e) { raw = null; } '
    'if (!raw) return { ok: false, reason: "internal-missing" }; '
    'var noteElem; try { noteElem = hasNoteReferenceInContent(raw); } catch (e) { noteElem = null; } '
    'if (noteElem === null) return { ok: false, reason: "internal-missing" }; if (noteElem === true) return { ok: false, reason: "tracked-remove-unsupported-target" }; '
    'var cnt; try { cnt = para.GetElementsCount(); } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'var li = cnt - 1; while (li >= 0) { var pe = null; try { pe = para.GetElement(li); } catch (e) { pe = null; } '
    'var emptyRun = false; try { emptyRun = !!pe && typeof pe.GetClassType === "function" && pe.GetClassType() === "run" && typeof pe.GetText === "function" && String(pe.GetText({ Numbering: false })) === "" && (typeof pe.GetElementsCount !== "function" || pe.GetElementsCount() === 0); } catch (e) { emptyRun = false; } '
    'if (!emptyRun) break; li -= 1; } '
    'var last = null; try { last = li >= 0 ? para.GetElement(li) : null; } catch (e) { last = null; } '
    'var lastIsTarget = false; try { lastIsTarget = !!last && typeof last.GetClassType === "function" && last.GetClassType() === "hyperlink" && last.GetDisplayedText() === target.GetDisplayedText(); } catch (e) { lastIsTarget = false; } '
    'if (!lastIsTarget) return { ok: false, reason: "tracked-remove-link-not-last" }; '
    'var shown; try { shown = String(target.GetDisplayedText()); } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'var lr0 = null; try { lr0 = typeof target.GetElement === "function" ? target.GetElement(0) : null; } catch (e) { lr0 = null; } '
    'var lrun = lr0 && lr0.Run ? lr0.Run : null; '
    'var linkPr = null; try { linkPr = lrun && typeof lrun.Get_TextPr === "function" ? lrun.Get_TextPr() : null; } catch (e) { linkPr = null; } '
    'var added; try { added = para.AddText(shown); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'var addedRun = added && added.Run ? added.Run : null; '
    'if (!addedRun || typeof addedRun.SetReviewType !== "function") return { ok: false, reason: "added-run-missing" }; '
    'try { doc.SetTrackRevisions(false); try { '
    'if (linkPr && typeof addedRun.Set_Pr === "function") addedRun.Set_Pr(linkPr); '
    'if (typeof addedRun.Set_RStyle === "function") addedRun.Set_RStyle(undefined); '
    'if (typeof addedRun.Set_Color === "function") addedRun.Set_Color(undefined); '
    'if (typeof addedRun.SetUnderline === "function") addedRun.SetUnderline(undefined); '
    '} finally { doc.SetTrackRevisions(true); } } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'try { addedRun.SetReviewType(2); var range = typeof target.GetRange === "function" ? target.GetRange() : null; if (!range || range.Delete() !== true) return { ok: false, reason: "write-threw", error: "link-range-delete-failed" }; } '
    'catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'return { ok: true, value: { applied: ["link-removed-tracked"] } }; '
    '} '
)

IMPL = (
    '"docx.hyperlink.remove.tracked.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "text" && keys[i] !== "matchText") return { ok: false, reason: "unsupported-property" }; } '
    'var r = eoHyperlinkRemoveTracked(args); if (!r.ok) return r; return { ok: true, value: r.value }; '
    '}, '
)


# ---- U11.2c-A: docx.hyperlink.add.tracked.write/v1 -- the MEASURED reversible add technique (LIVE q-v121: add.tracked-replace-logic-compiled, REVERSIBLE in both variants) -------------------------------------------
ADD_REASONS = ("bad-args, document-unavailable, target-not-found, target-ambiguous, track-mode-off, internal-missing, selection-mismatch, "
               "add-hyperlink-null, write-threw")

ADD_ENTRY = (
    '{ id: "docx.hyperlink.add.tracked.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one hyperlink over the WHOLE text of one paragraph, resolved by { text, url, tooltip? }: text = the exact text of the hosting paragraph (GetText, trailing CRLF stripped), the link covers '
    'exactly that text from its first character. REQUIRES the document track mode to be ON (the caller sets it; refused track-mode-off otherwise). The measured technique (the editor own tracked-replace shape): '
    'the paragraph text is selected, the logic document Remove(1) deletes it as a TRACKED deletion, Controller.AddHyperlink inserts the new linked run with { Value: url, ToolTip: tooltip or url, Text: text, TextPr: '
    'the first run direct text properties }, then the link runs get the first run COMPILED text properties restored (filtered to the key set the track-OFF writer leaves, the Lang with its Val ONLY, and the hyperlink '
    'style) with the track flag OFF for the property write, the link is explicitly marked an insertion (SetReviewType(2)), and the properties are restored once more. Rejecting every change restores the original run, '
    'accepting leaves exactly the track-OFF link. Reaches ENGINE-INTERNAL members (the logic document, its Controller, the raw runs). Named limits, refused before the first write: the target must be a whole paragraph '
    '(a partial range is not this technique); the selected text must equal the target (selection-mismatch). reasons: ' + ADD_REASONS + ' (GH #479 U11.2c-A, word /10)" }, '
)

# the key set the track-OFF writer leaves on the link run (MEASURED, q-v101 model read) -- the SAME list the probe's OFF_LINK_KEYS carries
ADD_OFF_KEYS = ["Bold", "Italic", "Strikeout", "Underline", "FontSize", "Color", "VertAlign", "HighLight", "RStyle", "Spacing", "DStrikeout", "Caps", "SmallCaps", "Position", "RFonts", "BoldCS", "ItalicCS", "FontSizeCS", "Lang", "Ligatures"]

ADD_HELPER = (
    'function eoLinkAddOffPr(pr) { var c = pr.Copy(); var keys = Object.keys(c); var keep = ' + json.dumps(ADD_OFF_KEYS) + '; '
    'for (var i = 0; i < keys.length; i += 1) { if (typeof c[keys[i]] !== "function" && keep.indexOf(keys[i]) < 0) c[keys[i]] = undefined; } '
    'if (c.Lang && typeof c.Lang === "object") { var l = typeof c.Lang.Copy === "function" ? c.Lang.Copy() : Object.assign({}, c.Lang); l.EastAsia = undefined; l.Bidi = undefined; c.Lang = l; } '
    'return c; } '
    'function eoHyperlinkAddTracked(args) { '
    'if (!args || typeof args !== "object" || typeof args.text !== "string" || args.text === "" || typeof args.url !== "string" || args.url === "") return { ok: false, reason: "bad-args" }; '
    'if (args.tooltip !== undefined && typeof args.tooltip !== "string") return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetElementsCount !== "function" || typeof doc.GetElement !== "function" || typeof doc.IsTrackRevisions !== "function" || typeof doc.SetTrackRevisions !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var trackOn; try { trackOn = doc.IsTrackRevisions(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (trackOn !== true) return { ok: false, reason: "track-mode-off" }; '
    'var n; try { n = doc.GetElementsCount(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'var para = null, ambiguous = false; '
    'for (var i = 0; i < n; i += 1) { var el; try { el = doc.GetElement(i); } catch (e) { el = null; } '
    'if (el && typeof el.GetClassType === "function" && el.GetClassType() === "paragraph") { '
    'var t; try { t = String(el.GetText({ Numbering: false }) || "").replace(/\\r\\n$/, ""); } catch (e) { t = null; } '
    'if (t !== null && t === args.text) { if (para) ambiguous = true; else para = el; } } } '
    'if (ambiguous) return { ok: false, reason: "target-ambiguous" }; '
    'if (!para) return { ok: false, reason: "target-not-found" }; '
    'var range = null; try { range = typeof para.GetRange === "function" ? para.GetRange(0, args.text.length) : null; } catch (e) { range = null; } '
    'var D = doc.Document; '
    'if (!range || !D || typeof D.Remove !== "function" || !D.Controller || typeof D.Controller.AddHyperlink !== "function") return { ok: false, reason: "internal-missing" }; '
    'var firstRun = null; var cnt; try { cnt = para.GetElementsCount(); } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'for (var j = 0; j < cnt; j += 1) { var pe; try { pe = para.GetElement(j); } catch (e) { pe = null; } '
    'if (pe && typeof pe.GetClassType === "function" && /^run$/i.test(String(pe.GetClassType())) && pe.Run && String(typeof pe.GetText === "function" ? pe.GetText() : "") !== "") { firstRun = pe.Run; break; } } '
    'var textPr = null; try { textPr = firstRun && typeof firstRun.Get_TextPr === "function" ? firstRun.Get_TextPr() : null; } catch (e) { textPr = null; } '
    'if (!textPr) { try { textPr = para.Paragraph.Get_TextPr(para.Paragraph.Get_ParaContentPos(true, true)); } catch (e) { textPr = null; } } '
    'if (!textPr) return { ok: false, reason: "internal-missing" }; '
    'var restorePr = textPr; '
    'try { if (firstRun && typeof firstRun.Get_CompiledPr === "function") restorePr = eoLinkAddOffPr(firstRun.Get_CompiledPr(true)); } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'var selected = null; try { range.Select(false); selected = typeof D.GetSelectedText === "function" ? D.GetSelectedText() : null; } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'if (typeof selected !== "string" || selected !== args.text) return { ok: false, reason: "selection-mismatch" }; '
    'try { D.Remove(1, false, false, true); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'var link; try { link = D.Controller.AddHyperlink({ Value: args.url, ToolTip: args.tooltip || args.url, Text: args.text, Anchor: undefined, TextPr: textPr }); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'if (!link) return { ok: false, reason: "add-hyperlink-null" }; '
    'var styleId = null; try { styleId = typeof D.Get_Styles === "function" ? D.Get_Styles().GetDefaultHyperlink() : null; } catch (e) { styleId = null; } '
    'function applyRestore() { var runs = Array.isArray(link.Content) ? link.Content : (link.ParaHyperlink && Array.isArray(link.ParaHyperlink.Content) ? link.ParaHyperlink.Content : []); '
    'doc.SetTrackRevisions(false); try { for (var k = 0; k < runs.length; k += 1) { var r = runs[k]; if (r && typeof r.Set_Pr === "function") { r.Set_Pr(restorePr.Copy()); if (styleId && typeof r.Set_RStyle === "function") r.Set_RStyle(styleId); } } } finally { doc.SetTrackRevisions(true); } } '
    'try { applyRestore(); link.SetReviewType(2, true); applyRestore(); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'return { ok: true, value: { applied: ["link-added-tracked"] } }; '
    '} '
)

ADD_IMPL = (
    '"docx.hyperlink.add.tracked.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "text" && keys[i] !== "url" && keys[i] !== "tooltip") return { ok: false, reason: "unsupported-property" }; } '
    'var r = eoHyperlinkAddTracked(args); if (!r.ok) return r; return { ok: true, value: r.value }; '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /10 block
SUBS = [
    ('(GH #485 U3 Unit C follow-up, word /10)" }, ], };', '(GH #485 U3 Unit C follow-up, word /10)" }, ' + ENTRY + ADD_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + ADD_HELPER + 'var EO_BRIDGE_WRITES = { ' + IMPL + ADD_IMPL),
]
MARKERS = ['"docx.hyperlink.remove.tracked.write/v1": function', 'function eoHyperlinkRemoveTracked(', '"docx.hyperlink.add.tracked.write/v1": function', 'function eoHyperlinkAddTracked(']


def build_block():
    raw = V10_FILE.read_bytes()
    if sha(raw) != V10_FILE_SHA or len(raw) != V10_FILE_SIZE:
        sys.exit(f"REFUSE: /10 block file sha {sha(raw)} / size {len(raw)} != pinned ({V10_FILE_SHA} / {V10_FILE_SIZE}); NO OUTPUT")
    v10 = raw.decode("utf-8").rstrip()
    t = v10
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a U11.2c-B marker already present in the /10 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v10.encode("utf-8"), t.encode("utf-8")


def main():
    v10, v10b = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v10b)
    atomic_write_bytes(HERE / "old.txt", v10)
    atomic_write_bytes(HERE / "new.txt", v10b)
    print('{"v10_block_sha": "%s", "v10_block_size": %d, "v10b_block_sha": "%s", "v10b_block_size": %d}' % (sha(v10), len(v10), sha(v10b), len(v10b)))


if __name__ == "__main__":
    main()
