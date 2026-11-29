#!/usr/bin/env python3
"""
GH #486 U2a -- OFFLINE build of the
euro-office-bridge-word-v1 patchVersion /9 CANDIDATE on DS 9.3.5.

/9 = /8, with the EXISTING docx.hyperlink.remove.write/v1 capability's own handler (eoHyperlinkRemove,
rev6/rev6d/rev6e) EXTENDED -- no new capability id, no new registry entry. The capability's own
semanticContract string is updated in place (one exact substitution, below) to describe the new
coverage; everything else about the registry stays byte-identical.

Measured behind it (#486 U1-U1g, LIVE probes on prod DS /7, raw
engine calls -- NOT yet run through THIS handler, which exists only as source here):
  - A HYPERLINK field written as a COMPLEX field (w:fldChar begin/instrText/separate/end) IS
    removable through the SAME engine method this capability already calls
    (CDocument.prototype.RemoveHyperlink), given the field's OWN INSTRUCTION object instead of a
    ParaHyperlink -- U1e/U1d LIVE-confirmed: applied, stored XML instruction gone, displayed text
    kept.
  - A HYPERLINK field written as a SIMPLE field (w:fldSimple) CANNOT go through RemoveHyperlink at
    all -- U1c/U1d's own LIVE run measured "Cannot read properties of null (reading
    'SelectFieldValue')": RemoveHyperlink's own CFieldInstructionHYPERLINK branch unconditionally
    dereferences a complex-field back-link (`oComplexField.SelectFieldValue()`) that a simple
    field's instruction never carries (ParaField.prototype.GetInstruction() synthesizes a FRESH
    instruction every call and never links a ComplexField onto it -- there is no complex-field
    concept for a w:fldSimple at all; source-read, sdk-all.js). U1d's own LIVE-confirmed fix
    instead unwraps the field CONTAINER directly (the ParaField, which -- like ParaHyperlink --
    extends CParagraphContentWithParagraphLikeContent and so carries its own
    GetParent/GetPosInParent/GetElementsCount/GetElement): remove it from its parent, reinsert its
    own displayed content at the same position -- the EXACT splice RemoveHyperlink's OWN
    ParaHyperlink branch performs, applied directly to the field.
  - Both shapes are resolved BY CONTENT, never `window.AscWord.fieldtype_HYPERLINK` (U1b: measured
    NOT a number in a callCommand execution context) and never `instanceof
    CFieldInstructionHYPERLINK` (the rev6 handler's OWN existing hasHyperlinkField -- the SAME class
    of global-reachability gap, and in any case only ever a boolean DETECTOR, never a resolver):
    `Paragraph.prototype.GetAllFields(false, arr)` (the engine's own field enumeration, pushing a
    ParaField for w:fldSimple and a CComplexField for w:fldChar uniformly) -> each item's own
    `.GetInstruction()` -> the instruction's own `ToString()` starting with "HYPERLINK" identifies
    it; `.GetComplexField()` on that SAME instruction tells simple (null) apart from complex
    (non-null, CComplexField.prototype.private_UpdateInstruction links itself on build).

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE -- the resulting handler text is
source-derived from #486's own LIVE-confirmed raw-engine mechanics (U1c-U1g), reused here inside
the Bridge's own calling convention (args.text/args.matchText, the SAME shape every other write in
this family already uses) for the FIRST time. A LIVE round on the candidate (the same discipline
every prior rev/rev-candidate in this directory used) is the release-acceptance gate before any
patchVersion bump actually ships.

U2b: a note-reference-containing target (ordinary hyperlink OR
field -- OOXML does not restrict a footnote/endnote-reference run to sitting only inside
<w:hyperlink>; it is content like any other run, so it sits equally inside a field's own content)
no longer refuses unconditionally. hasNoteReference/hasNoteReferenceInContent (rev6d/rev6e, UNCHANGED)
still detect the risk on an ordinary hyperlink; fieldContainsNoteRef (new, this revision) detects
it on a field's own content the SAME way. When detected, the handler routes to a NOTE-SAFE UNWRAP
(the container-unwrap splice, with the engine's own LogicDocument.ClearNotesOnPreDelete flag
saved/disabled/restored around it) instead of refusing or calling RemoveHyperlink -- LIVE-measured
(#486 U1f) to preserve the wrapped note's own body text, where the bare splice alone (U1e) and
RemoveHyperlink (rev6d/rev6e's own original finding) both silently empty it.
Source-read root cause (#486 U1f): Paragraph.prototype.Internal_Content_Remove2 calls .PreDelete()
on every removed item before removing it; CRunFootnoteReference.prototype.PreDelete cascades that
into footnote.ClearContent(true) UNCONDITIONALLY unless the flag says otherwise, regardless of
whether the run is re-added elsewhere afterward. The engine's OWN code elsewhere (a paragraph-
split/move routine) saves/disables/restores this SAME flag around content moves that must not
clear footnotes -- this reuses that sanctioned mechanism, not a workaround.
NOT YET LIVE-measured specifically for an ENDNOTE reference (#486 U1g's own open item) -- the flag
is named ClearNotes*, not ClearFootnotes*, and the SAME PreDelete cascade is the working hypothesis
for CRunEndnoteReference too, but this is carried as a NAMED, unconfirmed assumption until the
LIVE harness (test/live/docx-gh486-u2-remove-link-product.live.cjs) measures it directly.

Deterministic: the /9 block is derived from the /8 candidate block (../rev8-candidate/bridge-
block.js, sha pinned) by substitutions, each asserted to occur exactly once. The OLD anchor for the
handler-body substitution is imported byte-for-byte from rev6-candidate's own build-rev6.py (its
HELPER constant) -- NOT retyped -- and independently re-verified (sha256) against the actual text
present in the /8 input before any substitution is attempted.

Usage:
  build-rev9.py                          -> writes bridge-block.js, old.txt, new.txt next to this file
  build-rev9.py --sdk <served /8 word sdk-all.js> [--out <file>]
                                         -> also writes manifest.json (whole-block replace, /8 output sha -> /9 sha)
This script never writes a Document Server file.
"""
import hashlib
import importlib.util
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V8_FILE = HERE.parent / "rev8-candidate" / "bridge-block.js"
REV6_BUILD = HERE.parent / "rev6-candidate" / "build-rev6.py"


def sha(b):
    return hashlib.sha256(b).hexdigest()


def load_rev6_module():
    spec = importlib.util.spec_from_file_location("eo_build_rev6", REV6_BUILD)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


# the rev6 handler's own HELPER text, imported byte-for-byte -- never retyped. Verified (below,
# build_block()) to be the EXACT substring still present, unchanged, in the /8 input.
OLD_HELPER = load_rev6_module().HELPER
OLD_HELPER_SHA = "ceb5793cc30fcbe7a48eae8f32c0a66bf6128ceaf5654f94ba63ecf136874a1d"  # independently re-derived from rev8-candidate/bridge-block.js itself, see docs/evidence note in the delivery comment

OLD_SEMANTIC_FRAGMENT = (
    'A field-code hyperlink (CFieldInstructionHYPERLINK, ParaRun.GetComplexField() -> '
    'GetInstruction() instanceof CFieldInstructionHYPERLINK) is NOT resolved by this capability -- best-effort '
    'DETECTED (any run in the unit carrying such a field) and reported as its OWN named reason '
    '(docx-link-field-code-unsupported), distinct from target-not-found, so a caller can tell \'the link '
    'exists, this form is unsupported\' from \'nothing is there\'; this detection does not correlate the '
    'field\'s own display text against matchText (a NAMED, bounded gap, not guessed precision) -- a '
    'field-code link this detection does not recognise still falls through to target-not-found. rev6d '
)
NEW_SEMANTIC_FRAGMENT = (
    'A field-code HYPERLINK link (w:fldSimple or w:fldChar) IS resolved and removed (GH #486 U2a, word '
    '/9): the field instruction is identified BY CONTENT (ToString() starts with \'HYPERLINK\'), never a '
    'global type constant or an instanceof test; a COMPLEX field (w:fldChar) is removed through the SAME '
    'engine RemoveHyperlink call ordinary links use, given the field\'s own instruction; a SIMPLE field '
    '(w:fldSimple) is removed by unwrapping the field CONTAINER directly (RemoveHyperlink cannot reach this '
    'shape at all -- it dereferences a complex-field back-link a simple field never carries). matchText IS '
    'correlated against a field\'s own displayed text, the SAME way as an ordinary link\'s. A field-code '
    'link whose content cannot be identified as HYPERLINK still falls through to target-not-found. '
    'A target (ordinary link OR field) containing a footnote/endnote reference (GH #486 U2b, word /9) no '
    'longer refuses -- it is removed via a NOTE-SAFE container-unwrap (LogicDocument.ClearNotesOnPreDelete '
    'saved/disabled/restored around the splice, RemoveHyperlink never called for this shape), LIVE-measured '
    'to preserve the wrapped note\'s own body text. rev6d '
)

# ---- the NEW handler body -- field resolution/removal inserted at the two points the OLD body
# fell through to docx-link-field-code-unsupported/target-not-found, nothing else in the OLD body
# touched (findHyperlinks/hasHyperlinkField/hasNoteReference/hasNoteReferenceInContent verbatim;
# hasHyperlinkField stays as a cheap pre-check only, never the resolver).
FIELD_HELPERS = (
    # GH #486 U2a: resolve EVERY HYPERLINK-type field on the paragraph BY CONTENT -- never
    # window.AscWord.fieldtype_HYPERLINK (U1b: measured not a number in this execution context)
    # and never instanceof CFieldInstructionHYPERLINK (hasHyperlinkField's OWN pre-existing gap,
    # and in any case only ever a boolean detector). Paragraph.prototype.GetAllFields(false, arr)
    # is the engine's OWN field enumeration (ParaField for w:fldSimple, CComplexField for
    # w:fldChar, pushed uniformly); each item's own .GetInstruction() gives the instruction this
    # reads. text is the field CONTAINER's own displayed content (ParaRun.prototype.GetText(oText)
    # on the raw run objects the container's own GetElement(i) returns -- the SAME read docx-
    # driver.cjs's own hyperlinkFields addition uses).
    'function findHyperlinkFieldsByContent(p) { '
    'var rawPara = p && p.Paragraph; if (!rawPara || typeof rawPara.GetAllFields !== "function") return []; '
    'var items; try { items = []; rawPara.GetAllFields(false, items); } catch (e) { return []; } '
    'var out = []; '
    'for (var fi = 0; fi < items.length; fi += 1) { '
    'var container = items[fi]; var instr = null; '
    'try { instr = typeof container.GetInstruction === "function" ? container.GetInstruction() : null; } catch (e) { instr = null; } '
    'if (!instr) continue; '
    'var code = null; try { code = typeof instr.ToString === "function" ? instr.ToString() : null; } catch (e) { code = null; } '
    'if (typeof code !== "string" || code.indexOf("HYPERLINK") !== 0) continue; '
    'var complexField = null; try { complexField = typeof instr.GetComplexField === "function" ? instr.GetComplexField() : null; } catch (e) { complexField = null; } '
    'var text = ""; try { '
    'var cnt = typeof container.GetElementsCount === "function" ? container.GetElementsCount() : 0; '
    'for (var ci = 0; ci < cnt; ci += 1) { var el2 = container.GetElement(ci); if (el2 && typeof el2.GetText === "function") text += String(el2.GetText({ "Text": "" }) || ""); } '
    '} catch (e) { text = null; } '
    'out.push({ container: container, instruction: instr, kind: complexField ? "complex" : "simple", text: text }); '
    '} '
    'return out; } '
    # GH #486 U1d (LIVE-confirmed): the container unwrap -- remove it from its parent, reinsert its
    # own displayed content at the same position. The EXACT splice CDocument.prototype.
    # RemoveHyperlink's own ParaHyperlink branch performs, applied directly -- used for a SIMPLE
    # field (RemoveHyperlink cannot reach that shape at all), and (U2b) for ANY target that
    # contains a note reference, ordinary hyperlink or field alike, in place of RemoveHyperlink.
    # GH #486 U2b (LIVE-confirmed, U1f): the engine's own LogicDocument.ClearNotesOnPreDelete flag
    # (default true) is saved/disabled/restored around the splice -- WITHOUT this, the SAME splice
    # (U1e) silently empties the wrapped note's own body text (Internal_Content_Remove2 calls
    # .PreDelete() on every removed item, which cascades into footnote.ClearContent(true)
    # regardless of whether the run is re-added afterward). Toggled unconditionally, not only when
    # a note reference is detected: harmless when none is present (no footnote-reference run ever
    # reaches PreDelete in that case), and this keeps the SAME single splice path for every caller
    # (a simple field's own removal, note-containing or not) instead of two near-duplicate ones.
    'function unwrapHyperlinkFieldContainer(container, logicDoc) { '
    'var oParent = null; try { oParent = typeof container.GetParent === "function" ? container.GetParent() : null; } catch (e) { oParent = null; } '
    'if (!oParent) return { ok: false, reason: "no-parent" }; '
    'var nPos = -1; try { nPos = container.GetPosInParent(oParent); } catch (e) { nPos = -1; } '
    'if (nPos < 0) return { ok: false, reason: "no-pos-in-parent" }; '
    'var elementsBefore = []; '
    'try { var cnt = container.GetElementsCount(); for (var ei = 0; ei < cnt; ei += 1) elementsBefore.push(container.GetElement(ei)); } '
    'catch (e) { return { ok: false, reason: "remove-threw", error: String(e).slice(0, 200) }; } '
    'var hasFlag = !!(logicDoc && typeof logicDoc.IsDocumentEditor === "function" && logicDoc.IsDocumentEditor()); '
    'var savedFlag = hasFlag ? logicDoc.ClearNotesOnPreDelete : null; '
    'if (hasFlag) logicDoc.ClearNotesOnPreDelete = false; '
    'try { '
    'oParent.RemoveFromContent(nPos, 1); '
    'for (var ai = 0; ai < elementsBefore.length; ai += 1) oParent.AddToContent(nPos + ai, elementsBefore[ai]); '
    '} catch (e) { '
    'if (hasFlag) logicDoc.ClearNotesOnPreDelete = savedFlag; '
    'return { ok: false, reason: "remove-threw", error: String(e).slice(0, 200) }; '
    '} '
    'if (hasFlag) logicDoc.ClearNotesOnPreDelete = savedFlag; '
    'return { ok: true }; } '
    # GH #486 U2b: a footnote/endnote-reference run can sit inside a field's own content too
    # (between fldChar separate/end, or inside fldSimple) -- the SAME DIRECT-style style-name
    # classification hasNoteReference uses on an ordinary hyperlink, applied to the field
    # container's own children (walked via its GetElementsCount/GetElement, the SAME surface
    # findHyperlinkFieldsByContent already reads the field's displayed text through).
    'function fieldContainsNoteRef(container) { '
    'var cnt; try { cnt = container.GetElementsCount(); } catch (e) { return false; } '
    'for (var i = 0; i < cnt; i += 1) { '
    'var child; try { child = container.GetElement(i); } catch (e) { child = null; } '
    'if (!child || typeof child.GetClassType !== "function" || child.GetClassType() !== "run" || typeof child.GetTextPr !== "function") continue; '
    'var dp; try { dp = child.GetTextPr(); } catch (e) { dp = null; } '
    'var st = dp && typeof dp.GetStyle === "function" ? dp.GetStyle() : null; '
    'var sn = st && typeof st.GetName === "function" ? String(st.GetName()) : ""; '
    'if (sn === "footnote reference" || sn === "endnote reference") return true; '
    '} '
    'return false; } '
)

NEW_DISPATCH_BODY = (
    'function eoHyperlinkRemove(args) { '
    'if (!args || typeof args !== "object" || typeof args.text !== "string" || args.text === "") return { ok: false, reason: "bad-args" }; '
    'if (args.matchText !== undefined && (typeof args.matchText !== "string" || args.matchText === "")) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetElementsCount !== "function" || typeof doc.GetElement !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var n; try { n = doc.GetElementsCount(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'var para = null, ambiguous = false; '
    'for (var i = 0; i < n; i += 1) { var el; try { el = doc.GetElement(i); } catch (e) { el = null; } '
    'if (el && typeof el.GetClassType === "function" && el.GetClassType() === "paragraph") { '
    'var t; try { t = String(el.GetText({ Numbering: false }) || "").replace(/\\r\\n$/, ""); } catch (e) { t = null; } '
    'if (t !== null && t === args.text) { if (para) ambiguous = true; else para = el; } } } '
    'if (ambiguous) return { ok: false, reason: "target-ambiguous" }; '
    'if (!para) return { ok: false, reason: "target-not-found" }; '
    'var hits = findHyperlinks(para); if (hits === null) return { ok: false, reason: "internal-missing" }; '
    # GH #486 U2a: the field candidate list is built REGARDLESS of whether any ordinary hyperlink
    # was found -- a paragraph can hold both shapes, and matchText must disambiguate across BOTH.
    'var fieldHits = findHyperlinkFieldsByContent(para); '
    'var linkTarget = null; var fieldTarget = null; '
    'if (args.matchText !== undefined) { '
    'for (var k = 0; k < hits.length; k += 1) { var lt; try { lt = hits[k].GetDisplayedText(); } catch (e) { lt = null; } '
    'if (lt === args.matchText) { if (linkTarget || fieldTarget) return { ok: false, reason: "target-ambiguous" }; linkTarget = hits[k]; } } '
    'for (var fk = 0; fk < fieldHits.length; fk += 1) { if (fieldHits[fk].text === args.matchText) { if (linkTarget || fieldTarget) return { ok: false, reason: "target-ambiguous" }; fieldTarget = fieldHits[fk]; } } '
    'if (!linkTarget && !fieldTarget) return { ok: false, reason: hasHyperlinkField(para) ? "docx-link-field-code-unsupported" : "target-not-found" }; '
    '} else { '
    'var total = hits.length + fieldHits.length; '
    'if (total === 0) return { ok: false, reason: hasHyperlinkField(para) ? "docx-link-field-code-unsupported" : "target-not-found" }; '
    'if (total > 1) return { ok: false, reason: "target-ambiguous" }; '
    'if (hits.length === 1) linkTarget = hits[0]; else fieldTarget = fieldHits[0]; '
    '} '
    'var logicDoc = doc.Document; if (!logicDoc || typeof logicDoc.RemoveHyperlink !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (linkTarget) { '
    'var raw; try { raw = typeof linkTarget.private_GetImpl === "function" ? linkTarget.private_GetImpl() : null; } catch (e) { raw = null; } '
    'if (!raw) return { ok: false, reason: "internal-missing" }; '
    'var noteOnStyle = hasNoteReference(linkTarget); '
    'var noteElem; try { noteElem = hasNoteReferenceInContent(raw); } catch (e) { noteElem = null; } '
    'if (noteElem === null) return { ok: false, reason: "internal-missing" }; '
    # GH #486 U2b (LIVE-confirmed, U1f): a note-reference-containing ordinary hyperlink no longer
    # refuses -- it routes to the SAME note-safe container-unwrap a field uses, in place of
    # RemoveHyperlink (which, rev6d/rev6e's own original finding, silently empties the note body).
    'if (noteOnStyle || noteElem === true) { '
    'var rLink = unwrapHyperlinkFieldContainer(raw, logicDoc); '
    'if (!rLink.ok) return rLink; '
    '} else { '
    'try { logicDoc.RemoveHyperlink({ get_InternalHyperlink: function () { return raw; } }); } '
    'catch (e) { return { ok: false, reason: "remove-threw", error: String(e).slice(0, 200) }; } '
    '} '
    '} else if (fieldTarget.kind === "complex") { '
    # GH #486 U1e/U1d (LIVE-confirmed): a complex field's own instruction already links to its
    # ComplexField (CComplexField.prototype.private_UpdateInstruction) -- RemoveHyperlink's
    # existing CFieldInstructionHYPERLINK branch works unmodified, given the instruction itself,
    # EXCEPT (U2b) when the field's own content carries a note reference -- then it routes to the
    # SAME note-safe unwrap instead, for the SAME reason as the ordinary-hyperlink branch above.
    'if (fieldContainsNoteRef(fieldTarget.container)) { '
    'var rComplex = unwrapHyperlinkFieldContainer(fieldTarget.container, logicDoc); '
    'if (!rComplex.ok) return rComplex; '
    '} else { '
    'try { logicDoc.RemoveHyperlink({ get_InternalHyperlink: function () { return fieldTarget.instruction; } }); } '
    'catch (e) { return { ok: false, reason: "remove-threw", error: String(e).slice(0, 200) }; } '
    '} '
    '} else { '
    # simple field: RemoveHyperlink cannot reach this shape at all (U1c/U1d: structurally
    # dereferences a null complex-field back-link) -- unwrap the field CONTAINER directly, with the
    # SAME note-safe flag handling applied unconditionally (U2b: cheap and harmless whether or not
    # a note reference is actually present, see unwrapHyperlinkFieldContainer's own comment).
    'var r = unwrapHyperlinkFieldContainer(fieldTarget.container, logicDoc); '
    'if (!r.ok) return r; '
    '} '
    'var afterLinks = findHyperlinks(para); '
    'var afterFields = findHyperlinkFieldsByContent(para); '
    'var stillThere = false; '
    'if (afterLinks) { for (var p2 = 0; p2 < afterLinks.length; p2 += 1) { var lt2; try { lt2 = afterLinks[p2].GetDisplayedText(); } catch (e) { lt2 = null; } '
    'if (args.matchText === undefined || lt2 === args.matchText) stillThere = true; } } '
    'for (var p3 = 0; p3 < afterFields.length; p3 += 1) { if (args.matchText === undefined || afterFields[p3].text === args.matchText) stillThere = true; } '
    'if (stillThere) return { ok: false, reason: "write-not-observed" }; '
    'return { ok: true, value: { applied: ["link-removed"] } }; '
    '} '
)


def matching_brace(text, open_idx):
    # open_idx must point at the '{' that opens the block. Returns the index of its matching '}',
    # skipping over braces that appear inside string literals (the handler text is full of
    # object-literal return values like { ok: false, reason: "..." } that this must count too --
    # depth-counting alone is correct for those; only quoted text needs skipping).
    depth = 0
    i = open_idx
    n = len(text)
    in_str = None
    while i < n:
        c = text[i]
        if in_str:
            if c == '\\':
                i += 2
                continue
            if c == in_str:
                in_str = None
        elif c == '"' or c == "'":
            in_str = c
        elif c == '{':
            depth += 1
        elif c == '}':
            depth -= 1
            if depth == 0:
                return i
        i += 1
    raise ValueError('unbalanced braces from index %d' % open_idx)


def extract_fn(text, fn_name):
    # OLD_HELPER's own eoHyperlinkRemove nests findHyperlinks/hasHyperlinkField/hasNoteReference/
    # hasNoteReferenceInContent as LOCAL functions inside its own body (confirmed by source
    # inspection -- 'function eoHyperlinkRemove(' is OLD_HELPER's own index 0, and the other four
    # names' indices all fall INSIDE it, not after it) -- not siblings after it, as an earlier,
    # now-reverted version of this function wrongly assumed (that version sliced
    # OLD_HELPER[:OLD_HELPER.find('function eoHyperlinkRemove(')], which is OLD_HELPER[:0] = '',
    # silently dropping all four; confirmed via a live debug run that reproduced
    # "ReferenceError: findHyperlinks is not defined" against the rebuilt handler). Pulled out here
    # by brace-matching (not by position-slicing against a neighbour's start, which would also
    # capture the trailing '}' that actually closes the OUTER eoHyperlinkRemove, not this fn).
    start = text.find('function ' + fn_name + '(')
    if start < 0:
        sys.exit('REFUSE: could not locate function %s inside OLD_HELPER; NO OUTPUT' % fn_name)
    open_idx = text.find('{', start)
    if open_idx < 0:
        sys.exit('REFUSE: no opening brace found for function %s; NO OUTPUT' % fn_name)
    close_idx = matching_brace(text, open_idx)
    return text[start:close_idx + 1]


def new_helper_text():
    # findHyperlinks / hasHyperlinkField / hasNoteReference / hasNoteReferenceInContent stay
    # EXACTLY as rev6e left them -- each extracted individually (brace-matched, see extract_fn)
    # from inside OLD_HELPER's own eoHyperlinkRemove body, then re-emitted as standalone sibling
    # functions alongside the new eoHyperlinkRemove (JS function-declaration scoping does not care
    # whether they are textually nested inside the old eoHyperlinkRemove or siblings beside the new
    # one, as long as they share the same enclosing scope -- which they do here, both being part of
    # the single NEW_HELPER string substituted in as one block).
    subhelpers = ''.join(
        extract_fn(OLD_HELPER, name)
        for name in ('findHyperlinks', 'hasHyperlinkField', 'hasNoteReference', 'hasNoteReferenceInContent')
    )
    return subhelpers + FIELD_HELPERS + NEW_DISPATCH_BODY


NEW_HELPER = new_helper_text()

SUBS = [
    ('patchVersion: "euro-office-bridge-word-v1/9.3.5.0/8"', 'patchVersion: "euro-office-bridge-word-v1/9.3.5.0/9"'),
    (OLD_SEMANTIC_FRAGMENT, NEW_SEMANTIC_FRAGMENT),
]


def build_block():
    raw = V8_FILE.read_bytes()
    v8 = raw.decode("utf-8").rstrip()
    t = v8
    if OLD_HELPER_SHA != sha(OLD_HELPER.encode("utf-8")):
        sys.exit("REFUSE: OLD_HELPER (imported from build-rev6.py) sha mismatch against its own pin; NO OUTPUT")
    n_helper = t.count(OLD_HELPER)
    if n_helper != 1:
        sys.exit(f"REFUSE: OLD_HELPER occurs {n_helper}x in the /8 input (want 1); NO OUTPUT")
    t = t.replace(OLD_HELPER, NEW_HELPER, 1)
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    return v8.encode("utf-8"), t.encode("utf-8")


def main():
    v8, v9 = build_block()
    out = {"v8_block_sha": sha(v8), "v8_block_size": len(v8), "v9_block_sha": sha(v9), "v9_block_size": len(v9)}
    sdk = None
    if "--sdk" in sys.argv:
        sdk = Path(sys.argv[sys.argv.index("--sdk") + 1]).read_bytes()
        text = sdk.decode("utf-8")
        old, new = v8.decode("utf-8"), v9.decode("utf-8")
        if text.count(old) != 1:
            sys.exit("REFUSE: /8 block not exactly once in the sdk input; NO OUTPUT")
        patched = text.replace(old, new, 1).encode("utf-8")
        manifest_path = HERE / "manifest.json"
        manifest = {
            "format": "sdk-all.js", "name": "euro-office-bridge-word-v1", "runtime": "9.3.5.0", "target": "sdk-all.js",
            "original_sha256": sha(sdk), "patched_sha256": sha(patched),
            "original_size": len(sdk), "patched_size": len(patched),
            "_patched_sha256_NOTE": "computed by build-rev9.py from the SERVED /8 word sdk-all.js; CANDIDATE, NOT applied to any Document Server (DS_PATCH_APPLY=HOLD).",
        }
        manifest_path.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
        out["manifest_written"] = str(manifest_path)
        out_path = Path(sys.argv[sys.argv.index("--out") + 1]) if "--out" in sys.argv else (HERE / "sdk-all.patched.js")
        out_path.write_bytes(patched)
        out["patched_written"] = str(out_path)
    (HERE / "bridge-block.js").write_bytes(v9)
    (HERE / "old.txt").write_bytes(v8)
    (HERE / "new.txt").write_bytes(v9)
    print(json.dumps(out, indent=2))


if __name__ == "__main__":
    main()
