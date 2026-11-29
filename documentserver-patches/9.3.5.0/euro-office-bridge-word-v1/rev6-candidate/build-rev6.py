#!/usr/bin/env python3
"""
GH #378 U2b-2 (internal assignment, tracker comment #ref) -- OFFLINE build of the euro-office-bridge-word-v1
patchVersion /6 CANDIDATE on DS 9.3.5.

/6 = /5 + exactly ONE new capability:
  docx.hyperlink.remove.write/v1   (kind WRITE, mutation TARGETED)

Measured behind it (test/live/docx-gh378-remove-link-probe.live.cjs, LIVE run by a maintainer, tracker comment
#ref): the editor's OWN CDocument.prototype.RemoveHyperlink(oHyperProps) (source: sdkjs/word/sdk-all.js,
maintainer's 9.3.5 image) is the real "unlink" command. CORRECTED (a maintainer's the production host R2 LIVE finding, rev6b): the
original probe read `Api.GetDocument().doc.RemoveHyperlink` (undefined) and concluded the method was
unreachable -- the wrong key: `Object.keys(Api.GetDocument())` is `["Document"]`, and
`.Document.RemoveHyperlink` IS a function. The method is reachable, just not through a PUBLIC wrapper
(RemoveHyperlink is an internal CDocument method with no ApiDocument-level call) -- which is still why
this capability needs the Bridge: an internal call runs only inside it. Given a
raw ParaHyperlink (obtained via `paragraph.GetElement(i)` -> `ApiHyperlink` -> `.private_GetImpl()`, all
public), the engine removes the wrapper from its parent at its position and reinserts EVERY element the
hyperlink contained (a run, or -- the case the public API could not construct for the U2b-1 probe -- a
footnote-reference run or a full comment-anchor triple nested inside it) at the same position, clearing
exactly four character properties on each (RStyle = the 'Hyperlink' style, Underline, Color, Unifill);
every other run property (bold/italic/font/size/...) is left untouched. This candidate calls that SAME
engine method through a minimal shim object exposing only the one getter it reads
(`get_InternalHyperlink`) -- it does not reimplement the unwrap loop.

NOT covered by this capability (named, not guessed): a hyperlink represented as a field code
(CFieldInstructionHYPERLINK, source-confirmed as a SEPARATE branch of the same engine method) is not
reachable through `GetElement`'s 'hyperlink' classification (private_GetSupportedParaElement only wraps
`ParaHyperlink` instances) -- a field-code target falls through to `target-not-found`, not a distinct
reason; this is a KNOWN, NAMED gap for a later measurement, not a silent miss (the MCP-side intent must
not promise field-hyperlink support on the strength of this capability alone).

rev6d (GH #378, tracker comment #ref/#ref, a maintainer's the production host rev6b LIVE finding): RemoveHyperlink's own
unwrap was measured to silently EMPTY a footnote/endnote reference's BODY TEXT when that reference run
sits nested INSIDE the removed hyperlink (the reference run itself survives in the paragraph -- noteRefs
COUNT stays put -- but the note's own text is gone; docs/RUNBOOK-GH378-WORD-BRIDGE-REV6.md carries the
full repro). This capability now refuses, NAMED, BEFORE calling RemoveHyperlink, whenever the resolved
target hyperlink's own children carry a footnote-reference or endnote-reference run (`hasNoteReference`
below -- the SAME direct-style classification docx-driver.cjs's own read already uses for its
per-paragraph noteRefs count, here re-checked on the LIVE target immediately before the call, the same
"re-verified immediately before the call" discipline every other command in this family already uses):
`docx-link-contains-note-reference-unsupported`, mutation NONE. A comment-anchor triple nested inside
the hyperlink is UNAFFECTED by this guard and remains supported (measured PASS, R4).

rev6e (GH #378, a maintainer's the production host R3 rev6d LIVE finding): the rev6d style-based `hasNoteReference` check
above MISSED a genuine footnote/endnote reference run when the document has no resolvable style
name for it (the fixture carried `<w:rStyle w:val="FootnoteReference"/>` with no styles.xml, so
`GetStyle()` resolves to nothing and `GetName()` never runs) -- the live run gave
DISPATCHED_OUTCOME_UNKNOWN with L3 FAIL (INTEGRAL_PRESERVATION_NOT_PROVEN), not a clean refusal. The
engine's OWN classification (sdkjs/word/sdk-all.js, `ParaRun.prototype.IsFootEndnoteReferenceRun`:
`this.Content[0].Type === para_FootnoteReference` (57) `|| ... === para_EndnoteReference` (73)) does
not depend on a style name at all. `hasNoteReferenceInContent` below walks the resolved target's raw
`.Content` tree (obtained the same way RemoveHyperlink's own shim reads it, immediately before the
call) for a content item of either Type, recursively, depth-limited; an unreadable top-level
`.Content` (not an array) fails closed as `internal-missing`, never silently "not found". The
rev6d style check stays alongside, as a weaker first signal; this one is now the authoritative check.

Deterministic: the /6 block is derived from the /5 candidate block (../rev5-candidate/bridge-block.js,
sha pinned) by THREE exact substitutions, each asserted once.

Usage:
  build-rev6.py                          -> writes bridge-block.js, old.txt, new.txt next to this file
  build-rev6.py --sdk <served /5 word sdk-all.js> [--out <file>]
                                         -> also writes manifest.json (whole-block replace, /5 output sha -> /6 sha)
This script never writes a Document Server file.
"""
import hashlib, json, sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V5_FILE = HERE.parent / "rev5-candidate" / "bridge-block.js"
V5_FILE_SHA = "daf94343282b602c212d2e5f194a146b9ed64cc7c9c362ae7b5ecc73b51c4583"
V5_SDK_SHA = "dd9c4a9aacd74602d83956fe8e35beebf9c51433fda005798ac5991bb9448945"   # = rev5-candidate/manifest.json patched_sha256 (served /5)
V5_SDK_SIZE = 18577360

WRITE_REASONS = ("bad-args, document-unavailable, target-not-found, target-ambiguous, internal-missing, "
                  "remove-threw, write-not-observed, docx-link-field-code-unsupported, "
                  "docx-link-contains-note-reference-unsupported")

WRITE_ENTRY = (
    '{ id: "docx.hyperlink.remove.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one hyperlink, resolved like add_link: a unit by its exact text, plus an optional '
    'matchText (the hyperlink\'s own exact GetLinkedText(); omitted = the unit holds exactly one hyperlink '
    'spanning it): the wrapper is removed via the editor\'s own CDocument.RemoveHyperlink -- every element '
    'the hyperlink contained (a run, or a footnote-reference run, or a comment-anchor triple, if either was '
    'nested inside it) is reinserted into the parent at the same position with its Hyperlink character '
    'style, underline and colour override cleared (RStyle/Underline/Color/Unifill null); every OTHER run '
    'property is untouched. A field-code hyperlink (CFieldInstructionHYPERLINK, ParaRun.GetComplexField() -> '
    'GetInstruction() instanceof CFieldInstructionHYPERLINK) is NOT resolved by this capability -- best-effort '
    'DETECTED (any run in the unit carrying such a field) and reported as its OWN named reason '
    '(docx-link-field-code-unsupported), distinct from target-not-found, so a caller can tell \'the link '
    'exists, this form is unsupported\' from \'nothing is there\'; this detection does not correlate the '
    'field\'s own display text against matchText (a NAMED, bounded gap, not guessed precision) -- a '
    'field-code link this detection does not recognise still falls through to target-not-found. rev6d '
    '(GH #378): a RESOLVED target whose own children carry a footnote-reference or '
    'endnote-reference run is refused BEFORE the engine call (docx-link-contains-note-reference-unsupported, '
    'mutation NONE) -- the engine\'s own unwrap was measured to silently empty that note\'s body text while '
    'leaving its reference run and noteRefs count untouched; a comment-anchor triple nested inside the '
    'hyperlink is UNAFFECTED by this guard and remains supported. rev6e (GH #378): the rev6d check above is '
    'STYLE-based and misses a note-reference run whose style has no resolvable name (no styles.xml, a '
    'renamed/localized style) -- the target\'s raw Content tree is additionally walked for the engine\'s OWN '
    'content-element Type classification (ParaRun.prototype.IsFootEndnoteReferenceRun), the same refusal and '
    'mutation-NONE guarantee, now the authoritative check; an unreadable Content tree fails closed as '
    'internal-missing. a post-write '
    're-check confirms no matching hyperlink remains before reporting success; reasons: ' + WRITE_REASONS +
    ' (GH #378 U2b-2, word /6)" }, '
)

HELPER = (
    'function eoHyperlinkRemove(args) { '
    'if (!args || typeof args !== "object" || typeof args.text !== "string" || args.text === "") return { ok: false, reason: "bad-args" }; '
    'if (args.matchText !== undefined && (typeof args.matchText !== "string" || args.matchText === "")) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetElementsCount !== "function" || typeof doc.GetElement !== "function") return { ok: false, reason: "document-unavailable" }; '
    'function findHyperlinks(p) { var out = []; var cnt; try { cnt = p.GetElementsCount(); } catch (e) { return null; } '
    'for (var j = 0; j < cnt; j += 1) { var child; try { child = p.GetElement(j); } catch (e) { child = null; } '
    'if (child && typeof child.GetClassType === "function" && child.GetClassType() === "hyperlink") out.push(child); } return out; } '
    'function hasHyperlinkField(p) { var cnt; try { cnt = p.GetElementsCount(); } catch (e) { return false; } '
    'for (var j = 0; j < cnt; j += 1) { var child; try { child = p.GetElement(j); } catch (e) { child = null; } '
    'if (!child || typeof child.GetClassType !== "function" || child.GetClassType() !== "run") continue; '
    'var raw = child.Run; if (!raw || typeof raw.GetComplexField !== "function") continue; '
    'var cf; try { cf = raw.GetComplexField(); } catch (e) { cf = null; } if (!cf || typeof cf.GetInstruction !== "function") continue; '
    'var instr; try { instr = cf.GetInstruction(); } catch (e) { instr = null; } '
    'if (instr && typeof CFieldInstructionHYPERLINK === "function" && instr instanceof CFieldInstructionHYPERLINK) return true; } '
    'return false; } '
    # rev6d (GH #378): the SAME direct-style classification docx-driver.cjs's
    # own read already uses for its per-paragraph noteRefs count (GetElement -> GetClassType==='run'
    # -> GetTextPr -> GetStyle -> GetName === 'footnote reference'/'endnote reference'), here walking
    # the RESOLVED hyperlink's own children directly, immediately before the engine call.
    'function hasNoteReference(link) { var cnt; try { cnt = link.GetElementsCount(); } catch (e) { return false; } '
    'for (var j = 0; j < cnt; j += 1) { var child; try { child = link.GetElement(j); } catch (e) { child = null; } '
    'if (!child || typeof child.GetClassType !== "function" || child.GetClassType() !== "run" || typeof child.GetTextPr !== "function") continue; '
    'var dp; try { dp = child.GetTextPr(); } catch (e) { dp = null; } '
    'var st = dp && typeof dp.GetStyle === "function" ? dp.GetStyle() : null; '
    'var sn = st && typeof st.GetName === "function" ? String(st.GetName()) : ""; '
    'if (sn === "footnote reference" || sn === "endnote reference") return true; } '
    'return false; } '
    # rev6e (GH #378, a maintainer's the production host R3 rev6d LIVE finding): the above style-based check misses a
    # note-reference run when its style has no resolvable name (no styles.xml) -- the engine's own
    # classification does not depend on a style at all (ParaRun.prototype.IsFootEndnoteReferenceRun:
    # this.Content[0].Type === para_FootnoteReference(57) / para_EndnoteReference(73)). Walks the raw
    # hyperlink's own Content tree recursively (depth-limited, the same bound docx-driver.cjs's own
    # inlineTypesOf() uses); named via typeof-guard, the number only as a fallback if the global is
    # not exposed in this execution context. Returns true (note ref found), false (not found), or
    # null (the top-level Content itself is not an array -- unreadable, the caller fails closed).
    'function hasNoteReferenceInContent(raw) { '
    'var NOTE_FOOT = typeof para_FootnoteReference !== "undefined" ? para_FootnoteReference : 57; '
    'var NOTE_END = typeof para_EndnoteReference !== "undefined" ? para_EndnoteReference : 73; '
    'function walk(items, depth) { '
    'if (!Array.isArray(items)) return null; '
    'if (depth > 12) return false; '
    'for (var j = 0; j < items.length; j += 1) { var item = items[j]; if (!item) continue; '
    'if (item.Type === NOTE_FOOT || item.Type === NOTE_END) return true; '
    'if (Array.isArray(item.Content)) { var sub = walk(item.Content, depth + 1); if (sub === true) return true; } } '
    'return false; } '
    'return walk(raw && raw.Content, 0); '
    '} '
    'var n; try { n = doc.GetElementsCount(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'var para = null, ambiguous = false; '
    'for (var i = 0; i < n; i += 1) { var el; try { el = doc.GetElement(i); } catch (e) { el = null; } '
    'if (el && typeof el.GetClassType === "function" && el.GetClassType() === "paragraph") { '
    # rev6b (zero the production host R2 live finding): EXACT match, like resolveTextUnit's own paragraph lookup --
    # an indexOf substring match would pick the WRONG paragraph whenever args.text is a prefix/
    # substring of a longer one, never named as ambiguous.
    'var t; try { t = String(el.GetText({ Numbering: false }) || "").replace(/\\r\\n$/, ""); } catch (e) { t = null; } '
    'if (t !== null && t === args.text) { if (para) ambiguous = true; else para = el; } } } '
    'if (ambiguous) return { ok: false, reason: "target-ambiguous" }; '
    'if (!para) return { ok: false, reason: "target-not-found" }; '
    'var hits = findHyperlinks(para); if (hits === null) return { ok: false, reason: "internal-missing" }; '
    'if (hits.length === 0) return { ok: false, reason: hasHyperlinkField(para) ? "docx-link-field-code-unsupported" : "target-not-found" }; '
    'var target = null; '
    'if (args.matchText !== undefined) { '
    # rev6b (zero the production host R2 live finding): GetDisplayedText(), not GetLinkedText() -- matchText is the
    # hyperlink's OWN visible text (the adapter's linkTarget() already compares against the SAME
    # field the driver reads into hyperlinks[].text, docx-driver.cjs's GetDisplayedText() call);
    # GetLinkedText() is the URL, a different value entirely.
    'for (var k = 0; k < hits.length; k += 1) { var lt; try { lt = hits[k].GetDisplayedText(); } catch (e) { lt = null; } '
    'if (lt === args.matchText) { if (target) return { ok: false, reason: "target-ambiguous" }; target = hits[k]; } } '
    'if (!target) return { ok: false, reason: hasHyperlinkField(para) ? "docx-link-field-code-unsupported" : "target-not-found" }; '
    '} else { if (hits.length !== 1) return { ok: false, reason: "target-ambiguous" }; target = hits[0]; } '
    # rev6d: re-checked on the RESOLVED target, immediately before the engine call -- NO mutation
    # attempted if a footnote/endnote reference is nested inside it.
    'if (hasNoteReference(target)) return { ok: false, reason: "docx-link-contains-note-reference-unsupported" }; '
    'var raw; try { raw = typeof target.private_GetImpl === "function" ? target.private_GetImpl() : null; } catch (e) { raw = null; } '
    'if (!raw) return { ok: false, reason: "internal-missing" }; '
    # rev6e: re-checked on the SAME raw object, immediately before the engine call -- the
    # rev6d style check above can miss a note-reference run with no resolvable style name; this
    # walks the raw Content tree directly and is now the authoritative check. An unreadable Content
    # tree (not an array) fails closed as internal-missing, never silently proceeds.
    'var noteElem; try { noteElem = hasNoteReferenceInContent(raw); } catch (e) { noteElem = null; } '
    'if (noteElem === null) return { ok: false, reason: "internal-missing" }; '
    'if (noteElem === true) return { ok: false, reason: "docx-link-contains-note-reference-unsupported" }; '
    # rev6b (zero the production host R2 live finding): Api.GetDocument() exposes `Document`, not `doc` --
    # Object.keys(Api.GetDocument()) === ["Document"] on this runtime, and `.Document.RemoveHyperlink`
    # IS a function; `.doc` is undefined. The U2b-1 probe's "no-engine-method" conclusion rested on
    # this SAME wrong key -- the engine method is reachable, just not through the PUBLIC Api surface
    # (RemoveHyperlink is an internal CDocument method with no public wrapper), which is why this
    # capability still needs the Bridge: an internal call runs only inside it.
    'var logicDoc = doc.Document; if (!logicDoc || typeof logicDoc.RemoveHyperlink !== "function") return { ok: false, reason: "internal-missing" }; '
    'try { logicDoc.RemoveHyperlink({ get_InternalHyperlink: function () { return raw; } }); } '
    'catch (e) { return { ok: false, reason: "remove-threw", error: String(e).slice(0, 200) }; } '
    'var after = findHyperlinks(para); var stillThere = false; '
    'if (after) { for (var p2 = 0; p2 < after.length; p2 += 1) { var lt2; try { lt2 = after[p2].GetDisplayedText(); } catch (e) { lt2 = null; } '
    'if (args.matchText === undefined || lt2 === args.matchText) stillThere = true; } } '
    'if (stillThere) return { ok: false, reason: "write-not-observed" }; '
    'return { ok: true, value: { applied: ["link-removed"] } }; '
    '} '
)

WRITE_IMPL = (
    '"docx.hyperlink.remove.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "text" && keys[i] !== "matchText") return { ok: false, reason: "unsupported-property" }; } '
    'var r = eoHyperlinkRemove(args); if (!r.ok) return r; return { ok: true, value: r.value }; '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /5 block
SUBS = [
    ('patchVersion: "euro-office-bridge-word-v1/9.3.5.0/5"', 'patchVersion: "euro-office-bridge-word-v1/9.3.5.0/6"'),
    ('(GH #293 L7, word /5)" }, ], };', '(GH #293 L7, word /5)" }, ' + WRITE_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + 'var EO_BRIDGE_WRITES = { ' + WRITE_IMPL),
]
MARKERS = ['"docx.hyperlink.remove.write/v1": function', 'function eoHyperlinkRemove(']


def sha(b):
    return hashlib.sha256(b).hexdigest()


def build_block():
    raw = V5_FILE.read_bytes()
    if sha(raw) != V5_FILE_SHA: sys.exit(f"REFUSE: /5 block file sha {sha(raw)} != pinned; NO OUTPUT")
    v5 = raw.decode("utf-8").rstrip()
    if not v5.endswith(","): sys.exit("REFUSE: /5 block file does not end with the separator comma; NO OUTPUT")
    v5 = v5[:-1]
    t = v5
    if any(t.count(m) for m in MARKERS): sys.exit("REFUSE: a /6 marker already in the /5 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1: sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    for m in MARKERS:
        if t.count(m) != 1: sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v5.encode("utf-8"), t.encode("utf-8")


def main():
    v5, v6 = build_block()
    out = {"v5_block_sha": sha(v5), "v5_block_size": len(v5), "v6_block_sha": sha(v6), "v6_block_size": len(v6)}
    sdk = None
    if "--sdk" in sys.argv:
        sdk = Path(sys.argv[sys.argv.index("--sdk") + 1]).read_bytes()
        if sha(sdk) != V5_SDK_SHA or len(sdk) != V5_SDK_SIZE:
            sys.exit(f"REFUSE: sdk input sha {sha(sdk)} / {len(sdk)} is not the /5 output; NO OUTPUT")
        text = sdk.decode("utf-8")
        old, new = v5.decode("utf-8"), v6.decode("utf-8")
        if text.count(old) != 1: sys.exit("REFUSE: /5 block not exactly once in the sdk input; NO OUTPUT")
        if any(text.count(m) for m in MARKERS): sys.exit("REFUSE: a /6 marker already present in the input; NO OUTPUT")
        patched = text.replace(old, new, 1).encode("utf-8")
        out.update({"v5_sdk_sha": sha(sdk), "v5_sdk_size": len(sdk), "v6_sdk_sha": sha(patched), "v6_sdk_size": len(patched)})
        if "--out" in sys.argv: Path(sys.argv[sys.argv.index("--out") + 1]).write_bytes(patched)
    (HERE / "bridge-block.js").write_bytes(v6 + b",")   # the shipped file form: block + separator comma, no newline
    (HERE / "old.txt").write_bytes(v5)
    (HERE / "new.txt").write_bytes(v6)
    base = {"format": "sdk-all.js", "name": "euro-office-bridge-word-v1", "runtime": "9.3.5.0", "target": "sdk-all.js",
            "getters": MARKERS[:1],
            "operations": [{"id": "impl-bridge-entrypoint-word-v6-gh378-hyperlink-remove", "old": v5.decode("utf-8"), "new": v6.decode("utf-8")}]}
    if sdk is not None:
        man = dict(base, original_sha256=out["v5_sdk_sha"], patched_sha256=out["v6_sdk_sha"], original_size=out["v5_sdk_size"], patched_size=out["v6_sdk_size"],
                   _patched_sha256_NOTE="computed by build-rev6.py from the SERVED /5 word sdk-all.js (sha = rev5-candidate/manifest.json patched_sha256); CANDIDATE, NOT applied to any Document Server (DS_PATCH_APPLY=HOLD).")
        (HERE / "manifest.json").write_text(json.dumps(man, indent=1, ensure_ascii=False) + "\n", encoding="utf-8")
    print(json.dumps(out))


if __name__ == "__main__":
    main()
