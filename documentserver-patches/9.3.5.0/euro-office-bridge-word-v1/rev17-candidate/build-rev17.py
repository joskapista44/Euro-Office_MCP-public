#!/usr/bin/env python3
"""
Bridge /17, capability docx.shape.textbox.autofit.write/v1 (parent GH #441 U-AF1/U-AF2; owner
decision, direct-internal-guard, 2026-10-08 point 7: direct internal engine calls FORBIDDEN in
product code): OFFLINE build of the euro-office-bridge-word-v1 patchVersion /17 CANDIDATE, adding
ONE new capability to the /16 block:

  docx.shape.textbox.autofit.write/v1   (kind WRITE, mutation TARGETED)

The /16 block (rev16-candidate's own output, the GH #453 C axisScale+barGap unit) is the
INPUT here, sha+size pinned; this script only ADDS the one capability to it by exact substitutions
(anchors asserted to occur exactly once each) and never touches the rev16-candidate files.
Deterministic: same input -> same output sha.

What the capability is (the MEASURED technique -- LIVE probe rounds, prod DS, GH #441 AF1 v1-v4;
GH #441 U-AF2's own product rollout):

  One TEXT-BOX-SHAPED shape's autofit mode -- the product's own three names (`none`, `shrinkText`,
  `resizeShape`) mapped to the OOXML wps:bodyPr autofit child (`noAutofit`, `normAutofit`,
  `spAutoFit`), written via the shape's OWN raw object:

    rawShape.setTextFitType(<AscFormat.text_fit_*>);

  addressed by the SAME {afterParagraph, ordinal} anchor+ordinal walk the product set_textbox_layout
  family already uses for every other field on this intent, reproduced here independently so the
  Bridge capability re-resolves its own target live, never trusting an already-resolved shape
  reference across the Bridge boundary.

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE (designated uid, no DS access). The
LIVE round (a disposable, dispatcher-run measurement window) is the acceptance gate before any
patchVersion bump ships, the SAME gate every prior word-Bridge revision in this directory went
through first -- that round belongs to the dispatcher.

Usage:
  build-rev17.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V16_FILE = HERE.parent / "rev16-candidate" / "bridge-block.js"
V16_FILE_SHA = "8cf5789f8b3a65c67c93108652d147b23eeabbbdd1d2d0fbaf5633d299c88d74"
V16_FILE_SIZE = 166892


def atomic_write_bytes(path, data):
    """A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem -- the SAME
    fix every prior build-revN.py in this tree already carries, reused verbatim."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


AUTOFIT_REASONS = "bad-args, document-unavailable, drawing-not-found-live, not-a-textbox, internal-missing, write-threw, readback-mismatch"

AUTOFIT_ENTRY = (
    '{ id: "docx.shape.textbox.autofit.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one text-box-shaped shape, addressed {afterParagraph: the exact text of a unique host paragraph, ordinal: 1-based count of the Nth immediately-following EMPTY paragraph that itself hosts exactly one shape drawing -- the SAME walk the product set_textbox_layout family already uses for every other field on this intent}, args.autofit one of none/shrinkText/resizeShape -- writes the shape own raw rawShape.setTextFitType(<AscFormat.text_fit_*>), the enum value resolved BY NAME at call time from the global AscFormat namespace (text_fit_No/text_fit_NormAuto/text_fit_Auto for none/shrinkText/resizeShape respectively -- LIVE-measured, AF1 v4 probe Q_B_ROUNDS: text_fit_Auto stores spAutoFit = resizeShape, text_fit_NormAuto stores normAutofit = shrinkText), NEVER a hardcoded number -- a missing or non-number named property refuses NAMED (internal-missing), never a guessed value or a string fallback (GH #441 AF1 v1-v2 LIVE: a literal string argument was silently dropped by the engine; AF1 v4 LIVE: the scanned number persists). '
    'The raw shape object is reached private_GetImpl() first, else the GH #441 AF1 probe own LIVE-measured fallback property list [Drawing, Chart, Run, Line, Paragraph] (AF1 LIVE: this shape own raw object was specifically reached via the Drawing property fallback -- reachRaw own Drawing-property-fallback source tag -- not the narrower arrowhead-measured list). '
    'Readback is the shape own getTextFitType() (AF1 LIVE: this getter exists and the written value round-trips in-session); a mismatch refuses NAMED (readback-mismatch) before any save -- the SAVED package own wps:bodyPr autofit child (the product post-save stored verify) remains the actual judge of what the saved file carries, the SAME deferred-field division of labour every other capability in this chain already uses. '
    'Reasons: ' + AUTOFIT_REASONS + '. '
    'THIS CAPABILITY HAS NOT BEEN LIVE-RUN ON A REAL DS ENGINE (GH #441 AF1 v1-v4 probed the TECHNIQUE on a test-only script, never through this Bridge entry; the acceptance LIVE round for THIS capability is the fesulo own, after the next live acceptance window)." }, '
)

HELPER = (
    # FIXED (the production host LIVE, a /17 LIVE round's own finding -- the table below was SWAPPED on
    # shrinkText/resizeShape until this fix; the correct pairing is LIVE-measured, AF1 v4 probe
    # Q_B_ROUNDS: text_fit_Auto stores spAutoFit (= resizeShape), text_fit_NormAuto stores
    # normAutofit (= shrinkText), text_fit_No stores noAutofit (= none, unchanged).
    'var EO_TEXTBOX_AUTOFIT_ENUM_KEY = { none: "text_fit_No", shrinkText: "text_fit_NormAuto", resizeShape: "text_fit_Auto" }; '
    # the SAME raw-JS anchor+ordinal walk rev12-candidate/build-rev12.py's own
    # eoLineEndsFindDrawingParaIndex already carries, unmodified in its own algorithm (1-based
    # ordinal, unique anchor-text requirement, a chain of consecutive empty-text paragraphs each
    # hosting exactly one shape-classed drawing object) -- renamed for this capability so a future
    # diff between the two stays legible, never shared as one function across two capabilities.
    'function eoTextboxAutofitFindDrawingParaIndex(doc, anchorText, ordinal) { '
    'var n = doc.GetElementsCount(); '
    'var anchorIndex = -1; '
    'for (var i = 0; i < n; i += 1) { '
    'var e = doc.GetElement(i); '
    'if (e && typeof e.GetClassType === "function" && e.GetClassType() === "paragraph" && String(e.GetText({ Numbering: false }) || "").replace(/[\\r\\n]+$/, "") === anchorText) { '
    'if (anchorIndex >= 0) return -1; '
    'anchorIndex = i; '
    '} '
    '} '
    'if (anchorIndex < 0) return -1; '
    'var idx = -1; '
    'for (var slot = 1; slot <= ordinal; slot += 1) { '
    'var ei = anchorIndex + slot; '
    'var el = doc.GetElement(ei); '
    'if (!el || typeof el.GetClassType !== "function" || el.GetClassType() !== "paragraph") return -1; '
    'var text = String(el.GetText({ Numbering: false }) || "").replace(/[\\r\\n]+$/, ""); '
    'if (text !== "") return -1; '
    'var objs = []; '
    'try { objs = typeof el.GetAllDrawingObjects === "function" ? (el.GetAllDrawingObjects() || []) : []; } catch (e2) { objs = []; } '
    'var own = objs.filter(function (d) { try { return d.GetClassType() === "shape"; } catch (e3) { return false; } }); '
    'if (own.length !== 1) return -1; '
    'idx = ei; '
    '} '
    'return idx; '
    '} '
    # the SAME private_GetImpl-first, then a measured fallback-property sweep every prior
    # word-Bridge write in this file already uses -- here the GH #441 AF1 probe own measured list.
    'function eoTextboxAutofitRawShapeOf(apiShape) { '
    'if (!apiShape) return null; '
    'if (typeof apiShape.private_GetImpl === "function") { try { var r = apiShape.private_GetImpl(); if (r) return r; } catch (e) { /* fall through */ } } '
    'var fallbackProps = ["Drawing", "Chart", "Run", "Line", "Paragraph"]; '
    'for (var fi = 0; fi < fallbackProps.length; fi += 1) { if (apiShape[fallbackProps[fi]]) return apiShape[fallbackProps[fi]]; } '
    'return null; '
    '} '
    'function eoShapeTextboxAutofitWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.afterParagraph === "string" && args.afterParagraph !== "")) return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.ordinal === "number" && Number.isInteger(args.ordinal) && args.ordinal >= 1)) return { ok: false, reason: "bad-args" }; '
    'var enumKey = EO_TEXTBOX_AUTOFIT_ENUM_KEY[args.autofit]; '
    'if (typeof enumKey !== "string") return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetElementsCount !== "function" || typeof doc.GetElement !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var paraIndex = eoTextboxAutofitFindDrawingParaIndex(doc, args.afterParagraph, args.ordinal); '
    'if (paraIndex < 0) return { ok: false, reason: "drawing-not-found-live" }; '
    'var para = doc.GetElement(paraIndex); '
    'var objs = typeof para.GetAllDrawingObjects === "function" ? (para.GetAllDrawingObjects() || []) : []; '
    'var apiShape = null; '
    'for (var oi = 0; oi < objs.length; oi += 1) { try { if (objs[oi].GetClassType() === "shape") { apiShape = objs[oi]; break; } } catch (e2) { /* skip */ } } '
    'if (!apiShape) return { ok: false, reason: "drawing-not-found-live" }; '
    'var raw = eoTextboxAutofitRawShapeOf(apiShape); '
    'if (!raw) return { ok: false, reason: "internal-missing" }; '
    'if (typeof raw.setTextFitType !== "function" || typeof raw.getTextFitType !== "function") return { ok: false, reason: "not-a-textbox" }; '
    # the enum value is resolved BY NAME from the global AscFormat namespace at call time -- never
    # a literal number baked into this script (GH #441 AF1 v1-v4's own, explicit requirement).
    'var ns = (typeof AscFormat !== "undefined") ? AscFormat : null; '
    'var enumVal = ns ? ns[enumKey] : undefined; '
    'if (typeof enumVal !== "number") return { ok: false, reason: "internal-missing" }; '
    'try { raw.setTextFitType(enumVal); } catch (e3) { return { ok: false, reason: "write-threw", error: String(e3).slice(0, 200) }; } '
    'var after; try { after = raw.getTextFitType(); } catch (e4) { after = undefined; } '
    'if (after !== enumVal) return { ok: false, reason: "readback-mismatch", observed: { textFitType: after } }; '
    'return { ok: true, value: { applied: ["textbox-autofit-set"], autofit: args.autofit } }; '
    '} '
)

IMPL = (
    '"docx.shape.textbox.autofit.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "afterParagraph" && keys[i] !== "ordinal" && keys[i] !== "autofit") return { ok: false, reason: "unsupported-property" }; } '
    'return eoShapeTextboxAutofitWrite(args); '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /16 block
SUBS = [
    ('(GH #453 C, word /16)" }, ], };', '(GH #453 C, word /16)" }, ' + AUTOFIT_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + 'var EO_BRIDGE_WRITES = { ' + IMPL),
]
MARKERS = [
    '"docx.shape.textbox.autofit.write/v1": function', 'function eoShapeTextboxAutofitWrite(',
]


def build_block():
    raw = V16_FILE.read_bytes()
    if sha(raw) != V16_FILE_SHA or len(raw) != V16_FILE_SIZE:
        sys.exit(f"REFUSE: /16 block file sha {sha(raw)} / size {len(raw)} != pinned ({V16_FILE_SHA} / {V16_FILE_SIZE}); NO OUTPUT")
    v16 = raw.decode("utf-8").rstrip()
    t = v16
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a /17 marker already present in the /16 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    t = t.replace('euro-office-bridge-word-v1/9.3.5.0/16', 'euro-office-bridge-word-v1/9.3.5.0/17', 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v16.encode("utf-8"), t.encode("utf-8")


def main():
    v16, v17 = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v17)
    atomic_write_bytes(HERE / "old.txt", v16)
    atomic_write_bytes(HERE / "new.txt", v17)
    print('{"v16_block_sha": "%s", "v16_block_size": %d, "v17_block_sha": "%s", "v17_block_size": %d}' % (sha(v16), len(v16), sha(v17), len(v17)))


if __name__ == "__main__":
    main()
