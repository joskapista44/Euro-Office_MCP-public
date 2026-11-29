#!/usr/bin/env python3
"""
Bridge /12, capability docx.shape.lineEnds.write/v1 (parent GH #370 / GH #443 U2; owner decision,
direct-internal-guard, 2026-10-08 point 7: direct internal engine calls FORBIDDEN in product
code): OFFLINE build of the euro-office-bridge-word-v1 patchVersion /12 CANDIDATE, adding ONE new
capability to the /11 block:

  docx.shape.lineEnds.write/v1   (kind WRITE, mutation TARGETED)

The /11 block (rev11-candidate's own output) is the INPUT here, sha+size pinned; this script only
ADDS the one capability to it by exact substitutions (anchors asserted to occur exactly once each)
and never touches the rev11-candidate files. Deterministic: same input -> same output sha.

What the capability is (the MEASURED technique -- a LIVE probe round, prod DS, GH #443 U0b-U0f):

  One LINE-SHAPED shape's headEnd and/or tailEnd (arrowhead) -- the SAME field the public
  ApiStroke/shape.SetLine()/Api.CreateStroke() path has no setter for at all (GH #443 U1: the
  public wrapper surface carries no arrowhead write). The measured write path is NOT the shape's
  computed `pen` (a shape-raw.pen write did not persist -- the computed/compiled descriptor is
  rebuilt on recalc, never reaching the saved package) but the shape's OWN raw spPr field, on its
  own `ln` sub-object (the SAME object the stored a:ln element actually serializes from):

    ln = spPr.ln ? spPr.ln.createDuplicate() : new (pen.constructor)();
    ln.setHeadEnd(<EndArrow>);   // only if headEnd requested
    ln.setTailEnd(<EndArrow>);   // only if tailEnd requested
    spPr.setLn(ln);

  Each <EndArrow> is built, in order of preference: (1) from an EXISTING instance's own
  constructor -- the shape's current `spPr.ln`'s own headEnd/tailEnd when one is already present,
  else the shape's own pen's headEnd/tailEnd; (2) when NEITHER end already carries an instance (a
  line with NO existing arrowhead at all -- GH #443's own main case: "put an arrow on a plain
  line") -- the bare-identifier global `AscFormat.EndArrow`, structurally checked (constructable,
  and the constructed instance carries type/w/len fields) before being trusted. A namespace/
  global-scope NAME MATCH on the arrowhead TYPE name ('triangle') was separately measured to point
  at an UNRELATED enum, AscCommon.ST_LayoutShapeType, a SmartArt layout code -- that risk is about
  guessing a VALUE by name, not about this capability's own, separately-measured CONSTRUCTOR
  identity check (GH #443 U3 LIVE: `bareIdentifierConstructorConfirmed: true` -- the bare
  `AscFormat.EndArrow` IS the same constructor the live, pre-existing arrowhead instances carry).
  The built instance's fields are set via `setType`/`setW`/`setLen` when the instance exposes them,
  else by direct `type`/`w`/`len` assignment -- which of the two actually persists is NOT yet
  LIVE-confirmed for a freshly-constructed (non-cloned) instance; the next the production host round decides.

  The code table (read from LIVE instances, never guessed or derived from the OOXML attribute
  order -- the probe's own structural safeguard against a coincidental name match):

    type:  none=0, arrow=1, diamond=2, oval=3, stealth=4, triangle=5
    w/len (width/length, the SAME code space for both): lg=0, med=1, sm=2 -- NOT alphabetical,
           NOT increasing; measured once per field value, never assumed shared between w and len
           (the probe fixture used the same value for both in every row, so independence between
           the two fields is this file's own stated limit, not a measured fact).

  Readback is the stored package's own a:ln/a:headEnd|a:tailEnd attributes (type/w/len), the SAME
  tag this capability itself just wrote through spPr.setLn -- never the in-session computed pen
  (that path is exactly what this capability exists to bypass, so trusting it for readback would
  re-introduce the same defect the write avoids).

Target addressing mirrors the EXISTING, already-landed shape-edit.cjs convention for a line shape
addressed by {afterParagraph, ordinal} -- the SAME `findDrawingParaIndex` walk
(drawing-resolve.cjs's chainFinderSource('shape')) the family's own non-Bridge commandBody already
uses for every other set_shape_line field, reproduced here independently (the Bridge capability
re-resolves its own target live, by the SAME anchor/ordinal, never trusting an already-resolved
shape reference across the Bridge boundary -- the SAME re-resolution discipline every other
word-Bridge WRITE capability in this file already uses for ITS OWN addressing).

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE. The LIVE round (a disposable the production host
window, per the owner's standing "measurement on the production host is free" rule) is the acceptance gate before
any patchVersion bump ships, the SAME gate every prior word-Bridge revision in this directory went
through first.

Usage:
  build-rev12.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V11_FILE = HERE.parent / "rev11-candidate" / "bridge-block.js"
V11_FILE_SHA = "7c6553be84cb761dcfa525e9ddc479c75bff0c23e5c3c0f17e705613ada2d751"
V11_FILE_SIZE = 117113


def atomic_write_bytes(path, data):
    """A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem -- the SAME
    fix every prior build-revN.py in this tree already carries, reused verbatim: a concurrent
    reader must never observe a partial/empty file mid-write."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


LINE_ENDS_REASONS = "bad-args, document-unavailable, drawing-not-found-live, not-a-line-shape, internal-missing, write-threw, readback-mismatch"

LINE_ENDS_ENTRY = (
    '{ id: "docx.shape.lineEnds.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one line-shaped shape, addressed {afterParagraph: the exact text of a unique host paragraph, ordinal: 1-based count of the Nth immediately-following EMPTY paragraph that itself hosts exactly one shape drawing -- the SAME walk the product set_shape_line family already uses for every other field on this intent}, args.headEnd and/or args.tailEnd (at least one required), each {type: one of none/arrow/diamond/oval/stealth/triangle, w: one of lg/med/sm (default med), len: one of lg/med/sm (default med)} -- writes the arrowhead via the shape own raw spPr.ln (createDuplicate of the existing ln, or a fresh one built off the shape own pen constructor when spPr.ln is null), never the shape own computed pen (GH #443 U0e LIVE: a pen-only write does not persist -- the computed descriptor is rebuilt on recalc). '
    'The public ApiStroke/shape.SetLine()/Api.CreateStroke() surface has no setter for either field at all (GH #443 U1 LIVE). '
    'Each EndArrow value is built, in order of preference, from the shape own existing headEnd/tailEnd instance constructor, else -- when the line carries NO existing arrowhead instance at all, the main #443 case -- from the bare-identifier global AscFormat.EndArrow, structurally confirmed constructable with type/w/len fields (never a namespace VALUE-name lookup: a namespace name match for the arrowhead TYPE NAME was measured to resolve to an UNRELATED enum, a SmartArt layout code, GH #443 U0e LIVE -- the bare constructor IDENTITY, by contrast, was separately confirmed to be the SAME constructor live instances carry, GH #443 U3 LIVE bareIdentifierConstructorConfirmed); type/w/len set via setType/setW/setLen when present on the instance, else by direct field assignment, from a FIXED, LIVE-measured code table (type: none=0, arrow=1, diamond=2, oval=3, stealth=4, triangle=5; w/len: lg=0, med=1, sm=2 -- neither alphabetical nor increasing, GH #443 U3 LIVE); a type/w/len name not in this table is refused (bad-args), never guessed or coerced. '
    'Readback via the stored package own a:ln/a:headEnd|a:tailEnd attributes (type/w/len) -- the SAME tag this capability itself writes through spPr.setLn, never the in-session computed pen; refuses readback-mismatch if either written field does not match. '
    'Named limits, refused: the anchor text not unique or the ordinal walk breaking before reaching its target (drawing-not-found-live); the resolved drawing not a line-shaped shape (not-a-line-shape); no raw spPr/ln/pen reachable, or no setHeadEnd/setTailEnd/setLn setter found (internal-missing); a thrown write (write-threw). reasons: ' + LINE_ENDS_REASONS + ' (GH #443 U2, word /12)" }, '
)

HELPER = (
    'var EO_SHAPE_LINE_ENDS_TYPE_CODE = { none: 0, arrow: 1, diamond: 2, oval: 3, stealth: 4, triangle: 5 }; '
    'var EO_SHAPE_LINE_ENDS_SIZE_CODE = { lg: 0, med: 1, sm: 2 }; '
    'function eoLineEndsFindDrawingParaIndex(doc, anchorText, ordinal) { '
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
    'function eoLineEndsRawPenOf(apiShape) { '
    'if (!apiShape) return null; '
    'if (typeof apiShape.private_GetImpl === "function") { try { var r = apiShape.private_GetImpl(); if (r) return r; } catch (e) { /* fall through */ } } '
    'var fallbackProps = ["Drawing", "Internal", "GraphicObj"]; '
    'for (var fi = 0; fi < fallbackProps.length; fi += 1) { if (apiShape[fallbackProps[fi]]) return apiShape[fallbackProps[fi]]; } '
    'return null; '
    '} '
    'function eoLineEndsEndArrowCtorOf(rawShape, existingLn) { '
    'if (!rawShape) return null; '
    'var sample = null; '
    'try { if (existingLn) sample = existingLn.headEnd || existingLn.tailEnd || null; } catch (e1) { sample = null; } '
    'if (!sample) { '
    'var pen = null; try { pen = rawShape.pen; } catch (e) { pen = null; } '
    'try { if (pen) sample = pen.headEnd || pen.tailEnd || null; } catch (e2) { sample = null; } '
    '} '
    'if (sample && sample.constructor) return sample.constructor; '
    # GH #443 U3 LIVE (bareIdentifierConstructorConfirmed: true): a NAMED global, CONSTRUCTOR-identity
    # match -- never a VALUE-name (enum-string) match, which is the risk the 'triangle' SmartArt-layout
    # false positive measured. Only reached when NEITHER end already carries an instance (a line with
    # no existing arrowhead at all -- the main GH #443 case).
    'var globalCtor = null; '
    'try { globalCtor = (typeof AscFormat !== "undefined" && typeof AscFormat.EndArrow === "function") ? AscFormat.EndArrow : null; } catch (e3) { globalCtor = null; } '
    'if (!globalCtor) return null; '
    'var probe = null; '
    'try { probe = new globalCtor(); } catch (e4) { return null; } '
    'if (!probe || typeof probe !== "object") return null; '
    'if (!("type" in probe) || !("w" in probe) || !("len" in probe)) return null; '
    'return globalCtor; '
    '} '
    'function eoLineEndsBuildEndArrow(ctor, endSpec) { '
    'if (!(endSpec.type in EO_SHAPE_LINE_ENDS_TYPE_CODE)) return { ok: false, reason: "bad-args" }; '
    'var wName = endSpec.w === undefined ? "med" : endSpec.w; '
    'var lenName = endSpec.len === undefined ? "med" : endSpec.len; '
    'if (!(wName in EO_SHAPE_LINE_ENDS_SIZE_CODE) || !(lenName in EO_SHAPE_LINE_ENDS_SIZE_CODE)) return { ok: false, reason: "bad-args" }; '
    'var typeCode = EO_SHAPE_LINE_ENDS_TYPE_CODE[endSpec.type]; '
    'var wCode = EO_SHAPE_LINE_ENDS_SIZE_CODE[wName]; '
    'var lenCode = EO_SHAPE_LINE_ENDS_SIZE_CODE[lenName]; '
    'var inst; try { inst = new ctor(); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    # GH #443 U2a (review finding): the createDuplicate-cloned-instance write path is U0f-measured;
    # a FRESHLY-CONSTRUCTED (never cloned) instance's own setter-vs-direct-assignment behaviour is
    # NOT yet LIVE-confirmed -- prefer the named setter when the instance exposes one, else fall
    # back to direct field assignment. The next the production host round decides which one actually persists.
    'try { '
    'if (typeof inst.setType === "function") inst.setType(typeCode); else inst.type = typeCode; '
    'if (typeof inst.setW === "function") inst.setW(wCode); else inst.w = wCode; '
    'if (typeof inst.setLen === "function") inst.setLen(lenCode); else inst.len = lenCode; '
    '} catch (e5) { return { ok: false, reason: "write-threw", error: String(e5).slice(0, 200) }; } '
    'return { ok: true, value: inst, typeCode: typeCode, wCode: wCode, lenCode: lenCode }; '
    '} '
    'function eoShapeLineEndsWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.afterParagraph === "string" && args.afterParagraph !== "")) return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.ordinal === "number" && Number.isInteger(args.ordinal) && args.ordinal >= 1)) return { ok: false, reason: "bad-args" }; '
    'var hasHead = args.headEnd !== undefined && args.headEnd !== null; '
    'var hasTail = args.tailEnd !== undefined && args.tailEnd !== null; '
    'if (!hasHead && !hasTail) return { ok: false, reason: "bad-args" }; '
    'if (hasHead && (!args.headEnd || typeof args.headEnd !== "object" || typeof args.headEnd.type !== "string")) return { ok: false, reason: "bad-args" }; '
    'if (hasTail && (!args.tailEnd || typeof args.tailEnd !== "object" || typeof args.tailEnd.type !== "string")) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetElementsCount !== "function" || typeof doc.GetElement !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var paraIndex = eoLineEndsFindDrawingParaIndex(doc, args.afterParagraph, args.ordinal); '
    'if (paraIndex < 0) return { ok: false, reason: "drawing-not-found-live" }; '
    'var para = doc.GetElement(paraIndex); '
    'var objs = typeof para.GetAllDrawingObjects === "function" ? (para.GetAllDrawingObjects() || []) : []; '
    'var apiShape = null; '
    'for (var oi = 0; oi < objs.length; oi += 1) { try { if (objs[oi].GetClassType() === "shape") { apiShape = objs[oi]; break; } } catch (e2) { /* skip */ } } '
    'if (!apiShape) return { ok: false, reason: "drawing-not-found-live" }; '
    'var rawShape = eoLineEndsRawPenOf(apiShape); '
    'if (!rawShape) return { ok: false, reason: "internal-missing" }; '
    'var spPr; try { spPr = rawShape.spPr; } catch (e3) { spPr = null; } '
    'if (!spPr) return { ok: false, reason: "not-a-line-shape" }; '
    'var existingLn; try { existingLn = spPr.ln; } catch (e4) { existingLn = null; } '
    'var ctor = eoLineEndsEndArrowCtorOf(rawShape, existingLn); '
    'if (!ctor) return { ok: false, reason: "internal-missing" }; '
    'var ln; '
    'try { '
    'ln = existingLn && typeof existingLn.createDuplicate === "function" ? existingLn.createDuplicate() : (rawShape.pen && typeof rawShape.pen.createDuplicate === "function" ? rawShape.pen.createDuplicate() : null); '
    '} catch (e5) { ln = null; } '
    'if (!ln) return { ok: false, reason: "internal-missing" }; '
    'if (typeof ln.setHeadEnd !== "function" || typeof ln.setTailEnd !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (typeof spPr.setLn !== "function") return { ok: false, reason: "internal-missing" }; '
    'var headBuilt = null; var tailBuilt = null; '
    'if (hasHead) { headBuilt = eoLineEndsBuildEndArrow(ctor, args.headEnd); if (headBuilt.ok !== true) return headBuilt; } '
    'if (hasTail) { tailBuilt = eoLineEndsBuildEndArrow(ctor, args.tailEnd); if (tailBuilt.ok !== true) return tailBuilt; } '
    'try { '
    'if (hasHead) ln.setHeadEnd(headBuilt.value); '
    'if (hasTail) ln.setTailEnd(tailBuilt.value); '
    'spPr.setLn(ln); '
    '} catch (e6) { return { ok: false, reason: "write-threw", error: String(e6).slice(0, 200) }; } '
    'var afterShape = null; '
    'try { '
    'var afterObjs = typeof para.GetAllDrawingObjects === "function" ? (para.GetAllDrawingObjects() || []) : []; '
    'for (var ai = 0; ai < afterObjs.length; ai += 1) { try { if (afterObjs[ai].GetClassType() === "shape") { afterShape = afterObjs[ai]; break; } } catch (e7) { /* skip */ } } '
    '} catch (e8) { afterShape = null; } '
    'var afterRaw = afterShape ? eoLineEndsRawPenOf(afterShape) : null; '
    'var afterSpPr = afterRaw ? (function () { try { return afterRaw.spPr; } catch (e9) { return null; } })() : null; '
    'var afterLn = afterSpPr ? (function () { try { return afterSpPr.ln; } catch (e10) { return null; } })() : null; '
    'var afterHead = afterLn ? (function () { try { return afterLn.headEnd; } catch (e11) { return null; } })() : null; '
    'var afterTail = afterLn ? (function () { try { return afterLn.tailEnd; } catch (e12) { return null; } })() : null; '
    'if (hasHead && !(afterHead && afterHead.type === headBuilt.typeCode && afterHead.w === headBuilt.wCode && afterHead.len === headBuilt.lenCode)) return { ok: false, reason: "readback-mismatch", observed: { headEnd: afterHead ? { type: afterHead.type, w: afterHead.w, len: afterHead.len } : null } }; '
    'if (hasTail && !(afterTail && afterTail.type === tailBuilt.typeCode && afterTail.w === tailBuilt.wCode && afterTail.len === tailBuilt.lenCode)) return { ok: false, reason: "readback-mismatch", observed: { tailEnd: afterTail ? { type: afterTail.type, w: afterTail.w, len: afterTail.len } : null } }; '
    'var applied = []; '
    'if (hasHead) applied.push("line-head-end-set"); '
    'if (hasTail) applied.push("line-tail-end-set"); '
    'return { ok: true, value: { applied: applied } }; '
    '} '
)

IMPL = (
    '"docx.shape.lineEnds.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "afterParagraph" && keys[i] !== "ordinal" && keys[i] !== "headEnd" && keys[i] !== "tailEnd") return { ok: false, reason: "unsupported-property" }; } '
    'return eoShapeLineEndsWrite(args); '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /11 block
SUBS = [
    ('word /11)" }, ], };', 'word /11)" }, ' + LINE_ENDS_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + 'var EO_BRIDGE_WRITES = { ' + IMPL),
]
MARKERS = [
    '"docx.shape.lineEnds.write/v1": function', 'function eoShapeLineEndsWrite(',
]


def build_block():
    raw = V11_FILE.read_bytes()
    if sha(raw) != V11_FILE_SHA or len(raw) != V11_FILE_SIZE:
        sys.exit(f"REFUSE: /11 block file sha {sha(raw)} / size {len(raw)} != pinned ({V11_FILE_SHA} / {V11_FILE_SIZE}); NO OUTPUT")
    v11 = raw.decode("utf-8").rstrip()
    t = v11
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a /12 marker already present in the /11 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    t = t.replace('euro-office-bridge-word-v1/9.3.5.0/11', 'euro-office-bridge-word-v1/9.3.5.0/12', 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v11.encode("utf-8"), t.encode("utf-8")


def main():
    v11, v12 = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v12)
    atomic_write_bytes(HERE / "old.txt", v11)
    atomic_write_bytes(HERE / "new.txt", v12)
    print('{"v11_block_sha": "%s", "v11_block_size": %d, "v12_block_sha": "%s", "v12_block_size": %d}' % (sha(v11), len(v11), sha(v12), len(v12)))


if __name__ == "__main__":
    main()
