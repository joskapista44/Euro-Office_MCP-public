#!/usr/bin/env python3
"""
Bridge /15, ONE capability, built in one deterministic pass over the /14 block:
  docx.paragraph.fieldSpans.read/v1 (GH #422 U7, READ, mutation NO): for ONE paragraph (a 0-based
  doc.GetElement index) the span of every COMPLEX field it holds, in PUBLIC run indexes -- the same
  indexes paragraph.GetElement(i) uses -- so the product can tell a field's own runs (begin marker,
  instruction, separate marker, cached result, end marker) from the plain runs around them. The
  public run API cannot: every one of those runs is an ApiRun, the markers/instruction runs read as
  empty text, and the result run reads as ordinary text (GH #422 U6, LIVE on prod DS /11: maintainer,
  DATE begin 1 / separate 3 / end 5 / result 4, PAGEREF 7 / 9 / 11 / 10).

  MEASURED BASIS (GH #422 U6, no guess): the raw paragraph (`ApiParagraph.Paragraph`) answers
  GetAllFields(false, items) with ONE CComplexField container per field; the container's
  GetInstruction() TYPE (CFieldInstructionDATE / CFieldInstructionPAGEREF ...) is reliable (its
  ToString() serialisation is NOT -- never read here); the container's BeginChar / SeparateChar /
  EndChar objects sit INSIDE a raw run's own content (an own property or an element of an
  array-valued own property), found by REFERENCE IDENTITY, never by text. The raw run list and the
  public run list are the same list (equal counts are CHECKED, run-count-mismatch otherwise).

  A field whose markers cannot ALL be resolved -- or are inconsistent (end not after begin,
  separate outside them, two markers in ONE run) -- is reported `{ index, kind, unresolved:
  <named reason> }`, never guessed. NESTING is reported (`nestedIn`: the index of the smallest
  field whose begin..end span contains this one, else null), not resolved.

  RESULT SHAPE: { paragraph, runCount, fields: [ { index, kind, beginRun, separateRun, endRun,
  codeRuns: [runs strictly between begin and separate], resultRuns: [runs strictly between
  separate and end], nestedIn } | { index, kind, unresolved } ] } -- `index` is the container's
  position in GetAllFields' own order; `kind` is the CFieldInstruction* type suffix, upper-cased
  (DATE | PAGEREF | ...), UNKNOWN when the type is not of that shape.
  Named refusals: bad-args, document-unavailable, paragraph-out-of-range, paragraph-unreadable,
  not-a-paragraph, internal-missing, run-count-mismatch, getAllFields-threw, unsupported-property.

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE. The LIVE round (a disposable the production host
window, the GH #422 U7 harness) is the acceptance gate before any patchVersion bump ships.

Usage:
  build-rev15.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V14_FILE = HERE.parent / "rev14-candidate" / "bridge-block.js"
V14_FILE_SHA = "dffa1d80cc808f75f59734bfc97883dc476eb37dc7d9a1c76995b6add367fa7a"
V14_FILE_SIZE = 149615


def atomic_write_bytes(path, data):
    """A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem -- the SAME
    fix every prior build-revN.py in this tree already carries, reused verbatim."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


FIELDSPANS_REASONS = "bad-args, document-unavailable, paragraph-out-of-range, paragraph-unreadable, not-a-paragraph, internal-missing, run-count-mismatch, getAllFields-threw, unsupported-property"

FIELDSPANS_ENTRY = (
    '{ id: "docx.paragraph.fieldSpans.read/v1", version: 1, kind: "READ", format: "DOCX", mutation: "NO", '
    'semanticContract: "one paragraph by 0-based document-element index: for every COMPLEX field it holds, the field span in PUBLIC run indexes (the paragraph.GetElement(i) indexes) -- {index, kind, beginRun, separateRun, endRun, codeRuns, resultRuns, nestedIn} -- '
    'because the public run API cannot tell a field own runs (begin marker, instruction, separate marker, cached result, end marker) from plain runs. '
    'LIVE-MEASURED basis (GH #422 U6): the raw paragraph GetAllFields(false, items) yields one container per field; the container GetInstruction() TYPE (CFieldInstruction*) names the kind (its ToString is NOT used); the container BeginChar/SeparateChar/EndChar objects are found INSIDE a raw run content by REFERENCE IDENTITY. '
    'A field whose markers cannot all be resolved, or are inconsistent, is reported {index, kind, unresolved: reason} and never guessed; nesting is reported (nestedIn), not resolved. mutation NO -- nothing is written. '
    'reasons: ' + FIELDSPANS_REASONS + ' (GH #422 U7 READ, word /15)" }, '
)

FIELDSPANS_HELPER = (
    'function eoFieldSpansFindMarker(rawEls, marker) { '
    'if (!marker) return -1; '
    'for (var i = 0; i < rawEls.length; i += 1) { if (rawEls[i] === marker) return i; } '
    # one level INSIDE a raw run: an own property value, or an element of an array-valued own property (GH #422 U6 v3, measured)
    'for (var ri = 0; ri < rawEls.length; ri += 1) { '
    'var run = rawEls[ri]; if (!run) continue; '
    'var own; try { own = Object.getOwnPropertyNames(run); } catch (e) { continue; } '
    'for (var k = 0; k < own.length; k += 1) { '
    'var v; try { v = run[own[k]]; } catch (e) { continue; } '
    'if (v === marker) return ri; '
    'if (Array.isArray(v)) { for (var q = 0; q < v.length; q += 1) { if (v[q] === marker) return ri; } } '
    '} '
    '} '
    'return -1; '
    '} '
    'function eoFieldSpansMarker(container, name) { '
    'var v; try { v = container[name]; } catch (e) { v = null; } '
    'if (!v) { var g = "Get" + name; try { if (typeof container[g] === "function") v = container[g](); } catch (e) { v = null; } } '
    'return v || null; '
    '} '
    'function eoParagraphFieldSpansRead(args) { '
    'if (!args || typeof args !== "object" || !argsOk("paragraph", args.paragraph)) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetElementsCount !== "function" || typeof doc.GetElement !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var n; try { n = doc.GetElementsCount(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (args.paragraph >= n) return { ok: false, reason: "paragraph-out-of-range" }; '
    'var el; try { el = doc.GetElement(args.paragraph); } catch (e) { return { ok: false, reason: "paragraph-unreadable" }; } '
    'if (!el || typeof el.GetClassType !== "function" || el.GetClassType() !== "paragraph") return { ok: false, reason: "not-a-paragraph" }; '
    'var raw = el.Paragraph; '
    'if (!raw || typeof raw.GetAllFields !== "function" || typeof raw.GetElementsCount !== "function" || typeof raw.GetElement !== "function" || typeof el.GetElementsCount !== "function") return { ok: false, reason: "internal-missing" }; '
    'var pubCount; var rawCount; try { pubCount = el.GetElementsCount(); rawCount = raw.GetElementsCount(); } catch (e) { return { ok: false, reason: "paragraph-unreadable" }; } '
    'if (pubCount !== rawCount) return { ok: false, reason: "run-count-mismatch" }; '
    'var rawEls = []; for (var i = 0; i < rawCount; i += 1) { try { rawEls.push(raw.GetElement(i)); } catch (e) { return { ok: false, reason: "paragraph-unreadable" }; } } '
    'var items = []; try { raw.GetAllFields(false, items); } catch (e) { return { ok: false, reason: "getAllFields-threw" }; } '
    'var fields = []; '
    'for (var f = 0; f < items.length; f += 1) { '
    'var c = items[f]; var kind = "UNKNOWN"; '
    'try { var instr = typeof c.GetInstruction === "function" ? c.GetInstruction() : null; var cn = instr && instr.constructor ? String(instr.constructor.name || "") : ""; var m = /^CFieldInstruction([A-Za-z0-9_]+)$/.exec(cn); if (m) kind = m[1].toUpperCase(); } catch (e) { kind = "UNKNOWN"; } '
    'var b = eoFieldSpansFindMarker(rawEls, eoFieldSpansMarker(c, "BeginChar")); '
    'var s = eoFieldSpansFindMarker(rawEls, eoFieldSpansMarker(c, "SeparateChar")); '
    'var e2 = eoFieldSpansFindMarker(rawEls, eoFieldSpansMarker(c, "EndChar")); '
    'if (b < 0 || s < 0 || e2 < 0) { fields.push({ index: f, kind: kind, unresolved: "marker-not-found" }); continue; } '
    'if (!(b < s && s < e2)) { fields.push({ index: f, kind: kind, unresolved: b === s || s === e2 || b === e2 ? "markers-share-a-run" : "marker-order" }); continue; } '
    'var code = []; for (var x = b + 1; x < s; x += 1) code.push(x); '
    'var result = []; for (var y = s + 1; y < e2; y += 1) result.push(y); '
    'fields.push({ index: f, kind: kind, beginRun: b, separateRun: s, endRun: e2, codeRuns: code, resultRuns: result, nestedIn: null }); '
    '} '
    # NESTING: the smallest resolved field whose begin..end span strictly contains this one
    'for (var u = 0; u < fields.length; u += 1) { '
    'if (fields[u].unresolved) continue; '
    'var best = null; '
    'for (var w = 0; w < fields.length; w += 1) { '
    'if (w === u || fields[w].unresolved) continue; '
    'if (fields[w].beginRun < fields[u].beginRun && fields[w].endRun > fields[u].endRun && (best === null || fields[w].endRun - fields[w].beginRun < fields[best].endRun - fields[best].beginRun)) best = w; '
    '} '
    'fields[u].nestedIn = best === null ? null : fields[best].index; '
    '} '
    'return { ok: true, value: { paragraph: args.paragraph, runCount: rawCount, fields: fields } }; '
    '} '
)

FIELDSPANS_IMPL = (
    '"docx.paragraph.fieldSpans.read/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "paragraph") return { ok: false, reason: "unsupported-property" }; } '
    'return eoParagraphFieldSpansRead(args); '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /14 block.
SUBS = [
    ('(GH #424 WRITE, word /14)" }, ], };', '(GH #424 WRITE, word /14)" }, ' + FIELDSPANS_ENTRY + '], };'),
    ('var EO_BRIDGE_CAPS = { ', FIELDSPANS_HELPER + 'var EO_BRIDGE_CAPS = { ' + FIELDSPANS_IMPL),
]
MARKERS = [
    '"docx.paragraph.fieldSpans.read/v1": function', 'function eoParagraphFieldSpansRead(',
]


def build_block():
    raw = V14_FILE.read_bytes()
    if sha(raw) != V14_FILE_SHA or len(raw) != V14_FILE_SIZE:
        sys.exit(f"REFUSE: /14 block file sha {sha(raw)} / size {len(raw)} != pinned ({V14_FILE_SHA} / {V14_FILE_SIZE}); NO OUTPUT")
    v14 = raw.decode("utf-8").rstrip()
    t = v14
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a /15 marker already present in the /14 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    t = t.replace('euro-office-bridge-word-v1/9.3.5.0/14', 'euro-office-bridge-word-v1/9.3.5.0/15', 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v14.encode("utf-8"), t.encode("utf-8")


def main():
    v14, v15 = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v15)
    atomic_write_bytes(HERE / "old.txt", v14)
    atomic_write_bytes(HERE / "new.txt", v15)
    print('{"v14_block_sha": "%s", "v14_block_size": %d, "v15_block_sha": "%s", "v15_block_size": %d}' % (sha(v14), len(v14), sha(v15), len(v15)))


if __name__ == "__main__":
    main()
