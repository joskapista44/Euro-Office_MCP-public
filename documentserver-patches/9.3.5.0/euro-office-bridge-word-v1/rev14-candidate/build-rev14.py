#!/usr/bin/env python3
"""
Bridge /14, ONE capability, built in one deterministic pass over the /13 block:
  docx.section.pageNumbering.write/v1 (GH #424 WRITE; LIVE-measured, internal tracker): writes
  a section's page-number FORMAT (the stored `<w:pgNumType w:fmt="...">`) and/or
  clears its restart value so numbering CONTINUES from the previous section (removes the stored
  `w:start` attribute). Neither has a public setter path (the public `ApiSection` surface was
  scanned and found empty for both -- the public `SetStartPageNumber` only ever stores a literal
  restart number, never "no restart stated").

  FORMAT: the raw Section object's own `SetPageNumFormat(n)` DOES persist, but takes the engine's
  internal ENUM NUMBER, never the OOXML string (the first attempt, a string argument, stored
  garbage) -- a serial number-sweep (0..70, one disposable copy, one session per n, mentés+
  visszaolvasás after each) named the table: it is the OOXML `ST_NumberFormat` schema's own
  ALPHABETICAL order. This capability therefore accepts ONLY a CLOSED, NAMED list of six values
  (the ones GH #424 needs) and maps each to its MEASURED number -- never the caller's value
  passed through raw, which the sweep also measured as unsafe (an out-of-range number is not
  refused by the engine; it silently stores "none").
  RESTART/continue: the raw Section object's own `SetPageNumStart(-1)` is the measured sentinel
  that removes the stored `w:start` attribute entirely (a plain restart call with no value, or a
  value of 0, both store a LITERAL start instead -- 0 stores `w:start="0"`, a start of zero, not
  "no restart"). A control round confirmed this is not merely "not read": a section ALREADY
  carrying a NAMED, non-null fmt also lost its attribute the same way after the -1 call.

FORMAT_CODES (fixed, NAMED, never derived from the measured sweep's raw number again at call
time -- the table is ROGZITETT here, the same discipline the word/11 chart-marker-symbol enum
table uses):
  decimal 13 | lowerLetter 46 | lowerRoman 47 | none 48 | upperLetter 60 | upperRoman 61
Addressed by a 0-based `doc.GetSections()` index (the SAME argument shape
`docx.section.columns.clearStale.write/v1` above already uses -- distinct from the family-level
`{index, of}` selector, which is the product's own translation, not built here). At least one of
`format` / `continueFromPrevious` is required; both may be requested in ONE call (format set
first, then the restart cleared -- each step named in `value.applied`, in that order). Named
limits, refused BEFORE any write, nothing partially applied: a section index out of range
(section-not-found); a `format` outside the six named values (unsupported-format); a
`continueFromPrevious` present but not literally `true` (bad-args); no raw object or no
SetPageNumFormat/SetPageNumStart reachable (internal-missing); a thrown write (write-threw); a
non-integer section index or neither field requested (bad-args). Readback is IN-SESSION only
(this capability does not re-read the stored package) -- the caller's own save+reopen round (the
stored `w:fmt` / absence of `w:start`, section-pgnum-xml.cjs, which already parses both) is what
confirms persistence.

Product-side wiring (set_page_setup's own `format`/`continueFromPrevious` fields, the stored
verify) is a separate, later step -- not built here, the same precedent every prior capability in
this chain (showMarker, cantSplit, clearStale) already set: "Product-side wiring ... is not built
here."

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE. The LIVE round (a disposable the production host
window) is the acceptance gate before any patchVersion bump ships, the SAME gate every prior
word-Bridge revision in this directory went through first.

Usage:
  build-rev14.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V13_FILE = HERE.parent / "rev13-candidate" / "bridge-block.js"
V13_FILE_SHA = "1a7d2eabeec5a38bf5332a13a60fa4c49c6286617812421522e830b6ca81e8d2"
V13_FILE_SIZE = 144866


def atomic_write_bytes(path, data):
    """A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem -- the SAME
    fix every prior build-revN.py in this tree already carries, reused verbatim: a concurrent
    reader must never observe a partial/empty file mid-write."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


PAGENUMBERING_REASONS = "bad-args, document-unavailable, section-not-found, unsupported-format, internal-missing, write-threw"

PAGENUMBERING_ENTRY = (
    '{ id: "docx.section.pageNumbering.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one section, addressed {section: 0-based doc.GetSections() index}; args.format (one of a CLOSED, NAMED list: decimal|lowerLetter|lowerRoman|upperLetter|upperRoman|none, optional) and/or args.continueFromPrevious (must be literally true, optional) -- at least one required. '
    'format writes the stored w:pgNumType w:fmt via the raw Section object own SetPageNumFormat(n) -- LIVE-MEASURED (internal tracker, serial number-sweep 0..70): the setter takes the engine internal ST_NumberFormat ENUM NUMBER, never the OOXML string (a string argument stores garbage); the measured, FIXED mapping is decimal=13, lowerLetter=46, lowerRoman=47, none=48, upperLetter=60, upperRoman=61 -- a name outside this list is refused (unsupported-format), the caller value is never passed through raw (the sweep also measured an out-of-range number silently storing none, not refusing). '
    'continueFromPrevious writes the raw Section object own SetPageNumStart(-1) -- LIVE-MEASURED as the sentinel that REMOVES the stored w:start attribute entirely (0 or a bare call both store a LITERAL start instead; a control round confirmed this clears the attribute even on a section that already carries a named, non-null fmt). '
    'Both may be requested in ONE call -- format is set first, then the restart cleared, each step named in value.applied, in that order. '
    'Named limits, refused BEFORE any write, nothing partially applied: a section index out of range (section-not-found); a format outside the six named values (unsupported-format); a continueFromPrevious present but not literally true, or neither field requested, or a non-integer section index (bad-args); no raw object or no SetPageNumFormat/SetPageNumStart reachable (internal-missing); a thrown write (write-threw). Readback is IN-SESSION only -- the caller own save+reopen round (the stored w:fmt / absence of w:start, section-pgnum-xml.cjs) is what confirms persistence. reasons: ' + PAGENUMBERING_REASONS + ' (GH #424 WRITE, word /14)" }, '
)

PAGENUMBERING_HELPER = (
    # eoSectionRawImplOf is ALREADY defined by the /13 block's own clearStale capability (reused
    # verbatim, never redefined here -- the SAME discipline every chained capability in this tree
    # already follows for a shared helper).
    'function eoSectionPageNumberingWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (!(typeof args.section === "number" && Number.isInteger(args.section) && args.section >= 0)) return { ok: false, reason: "bad-args" }; '
    'var hasFormat = Object.prototype.hasOwnProperty.call(args, "format"); '
    'var hasContinue = Object.prototype.hasOwnProperty.call(args, "continueFromPrevious"); '
    'if (!hasFormat && !hasContinue) return { ok: false, reason: "bad-args" }; '
    'var FORMAT_CODES = { decimal: 13, lowerLetter: 46, lowerRoman: 47, none: 48, upperLetter: 60, upperRoman: 61 }; '
    'var formatCode = null; '
    'if (hasFormat) { '
    'if (typeof args.format !== "string" || !Object.prototype.hasOwnProperty.call(FORMAT_CODES, args.format)) return { ok: false, reason: "unsupported-format" }; '
    'formatCode = FORMAT_CODES[args.format]; '
    '} '
    'if (hasContinue && args.continueFromPrevious !== true) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetSections !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var sections; try { sections = doc.GetSections() || []; } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!Array.isArray(sections) || !sections[args.section]) return { ok: false, reason: "section-not-found" }; '
    'var apiSection = sections[args.section]; '
    'var raw = eoSectionRawImplOf(apiSection); '
    'if (!raw) return { ok: false, reason: "internal-missing" }; '
    # Both required setters are checked BEFORE either is called -- a combined {format,
    # continueFromPrevious} request is atomic (nothing partially applied), the SAME "refused
    # BEFORE any write" discipline this file's own manifest text already promises.
    'if (hasFormat && typeof raw.SetPageNumFormat !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (hasContinue && typeof raw.SetPageNumStart !== "function") return { ok: false, reason: "internal-missing" }; '
    'var applied = []; '
    'if (hasFormat) { '
    'try { raw.SetPageNumFormat(formatCode); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'applied.push("pagenum-format-set"); '
    '} '
    'if (hasContinue) { '
    'try { raw.SetPageNumStart(-1); } catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'applied.push("pagenum-continue-cleared"); '
    '} '
    'return { ok: true, value: { applied: applied, section: args.section } }; '
    '} '
)

PAGENUMBERING_IMPL = (
    '"docx.section.pageNumbering.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "section" && keys[i] !== "format" && keys[i] !== "continueFromPrevious") return { ok: false, reason: "unsupported-property" }; } '
    'return eoSectionPageNumberingWrite(args); '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /13 block. The anchor is clearStale's
# own closing tag (the LAST capability the /13 block added) -- the SAME "chain onto the previous
# round's own unique tail" discipline build-rev13.py already used for its second/third rounds.
SUBS = [
    ('(GH #453 B stale-cols, word /13)" }, ], };', '(GH #453 B stale-cols, word /13)" }, ' + PAGENUMBERING_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', PAGENUMBERING_HELPER + 'var EO_BRIDGE_WRITES = { ' + PAGENUMBERING_IMPL),
]
MARKERS = [
    '"docx.section.pageNumbering.write/v1": function', 'function eoSectionPageNumberingWrite(',
]


def build_block():
    raw = V13_FILE.read_bytes()
    if sha(raw) != V13_FILE_SHA or len(raw) != V13_FILE_SIZE:
        sys.exit(f"REFUSE: /13 block file sha {sha(raw)} / size {len(raw)} != pinned ({V13_FILE_SHA} / {V13_FILE_SIZE}); NO OUTPUT")
    v13 = raw.decode("utf-8").rstrip()
    t = v13
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a /14 marker already present in the /13 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    t = t.replace('euro-office-bridge-word-v1/9.3.5.0/13', 'euro-office-bridge-word-v1/9.3.5.0/14', 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v13.encode("utf-8"), t.encode("utf-8")


def main():
    v13, v14 = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v14)
    atomic_write_bytes(HERE / "old.txt", v13)
    atomic_write_bytes(HERE / "new.txt", v14)
    print('{"v13_block_sha": "%s", "v13_block_size": %d, "v14_block_sha": "%s", "v14_block_size": %d}' % (sha(v13), len(v13), sha(v14), len(v14)))


if __name__ == "__main__":
    main()
