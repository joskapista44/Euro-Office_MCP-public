#!/usr/bin/env python3
"""
GH #481 U2 (parent #370) -- OFFLINE build of the euro-office-bridge-word-v1 patchVersion /10 CANDIDATE, EXTENDED with ONE more capability:

  docx.notes.numbering.write/v1   (kind WRITE, mutation TARGETED)

The /10 block the rev10b-candidate build already produces (group-child image resize/replace +
the two tracked hyperlink capabilities) is the INPUT here, sha pinned; this script only ADDS the
footnote/endnote numbering capability to it by exact substitutions (two anchors, each asserted to
occur exactly once) and never touches the rev10b-candidate files. patchVersion stays /10 (the
capability joins the same revision). Deterministic: same input -> same output sha.

What the capability is (the MEASURED technique, GH #481 U1-U1d, docs/evidence/
gh481-u1-note-numbering-write-path-20261121/live-prod-ds7-note-numbering-write-path-measured.json):
  SECTION scope: the target section's own raw object (private_GetImpl(), falling back to
  .Section/.Pr/.SectPr) exposes SetFootnoteNumFormat/SetFootnoteNumStart/SetFootnoteNumRestart/
  SetFootnotePos (and the Endnote pair) directly -- confirmed persistent per section, independently
  of every other section. DOCUMENT scope: the document's raw object (private_GetImpl(), falling
  back to .Document/.Internal/.LogicDocument) exposes Get/SetFootnotePr and Get/SetEndnotePr -- a
  CAscFootnotePr wrapper with plain, assignable data properties (NumFormat/NumStart/NumRestart/Pos
  -- U1d's own measurement found zero function setters on the sample), and SetFootnotePr(sample,
  true) (second arg = apply to every section) is the measured mechanism that persists -- it lands
  as a per-section override on every section; the engine does NOT write settings.xml for this (a
  named property, not a hiding defect).

  Enum resolution: numFmt/numRestart are resolved from the engine's OWN live enum objects
  (Asc.c_oAscNumberingFormat / Asc.c_oAscFootnoteRestart) by PascalCase key name at call time
  (measured: 'lowerRoman' -> 'LowerRoman' -> 47; 'eachSect' -> 'EachSect' -> 1) -- never a hardcoded
  number.

  GH #481 U2f (LIVE-measured, production DS /7, a disposable copy): the U1-era measurement above
  ("`pos` is passed as the raw OOXML string directly") was WRONG for the save/serialize step --
  the in-session Set/Get pair echoes back whatever string is passed (faithfully, with its type),
  but the SAVED file always lands on ONE fixed value per kind regardless of which valid string was
  requested (footnote always -> 'beneathText', endnote always -> 'docEnd'). There is no accessible
  `Asc.c_oAsc*Pos*` enum for this on the engine's own namespaces except `Asc.c_oAscFootnotePos`
  (shared across BOTH kinds: BeneathText=0, DocEnd=1, PageBottom=2, SectEnd=3), and even that is
  measured to NOT apply uniformly: a numeric 1 ("DocEnd" by the enum's own name) persists as
  footnote 'docEnd' AND as endnote 'sectEnd', never 'docEnd', for endnote. The MEASURED,
  product-contract write mapping used here: footnote beneathText->0, pageBottom->2 (both match the
  enum by name); endnote docEnd->0 (NOT the enum's DocEnd=1 -- the engine's own measured behavior,
  diverging from the enum name), sectEnd->3 (matches the enum's SectEnd). The reverse (read) side
  uses the SAME measured per-kind table to turn a getter's returned NUMBER back into the matching
  OOXML string name -- an unrecognized number (or a non-number) resolves to null, never guessed.

  Self-check: after the Set* calls, the handler re-reads via the paired Get* methods (section scope)
  or a fresh Get{Footnote,Endnote}Pr() call (document scope) and refuses readback-mismatch if the
  value does not match what was requested -- an IN-SESSION plausibility check only (this receipt is
  capped at DISPATCH_ONLY authority by the core orchestrator; the actual confirmation is the
  stored-file reopen, read_note_numbering, GH #430, run separately).

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE. The LIVE round (prod /7 refusal +
a the production host /10 window for the real write) is the acceptance gate before any patchVersion bump ships.

Usage:
  build-rev10c.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V10B_FILE = HERE.parent / "rev10b-candidate" / "bridge-block.js"
V10B_FILE_SHA = "9881d0d7b4a54988ff554900b751cec26a8c11bb8250b0175b285bd8d00dc22b"
V10B_FILE_SIZE = 77362


def atomic_write_bytes(path, data):
    """write_bytes() truncates in place -- a concurrent reader (e.g. docx-gh481-u2-notes-numbering-
    write-bridge.test.cjs, which both rebuilds and reads this same bridge-block.js) can observe a
    partial/empty file mid-write. A temp file in the SAME directory + os.replace() is atomic on a
    POSIX filesystem: any reader sees either the old complete file or the new one, never a partial
    one. internal tracker (the SAME fix as build-rev10b.py's own atomic_write_bytes, per a maintainer's own
    follow-up #ref)."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


REASONS = ("bad-args, document-unavailable, section-index-out-of-range, internal-missing, "
           "unsupported-numfmt-value, unsupported-numrestart-value, unsupported-pos-value, "
           "write-threw, readback-mismatch")

ENTRY = (
    '{ id: "docx.notes.numbering.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "footnote/endnote numbering (numFmt/numStart/numRestart/pos), at section (args.scope=\\"section\\", args.sectionIndex, by document-order index) or document (args.scope=\\"document\\", applies to every section via the measured SetFootnotePr/SetEndnotePr(sample, true) override -- it never writes settings.xml) scope, args.kind is \\"footnote\\" or \\"endnote\\", args.fields names one or more of numFmt (a string resolved against the engine own Asc.c_oAscNumberingFormat enum by PascalCase key, e.g. \\"lowerRoman\\" -> \\"LowerRoman\\"), numStart (a positive integer), numRestart (a string resolved against Asc.c_oAscFootnoteRestart the same way), pos (a string resolved to a MEASURED numeric code, kind-dependent: footnote beneathText/pageBottom, endnote docEnd/sectEnd -- unsupported-pos-value on any other string, never a guessed code; GH #481 U2f, a plain string argument does not survive the save/serialize step). '
    'Section scope calls the section own raw object SetFootnoteNumFormat/SetFootnoteNumStart/SetFootnoteNumRestart/SetFootnotePos (or the Endnote pair) directly, one call per named field. Document scope mutates the plain-data sample Get{Footnote,Endnote}Pr() returns (NumFormat/NumStart/NumRestart/Pos) and calls Set{Footnote,Endnote}Pr(sample, true). '
    'After the write, the handler re-reads via the paired getters (section) or a fresh Get*Pr() call (document) and refuses readback-mismatch on any value that does not match what was requested -- an in-session plausibility check only, never promoted to a live-verified claim by the caller. '
    'Named limits, refused: a value the engine own enum object does not expose a matching key for (unsupported-numfmt-value / unsupported-numrestart-value) -- never a guessed numeric code; an out-of-range sectionIndex (section-index-out-of-range); a document scope call carrying sectionIndex is a caller-side bad-args, rejected before this handler (the product schema, not this handler, enforces that). reasons: ' + REASONS + ' (GH #481 U2, word /10)" }, '
)

HELPER = (
    'function eoNoteNumRawImplOf(obj, fallbackProps) { '
    'if (!obj) return null; '
    'if (typeof obj.private_GetImpl === "function") { try { var r = obj.private_GetImpl(); if (r) return r; } catch (e) { /* try fallbacks */ } } '
    'for (var i = 0; i < fallbackProps.length; i += 1) { var p = fallbackProps[i]; if (obj && typeof obj === "object" && p in obj && obj[p]) return obj[p]; } '
    'return null; '
    '} '
    'function eoNoteNumEnumCode(enumObj, value) { '
    'if (!enumObj || typeof value !== "string" || value === "") return undefined; '
    'var key = value.charAt(0).toUpperCase() + value.slice(1); '
    'var code = enumObj[key]; '
    'return typeof code === "number" ? code : undefined; '
    '} '
    'function eoNoteNumPosCode(isFootnote, pos) { '
    'if (isFootnote) { '
    'if (pos === "beneathText") return 0; '
    'if (pos === "pageBottom") return 2; '
    'return undefined; '
    '} '
    'if (pos === "docEnd") return 0; '
    'if (pos === "sectEnd") return 3; '
    'return undefined; '
    '} '
    'function eoNotesNumberingWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (args.scope !== "section" && args.scope !== "document") return { ok: false, reason: "bad-args" }; '
    'if (args.kind !== "footnote" && args.kind !== "endnote") return { ok: false, reason: "bad-args" }; '
    'if (args.scope === "section" && !(typeof args.sectionIndex === "number" && args.sectionIndex >= 0 && Math.floor(args.sectionIndex) === args.sectionIndex)) return { ok: false, reason: "bad-args" }; '
    'if (args.scope === "document" && args.sectionIndex !== undefined) return { ok: false, reason: "bad-args" }; '
    'var fields = args.fields; '
    'if (!fields || typeof fields !== "object") return { ok: false, reason: "bad-args" }; '
    'var fieldNames = Object.keys(fields); '
    'var ALLOWED_FIELDS = ["numFmt", "numStart", "numRestart", "pos"]; '
    'for (var fi = 0; fi < fieldNames.length; fi += 1) { if (ALLOWED_FIELDS.indexOf(fieldNames[fi]) < 0) return { ok: false, reason: "bad-args" }; } '
    'if (fieldNames.length === 0) return { ok: false, reason: "bad-args" }; '
    'if (fields.numStart !== undefined && (typeof fields.numStart !== "number" || fields.numStart < 1 || Math.floor(fields.numStart) !== fields.numStart)) return { ok: false, reason: "bad-args" }; '
    'if (fields.pos !== undefined && (typeof fields.pos !== "string" || fields.pos === "")) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetSections !== "function") return { ok: false, reason: "document-unavailable" }; '
    'var numFmtCode; '
    'if (fields.numFmt !== undefined) { '
    'numFmtCode = eoNoteNumEnumCode(typeof Asc !== "undefined" ? Asc.c_oAscNumberingFormat : null, fields.numFmt); '
    'if (typeof numFmtCode !== "number") return { ok: false, reason: "unsupported-numfmt-value" }; '
    '} '
    'var numRestartCode; '
    'if (fields.numRestart !== undefined) { '
    'numRestartCode = eoNoteNumEnumCode(typeof Asc !== "undefined" ? Asc.c_oAscFootnoteRestart : null, fields.numRestart); '
    'if (typeof numRestartCode !== "number") return { ok: false, reason: "unsupported-numrestart-value" }; '
    '} '
    'var isFootnote = args.kind === "footnote"; '
    'var posCode; '
    'if (fields.pos !== undefined) { '
    'posCode = eoNoteNumPosCode(isFootnote, fields.pos); '
    'if (typeof posCode !== "number") return { ok: false, reason: "unsupported-pos-value" }; '
    '} '
    'if (args.scope === "section") { '
    'var secs; try { secs = doc.GetSections(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!secs || args.sectionIndex >= secs.length) return { ok: false, reason: "section-index-out-of-range" }; '
    'var sec = secs[args.sectionIndex]; '
    'var secRaw = eoNoteNumRawImplOf(sec, ["Section", "Pr", "SectPr", "Internal"]); '
    'if (!secRaw) return { ok: false, reason: "internal-missing" }; '
    'var setFmt = isFootnote ? "SetFootnoteNumFormat" : "SetEndnoteNumFormat"; '
    'var setStart = isFootnote ? "SetFootnoteNumStart" : "SetEndnoteNumStart"; '
    'var setRestart = isFootnote ? "SetFootnoteNumRestart" : "SetEndnoteNumRestart"; '
    'var setPos = isFootnote ? "SetFootnotePos" : "SetEndnotePos"; '
    'if (fields.numFmt !== undefined && typeof secRaw[setFmt] !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (fields.numStart !== undefined && typeof secRaw[setStart] !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (fields.numRestart !== undefined && typeof secRaw[setRestart] !== "function") return { ok: false, reason: "internal-missing" }; '
    'if (fields.pos !== undefined && typeof secRaw[setPos] !== "function") return { ok: false, reason: "internal-missing" }; '
    'try { '
    'if (fields.numFmt !== undefined) secRaw[setFmt](numFmtCode); '
    'if (fields.numStart !== undefined) secRaw[setStart](fields.numStart); '
    'if (fields.numRestart !== undefined) secRaw[setRestart](numRestartCode); '
    'if (fields.pos !== undefined) secRaw[setPos](posCode); '
    '} catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'var getFmt = isFootnote ? "GetFootnoteNumFormat" : "GetEndnoteNumFormat"; '
    'var getStart = isFootnote ? "GetFootnoteNumStart" : "GetEndnoteNumStart"; '
    'var getRestart = isFootnote ? "GetFootnoteNumRestart" : "GetEndnoteNumRestart"; '
    'var getPos = isFootnote ? "GetFootnotePos" : "GetEndnotePos"; '
    'try { '
    'if (fields.numFmt !== undefined && typeof secRaw[getFmt] === "function" && secRaw[getFmt]() !== numFmtCode) return { ok: false, reason: "readback-mismatch" }; '
    'if (fields.numStart !== undefined && typeof secRaw[getStart] === "function" && secRaw[getStart]() !== fields.numStart) return { ok: false, reason: "readback-mismatch" }; '
    'if (fields.numRestart !== undefined && typeof secRaw[getRestart] === "function" && secRaw[getRestart]() !== numRestartCode) return { ok: false, reason: "readback-mismatch" }; '
    'if (fields.pos !== undefined && typeof secRaw[getPos] === "function" && secRaw[getPos]() !== posCode) return { ok: false, reason: "readback-mismatch" }; '
    '} catch (e) { return { ok: false, reason: "readback-mismatch", error: String(e).slice(0, 200) }; } '
    'return { ok: true, value: { applied: ["note-numbering-section-set"], fields: fieldNames } }; '
    '} '
    'var docRaw = eoNoteNumRawImplOf(doc, ["Document", "Internal", "LogicDocument"]); '
    'if (!docRaw) return { ok: false, reason: "internal-missing" }; '
    'var getPrName = isFootnote ? "GetFootnotePr" : "GetEndnotePr"; '
    'var setPrName = isFootnote ? "SetFootnotePr" : "SetEndnotePr"; '
    'if (typeof docRaw[getPrName] !== "function" || typeof docRaw[setPrName] !== "function") return { ok: false, reason: "internal-missing" }; '
    'var sample; try { sample = docRaw[getPrName](); } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'if (!sample || typeof sample !== "object") return { ok: false, reason: "internal-missing" }; '
    'try { '
    'if (fields.numFmt !== undefined) sample.NumFormat = numFmtCode; '
    'if (fields.numStart !== undefined) sample.NumStart = fields.numStart; '
    'if (fields.numRestart !== undefined) sample.NumRestart = numRestartCode; '
    'if (fields.pos !== undefined) sample.Pos = posCode; '
    'docRaw[setPrName](sample, true); '
    '} catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'var after; try { after = docRaw[getPrName](); } catch (e) { return { ok: false, reason: "readback-mismatch" }; } '
    'if (!after || typeof after !== "object") return { ok: false, reason: "readback-mismatch" }; '
    'if (fields.numFmt !== undefined && after.NumFormat !== numFmtCode) return { ok: false, reason: "readback-mismatch" }; '
    'if (fields.numStart !== undefined && after.NumStart !== fields.numStart) return { ok: false, reason: "readback-mismatch" }; '
    'if (fields.numRestart !== undefined && after.NumRestart !== numRestartCode) return { ok: false, reason: "readback-mismatch" }; '
    'if (fields.pos !== undefined && after.Pos !== posCode) return { ok: false, reason: "readback-mismatch" }; '
    'return { ok: true, value: { applied: ["note-numbering-document-set"], fields: fieldNames } }; '
    '} '
)

IMPL = (
    '"docx.notes.numbering.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "scope" && keys[i] !== "kind" && keys[i] !== "sectionIndex" && keys[i] !== "fields") return { ok: false, reason: "unsupported-property" }; } '
    'var r = eoNotesNumberingWrite(args); if (!r.ok) return r; return { ok: true, value: r.value }; '
    '}, '
)


# ---- U2b: docx.notes.numbering.read/v1 -- the companion READ (review finding on U2: without a live read, verifyPrimitive could never reach LIVE_VERIFY, and an uncertain-only task is never saved) ------------------------
READ_REASONS = "bad-args, document-unavailable, section-index-out-of-range, internal-missing"

READ_ENTRY = (
    '{ id: "docx.notes.numbering.read/v1", version: 1, kind: "READ", format: "DOCX", mutation: "NO", '
    'semanticContract: "footnote/endnote numbering (numFmt/numStart/numRestart/pos, BOTH kinds in one call), at section (args.scope=\\"section\\", args.sectionIndex) or document (args.scope=\\"document\\", the direct Get{Footnote,Endnote}Pr() sample) scope -- the companion read for docx.notes.numbering.write/v1, same addressing. Reads the SAME raw objects the write handler reaches (private_GetImpl(), falling back to .Section/.Pr/.SectPr for a section, .Document/.Internal/.LogicDocument for the document); numFmt/numRestart are resolved back to their STRING name from the engine own Asc.c_oAscNumberingFormat/Asc.c_oAscFootnoteRestart enum objects (the REVERSE of the write side own PascalCase lookup -- a numeric code with no matching key resolves to null, never a guessed name); numStart is the raw number; pos is resolved back to its OOXML string name from the SAME MEASURED, kind-dependent table the write side uses (GH #481 U2f) -- an unrecognized number resolves to null, never a guessed name. '
    'Per field, per kind: null means the getter is absent or threw (an honest absence, never a guessed default) -- the SAME per-field null-on-unreadable discipline note-numbering-xml.cjs (GH #430, the stored-file reader) already uses, just for the live session instead of the saved package. reasons: ' + READ_REASONS + ' (GH #481 U2b, word /10)" }, '
)

READ_HELPER = (
    'function eoNoteNumEnumName(enumObj, code) { '
    'if (!enumObj || typeof code !== "number") return null; '
    'for (var k in enumObj) { if (Object.prototype.hasOwnProperty.call(enumObj, k) && enumObj[k] === code) return k.charAt(0).toLowerCase() + k.slice(1); } '
    'return null; '
    '} '
    'function eoNoteNumPosName(isFootnote, code) { '
    'if (typeof code !== "number") return null; '
    'if (isFootnote) { '
    'if (code === 0) return "beneathText"; '
    'if (code === 1) return "docEnd"; '
    'if (code === 2) return "pageBottom"; '
    'if (code === 3) return "sectEnd"; '
    'return null; '
    '} '
    'if (code === 0) return "docEnd"; '
    'if (code === 1 || code === 2 || code === 3) return "sectEnd"; '
    'return null; '
    '} '
    'function eoNoteNumReadKind(rawObj, isFootnote, viaPr) { '
    'if (viaPr) { '
    'var getPrName = isFootnote ? "GetFootnotePr" : "GetEndnotePr"; '
    'if (typeof rawObj[getPrName] !== "function") return { numFmt: null, numStart: null, numRestart: null, pos: null }; '
    'var sample; try { sample = rawObj[getPrName](); } catch (e) { return { numFmt: null, numStart: null, numRestart: null, pos: null }; } '
    'if (!sample || typeof sample !== "object") return { numFmt: null, numStart: null, numRestart: null, pos: null }; '
    'return { '
    'numFmt: eoNoteNumEnumName(typeof Asc !== "undefined" ? Asc.c_oAscNumberingFormat : null, sample.NumFormat), '
    'numStart: typeof sample.NumStart === "number" ? sample.NumStart : null, '
    'numRestart: eoNoteNumEnumName(typeof Asc !== "undefined" ? Asc.c_oAscFootnoteRestart : null, sample.NumRestart), '
    'pos: eoNoteNumPosName(isFootnote, sample.Pos), '
    '}; '
    '} '
    'var getFmt = isFootnote ? "GetFootnoteNumFormat" : "GetEndnoteNumFormat"; '
    'var getStart = isFootnote ? "GetFootnoteNumStart" : "GetEndnoteNumStart"; '
    'var getRestart = isFootnote ? "GetFootnoteNumRestart" : "GetEndnoteNumRestart"; '
    'var getPos = isFootnote ? "GetFootnotePos" : "GetEndnotePos"; '
    'var numFmt = null; if (typeof rawObj[getFmt] === "function") { try { numFmt = eoNoteNumEnumName(typeof Asc !== "undefined" ? Asc.c_oAscNumberingFormat : null, rawObj[getFmt]()); } catch (e) { numFmt = null; } } '
    'var numStart = null; if (typeof rawObj[getStart] === "function") { try { var vs = rawObj[getStart](); numStart = typeof vs === "number" ? vs : null; } catch (e) { numStart = null; } } '
    'var numRestart = null; if (typeof rawObj[getRestart] === "function") { try { numRestart = eoNoteNumEnumName(typeof Asc !== "undefined" ? Asc.c_oAscFootnoteRestart : null, rawObj[getRestart]()); } catch (e) { numRestart = null; } } '
    'var pos = null; if (typeof rawObj[getPos] === "function") { try { pos = eoNoteNumPosName(isFootnote, rawObj[getPos]()); } catch (e) { pos = null; } } '
    'return { numFmt: numFmt, numStart: numStart, numRestart: numRestart, pos: pos }; '
    '} '
    'function eoNotesNumberingRead(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (args.scope !== "section" && args.scope !== "document") return { ok: false, reason: "bad-args" }; '
    'if (args.scope === "section" && !(typeof args.sectionIndex === "number" && args.sectionIndex >= 0 && Math.floor(args.sectionIndex) === args.sectionIndex)) return { ok: false, reason: "bad-args" }; '
    'if (args.scope === "document" && args.sectionIndex !== undefined) return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetSections !== "function") return { ok: false, reason: "document-unavailable" }; '
    'if (args.scope === "section") { '
    'var secs; try { secs = doc.GetSections(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!secs || args.sectionIndex >= secs.length) return { ok: false, reason: "section-index-out-of-range" }; '
    'var secRaw = eoNoteNumRawImplOf(secs[args.sectionIndex], ["Section", "Pr", "SectPr", "Internal"]); '
    'if (!secRaw) return { ok: false, reason: "internal-missing" }; '
    'return { ok: true, value: { footnote: eoNoteNumReadKind(secRaw, true, false), endnote: eoNoteNumReadKind(secRaw, false, false) } }; '
    '} '
    'var docRaw = eoNoteNumRawImplOf(doc, ["Document", "Internal", "LogicDocument"]); '
    'if (!docRaw) return { ok: false, reason: "internal-missing" }; '
    'return { ok: true, value: { footnote: eoNoteNumReadKind(docRaw, true, true), endnote: eoNoteNumReadKind(docRaw, false, true) } }; '
    '} '
)

READ_IMPL = (
    '"docx.notes.numbering.read/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "scope" && keys[i] !== "sectionIndex") return { ok: false, reason: "unsupported-property" }; } '
    'return eoNotesNumberingRead(args); '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /10 block
SUBS = [
    ('(GH #479 U11.2c-A, word /10)" }, ], };', '(GH #479 U11.2c-A, word /10)" }, ' + ENTRY + READ_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + 'var EO_BRIDGE_WRITES = { ' + IMPL),
    ('var EO_BRIDGE_CAPS = { ', READ_HELPER + 'var EO_BRIDGE_CAPS = { ' + READ_IMPL),
]
MARKERS = [
    '"docx.notes.numbering.write/v1": function', 'function eoNotesNumberingWrite(',
    '"docx.notes.numbering.read/v1": function', 'function eoNotesNumberingRead(',
]


def build_block():
    raw = V10B_FILE.read_bytes()
    if sha(raw) != V10B_FILE_SHA or len(raw) != V10B_FILE_SIZE:
        sys.exit(f"REFUSE: /10 block file sha {sha(raw)} / size {len(raw)} != pinned ({V10B_FILE_SHA} / {V10B_FILE_SIZE}); NO OUTPUT")
    v10b = raw.decode("utf-8").rstrip()
    t = v10b
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a GH #481 U2 marker already present in the /10 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v10b.encode("utf-8"), t.encode("utf-8")


def main():
    v10b, v10c = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v10c)
    atomic_write_bytes(HERE / "old.txt", v10b)
    atomic_write_bytes(HERE / "new.txt", v10c)
    print('{"v10b_block_sha": "%s", "v10b_block_size": %d, "v10c_block_sha": "%s", "v10c_block_size": %d}' % (sha(v10b), len(v10b), sha(v10c), len(v10c)))


if __name__ == "__main__":
    main()
