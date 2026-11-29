#!/usr/bin/env python3
"""
GH #470 (Track Changes 3/10, card comment #ref, a maintainer's decision) -- OFFLINE build of the
euro-office-bridge-word-v1 patchVersion /8 CANDIDATE on DS 9.3.5.

/8 = /7 + exactly ONE new capability:
  docx.revision.single.write/v1   (kind WRITE, mutation TARGETED)

Covers BOTH the individual accept (#470) and the individual reject (#471) of ONE tracked change,
selected by an `action` field -- a maintainer's own decision (card comment #ref, point 3): "A Bridge-
kepesseg fedje az EGYEDI accept ES reject-et is ... egy kepessegazonositoval". #471's own product
wiring (families/track-changes-reject.cjs or similar) is a SEPARATE card and reuses this SAME
capability; this patch only wires accept_change's own family onto it.

Measured behind it (GH #394 U1's own LIVE finding, already landed, NOT re-derived here;
docs/evidence/gh394-accept-reject-20261110/live-pass-bulk-and-single-change.json;
test/live/docx-gh394-accept-reject-boundary-probe.live.cjs): ApiDocument's public surface has
exactly five revision methods (SetTrackRevisions, SetAssistantTrackRevisions, IsTrackRevisions,
AcceptAllRevisionChanges, RejectAllRevisionChanges) -- none singular. The per-individual-change
path (CDocument.prototype.AcceptRevisionChange(oChange)/RejectRevisionChange(oChange)) is reachable
only through ApiDocument's own `.Document` property, the SAME property ApiDocument.prototype.
GetReviewReport() itself uses internally (`this.Document.Api.asc_GetTrackRevisionsReportByAuthors()`)
-- an undocumented path, not a hidden/forbidden one, and still a Bridge-only call for the same
reason the rev6 remove_link candidate needed one (internal call runs only inside it).

HOW A SPECIFIC CHANGE IS LOCATED, MEASURED NOT GUESSED (the probe's own `individualRoundBody`):
`doc.GetReviewReport()` returns the SANITIZED per-author report (the same shape docx-driver.cjs's
own GetReviewReport().ToJSON() walk reads into `allChanges`); `doc.Document.Api.
asc_GetTrackRevisionsReportByAuthors()` returns the RAW per-author report, and per the probe's own
comment, the raw list is "the same per-author array order as the sanitized one, built from it by a
single forward push() loop in GetReviewReport's own source" -- i.e. index i in the sanitized
author's array names the SAME change as index i in the raw author's array, within one script
execution. This capability therefore locates the target by re-deriving the SAME uniqueness #469's
read side already establishes (Type + Value + Date + ReviewedElement + author, matched against the
sanitized list), takes the matching index, and reads `oChange` from the RAW list at that same
index -- never by parsing the MCP-side opaque identifier (which this capability never receives;
the caller sends the underlying fields instead, the same "an identifier is never parsed back into
its parts" rule inventory.cjs's own derivedChangeIdentifier states).

NAMED SCOPE, NOT WIDENED BY THIS PATCH: the four capabilities already behind /5-/7
(numberingRemoveBridge/sectionVariant/styleNextLinkBridge/listScopeBridge, plus hyperlinkRemoveBridge
and documentProtectionBridge) are untouched -- this candidate's own runtime-acceptance list
(DOCX_GH470_BRIDGE_WRITE_RUNTIME_ENTRIES) covers ONLY this new capability on /8; widening the
earlier five onto /8 is its own byte-identity warrant (the SAME kind of review step GH #378's own
/6->/7 widening used), not assumed here even though the substitution approach below guarantees
every earlier handler is byte-identical by construction.

Deterministic: the /8 block is derived from the /7 candidate block (../rev7-candidate/bridge-block.js,
sha pinned) by THREE exact substitutions, each asserted once -- the SAME discipline build-rev6.py/
build-rev7.py use.

Usage:
  build-rev8.py                          -> writes bridge-block.js, old.txt, new.txt next to this file
  build-rev8.py --sdk <served /7 word sdk-all.js> [--out <file>]
                                         -> also writes manifest.json (whole-block replace, /7 output sha -> /8 sha)
This script never writes a Document Server file.
"""
import hashlib, json, sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V7_FILE = HERE.parent / "rev7-candidate" / "bridge-block.js"
V7_FILE_SHA = "901b1a541baac24124bf866dc6ebbf57b589cd98585bf809f0b44aaf5f4ffa24"

WRITE_REASONS = ("bad-args, document-unavailable, internal-missing, target-not-found, "
                  "target-ambiguous, accept-threw, reject-threw, write-not-observed")

WRITE_ENTRY = (
    '{ id: "docx.revision.single.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "accepts or rejects EXACTLY ONE pending tracked change (action: \'accept\'|\'reject\'), '
    'identified by the SAME fields GH #469\'s read_tracked_changes derives its own identifier from -- '
    'author (string), type (\'TextAdd\'|\'TextRem\'), value (string, the change\'s own Value), and '
    'optionally date / reviewedElement (matched as strings when given, widening to any value on that '
    'field when omitted) -- never the derived identifier string itself, which this capability does not '
    'receive and never parses. The target is located by re-deriving uniqueness directly against the '
    'live document: doc.GetReviewReport()[author] (sanitized, index-aligned) is filtered to entries '
    'matching every given field; EXACTLY one match is required, by its OWN index, in '
    'doc.Document.Api.asc_GetTrackRevisionsReportByAuthors()[author] (the RAW, SAME-index-aligned list '
    '-- GH #394 U1\'s own measured finding: the raw list is built from the sanitized one by a single '
    'forward push() loop, so index i names the same change in both, within one script execution). Zero '
    'matches refuses target-not-found (with the per-field CUMULATIVE candidate count after author/'
    'type/value/date/reviewedElement, in that order, counts only -- never the field\'s own value); '
    'more than one refuses target-ambiguous -- never guessed. The '
    'resolved raw change object is passed to the internal doc.Document.AcceptRevisionChange(oChange) or '
    'doc.Document.RejectRevisionChange(oChange) (CDocument.prototype, reachable only via '
    'ApiDocument.Document, the SAME internal property GetReviewReport\'s own ToJSON walk uses -- no '
    'public ApiDocument-level wrapper exists for either, GH #394 U1, already measured). A post-write '
    're-check of the SAME sanitized report confirms no matching entry remains before reporting success; '
    'reasons: ' + WRITE_REASONS + ' (GH #470, word /8)" }, '
)

# GH #470 v7 fix (zero LIVE finding on the the production host rev8-candidate, card comment #ref): a lone
# {ok:false,reason:"target-not-found"} gave no way to tell WHICH field narrowed the candidate
# set to zero -- findMatches now returns the CUMULATIVE count surviving after each successive
# field filter (never the field's own value/content), applied in the same order the match itself
# checks them, so a caller can see e.g. "3 entries for this author, 1 after type, 0 after value"
# without the response naming any entry's own text.
HELPER = (
    'function eoRevisionSingleWrite(args) { '
    'if (!args || typeof args !== "object") return { ok: false, reason: "bad-args" }; '
    'if (args.action !== "accept" && args.action !== "reject") return { ok: false, reason: "bad-args" }; '
    'if (typeof args.author !== "string" || args.author === "") return { ok: false, reason: "bad-args" }; '
    'if (args.type !== "TextAdd" && args.type !== "TextRem") return { ok: false, reason: "bad-args" }; '
    'if (typeof args.value !== "string") return { ok: false, reason: "bad-args" }; '
    'if (args.date !== undefined && args.date !== null && typeof args.date !== "string" && typeof args.date !== "number") return { ok: false, reason: "bad-args" }; '
    'if (args.reviewedElement !== undefined && args.reviewedElement !== null && typeof args.reviewedElement !== "string" && typeof args.reviewedElement !== "number") return { ok: false, reason: "bad-args" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetReviewReport !== "function" || !doc.Document || !doc.Document.Api || typeof doc.Document.Api.asc_GetTrackRevisionsReportByAuthors !== "function") return { ok: false, reason: "document-unavailable" }; '
    'function findMatches(report) { '
    'var list = report && report[args.author]; '
    'if (!Array.isArray(list)) return null; '
    'var step = []; '
    'for (var i = 0; i < list.length; i += 1) { if (list[i]) step.push(i); } '
    'var counts = { author: step.length }; '
    'step = step.filter(function (i) { return list[i].Type === args.type; }); '
    'counts.type = step.length; '
    'step = step.filter(function (i) { return list[i].Value === args.value; }); '
    'counts.value = step.length; '
    'if (args.date !== undefined && args.date !== null) { '
    'step = step.filter(function (i) { return String(list[i].Date) === String(args.date); }); '
    'counts.date = step.length; } '
    'if (args.reviewedElement !== undefined && args.reviewedElement !== null) { '
    'step = step.filter(function (i) { return String(list[i].ReviewedElement) === String(args.reviewedElement); }); '
    'counts.reviewedElement = step.length; } '
    'return { indices: step, counts: counts }; '
    '} '
    'var sanitized; try { sanitized = doc.GetReviewReport(); } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'var found = findMatches(sanitized); '
    'if (found === null) return { ok: false, reason: "internal-missing" }; '
    'if (found.indices.length === 0) return { ok: false, reason: "target-not-found", counts: found.counts }; '
    'if (found.indices.length > 1) return { ok: false, reason: "target-ambiguous", count: found.indices.length }; '
    'var hits = found.indices; '
    'var raw; try { raw = doc.Document.Api.asc_GetTrackRevisionsReportByAuthors(); } catch (e) { return { ok: false, reason: "internal-missing" }; } '
    'var rawList = raw && raw[args.author]; '
    'if (!Array.isArray(rawList) || rawList.length !== sanitized[args.author].length) return { ok: false, reason: "internal-missing" }; '
    'var oChange = rawList[hits[0]]; '
    'if (!oChange || typeof oChange.IsValid !== "function" || !oChange.IsValid()) return { ok: false, reason: "internal-missing" }; '
    'var method = args.action === "accept" ? "AcceptRevisionChange" : "RejectRevisionChange"; '
    'if (typeof doc.Document[method] !== "function") return { ok: false, reason: "internal-missing" }; '
    'try { doc.Document[method](oChange); } '
    'catch (e) { return { ok: false, reason: (args.action === "accept" ? "accept-threw" : "reject-threw"), error: String(e).slice(0, 200) }; } '
    'var after; try { after = doc.GetReviewReport(); } catch (e) { return { ok: false, reason: "write-not-observed" }; } '
    'var afterFound = findMatches(after); '
    'if (afterFound === null || afterFound.indices.length !== 0) return { ok: false, reason: "write-not-observed" }; '
    'return { ok: true, value: { applied: [args.action + "-revision-change"] } }; '
    '} '
)

WRITE_IMPL = (
    '"docx.revision.single.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'var ALLOWED = ["action", "author", "type", "value", "date", "reviewedElement"]; '
    'for (var i = 0; i < keys.length; i += 1) { if (ALLOWED.indexOf(keys[i]) === -1) return { ok: false, reason: "unsupported-property" }; } '
    'var r = eoRevisionSingleWrite(args); if (!r.ok) return r; return { ok: true, value: r.value }; '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /7 block
SUBS = [
    ('patchVersion: "euro-office-bridge-word-v1/9.3.5.0/7"', 'patchVersion: "euro-office-bridge-word-v1/9.3.5.0/8"'),
    ('(GH #428, word /7)" }, ], };', '(GH #428, word /7)" }, ' + WRITE_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + 'var EO_BRIDGE_WRITES = { ' + WRITE_IMPL),
]
MARKERS = ['"docx.revision.single.write/v1": function', 'function eoRevisionSingleWrite(']


def sha(b):
    return hashlib.sha256(b).hexdigest()


def build_block():
    raw = V7_FILE.read_bytes()
    if sha(raw) != V7_FILE_SHA: sys.exit(f"REFUSE: /7 block file sha {sha(raw)} != pinned; NO OUTPUT")
    # unlike build-rev6.py's /5 input, the /7 candidate block does NOT end with a trailing
    # separator comma (build-rev7.py's own output strips it) -- nothing to strip here.
    v7 = raw.decode("utf-8").rstrip()
    t = v7
    if any(t.count(m) for m in MARKERS): sys.exit("REFUSE: a /8 marker already in the /7 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1: sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    for m in MARKERS:
        if t.count(m) != 1: sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v7.encode("utf-8"), t.encode("utf-8")


def main():
    v7, v8 = build_block()
    out = {"v7_block_sha": sha(v7), "v7_block_size": len(v7), "v8_block_sha": sha(v8), "v8_block_size": len(v8)}
    sdk = None
    if "--sdk" in sys.argv:
        sdk = Path(sys.argv[sys.argv.index("--sdk") + 1]).read_bytes()
        text = sdk.decode("utf-8")
        old, new = v7.decode("utf-8"), v8.decode("utf-8")
        if text.count(old) != 1: sys.exit("REFUSE: /7 block not exactly once in the sdk input; NO OUTPUT")
        if any(text.count(m) for m in MARKERS): sys.exit("REFUSE: a /8 marker already present in the input; NO OUTPUT")
        patched = text.replace(old, new, 1).encode("utf-8")
        manifest_path = HERE / "manifest.json"
        manifest = {
            "format": "sdk-all.js", "name": "euro-office-bridge-word-v1", "runtime": "9.3.5.0", "target": "sdk-all.js",
            "original_sha256": sha(sdk), "patched_sha256": sha(patched),
            "original_size": len(sdk), "patched_size": len(patched),
            "_patched_sha256_NOTE": "computed by build-rev8.py from the SERVED /7 word sdk-all.js; CANDIDATE, NOT applied to any Document Server (DS_PATCH_APPLY=HOLD).",
        }
        manifest_path.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
        out["manifest_written"] = str(manifest_path)
        out_path = Path(sys.argv[sys.argv.index("--out") + 1]) if "--out" in sys.argv else (HERE / "sdk-all.patched.js")
        out_path.write_bytes(patched)
        out["patched_written"] = str(out_path)
    (HERE / "bridge-block.js").write_bytes(v8)
    (HERE / "old.txt").write_bytes(v7)
    (HERE / "new.txt").write_bytes(v8)
    print(json.dumps(out, indent=2))


if __name__ == "__main__":
    main()
