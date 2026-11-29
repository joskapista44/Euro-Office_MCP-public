#!/usr/bin/env python3
"""
GH #485 U3 Unit C (parent #467/#485, owner GO for development) -- OFFLINE build of the euro-office-bridge-word-v1
patchVersion /10 CANDIDATE on DS 9.3.5.

/10 = /9, with TWO new capabilities:
  docx.groupChild.image.resize.write/v1    (kind WRITE, mutation TARGETED)
  docx.groupChild.image.replace.write/v1   (kind WRITE, mutation TARGETED -- this unit's own
    follow-up, below; the review's own LIVE measurement decided it, see that section)

Scoped to resize ONLY in this revision's FIRST build (this unit's own card review): the companion
image-SWAP operation (docx.groupChild.image.replace.write) was NOT in that build. GH #485 U1's
own raw LIVE measurement (below) proved `child.blipFill.setRasterImageId(id)`
applied and survived a reopen, but the ONLY `id` ever tried was an EXISTING sibling group child's
own, already-bound raster id (a borrowed donor) -- never a genuinely NEW, freshly-uploaded image's
bytes. How to obtain a `setRasterImageId`-usable id FROM new bytes was a separate, NOT YET
MEASURED step at that time (the existing, non-group `replace_image` capability's own
`doc.ReplaceDrawing(old, Api.CreateImage(source, w, h), true)` is structurally inapplicable to a
group child -- there is no public top-level drawing object to pass as `old`, the SAME reasoning
Unit A's own design doc already named).

THIS BUILD'S OWN FOLLOW-UP MEASUREMENT (this unit's own card review, LIVE on prod DS /7, a
disposable copy, raw raster-id-production probe reusing the U1 group fixture): of the three named
candidate id-production mechanisms, `AddImageToLocalStorage` and `Api.ImageLoader` do not exist on
this engine build; `Api.CreateImage(source, w, h)` DOES exist, and its returned object's own raw
impl (`private_GetImpl()`, falling back to `.Drawing`, the SAME U1c fallback) carries the source
string itself, UNCHANGED, as `blipFill.RasterImageId` -- a MEASURED, usable `setRasterImageId`
value, confirmed by a forceSave + fresh reopen: the stored child's own media resolved to the NEW
image's own bytes (sha256-verified against the input), and the sibling group child stayed
untouched. The decision taken on that measurement (this unit's own card review): the swap
capability now joins this SAME /10 revision, never a separate DS revision, so it adds the second
capability below rather than opening a new patchVersion.

Measured behind THIS revision's RESIZE half (docs/evidence/gh485-u1-group-and-linked-image-20261120/
live-prod-ds7-u485f-group.json, LIVE run on prod DS /7, test/live/
docx-gh485-u1-group-shape-internal-write-probe.live.cjs, INTERNAL_ROUTE):
  - A group shape's child is reached the SAME way #375's own read-side fix already reads it:
    `paragraph.GetAllDrawingObjects()` -> the entry whose `GetClassType() === 'group'` ->
    `private_GetImpl()` (falling back to the `.Drawing` own property when the method itself
    produces nothing -- U1c's own LIVE finding, `ApiDrawing.prototype.private_GetImpl` is
    literally `function(){return this.Drawing}` on this build, so the fallback reads the IDENTICAL
    field the method would have read, never a different value) -> the raw object's own `.spTree`
    array -> `spTree[groupChildIndex]` is the target child. No public Builder path exists at all
    (`ApiGroup.prototype.*` is only `GetClassType`/`Ungroup`, source-read, Unit A's own design doc)
    -- this is why the capability needs the Bridge.
  - The child's own `spPr.xfrm.setExtX(mm)` / `.setExtY(mm)` (CXfrm's own PUBLIC setters, reached
    through the private object graph above) write the engine's OWN internal MILLIMETRE unit --
    MEASURED: `sizeWriteOk: true`, and the write SURVIVED a forceSave + fresh reopen
    (`INTERNAL_ROUTE_CHILD0_SIZE_WRITE: true`). EMU = mm * 36000 (the SAME conversion constant
    docx-images-read.cjs's own `mmToEmu` already uses, in the other direction, for
    `groupShapeImages`' own `cx`/`cy` fields) -- this capability divides the product-facing
    `widthEmu`/`heightEmu` by 36000 before calling the setters, so the product-facing contract
    stays EMU, the SAME unit every other image-sizing intent already uses.
  - The SIBLING group child (not targeted by this write) was read-only and stayed UNTOUCHED
    through the save/reopen cycle (`INTERNAL_ROUTE_SIBLING_CHILD1_UNCHANGED: true`) -- this
    revision's own handler therefore targets EXACTLY ONE spTree member, by index, and touches
    nothing else in the group.

The REPLACE half's own mechanism (above): `Api.CreateImage(args.source, w, h)` -> the returned
object's raw impl's `blipFill.RasterImageId` (MEASURED: this IS `args.source`, unchanged -- the
public `Api.CreateImage` source-read already showed `fillImage()` stores the passed `imageSrc`
verbatim as the new image's `RasterImageId`, and the LIVE round above confirmed the save step
resolves it) -> `targetChild.blipFill.setRasterImageId(thatId)`. The `w`/`h` passed to
`Api.CreateImage` are irrelevant to the id it produces (never applied to the group child, which
keeps its OWN existing size) -- passed as 1/1 EMU, the smallest valid value, never widthEmu/
heightEmu from the request (resize and replace are NOT combined in this revision: a request
naming widthEmu/heightEmu together with a replace is refused at the PRODUCT layer, before this
handler is ever reached -- image.cjs's own planReplace).

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE -- the resulting handler text is
source-derived from the U1/this-unit's own LIVE-confirmed raw-engine mechanics, reused here inside
the Bridge's own calling convention (args.text/args.ordinal/args.groupChildIndex/args.widthEmu/
args.heightEmu for resize, args.text/args.ordinal/args.groupChildIndex/args.source for replace --
the SAME shape every other write in this family already uses) for the FIRST time. A LIVE round on
the candidate (the same discipline every prior rev/rev-candidate in this directory used) is the
release-acceptance gate before any patchVersion bump actually ships -- this unit's own LIVE G0-G2
gates (docs/DS-9.3.5-WORD-BRIDGE10-GROUP-CHILD-IMAGE-WRITE-DESIGN.md) are that gate; the replace
half's own G0 check joins the SAME gate, before the /10 revision as a whole ships.

Deterministic: the /10 block is derived from the /9 candidate block (../rev9-candidate/
bridge-block.js, sha pinned) by THREE exact substitutions (patchVersion bump, manifest append,
helper+impl prepend -- now carrying BOTH capabilities' own entries), each asserted to occur
exactly once.

Usage:
  build-rev10.py                          -> writes bridge-block.js, old.txt, new.txt next to this file
  build-rev10.py --sdk <served /9 word sdk-all.js> [--out <file>]
                                         -> also writes manifest.json (whole-block replace, /9 output sha -> /10 sha)
This script never writes a Document Server file.
"""
import hashlib
import json
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V9_FILE = HERE.parent / "rev9-candidate" / "bridge-block.js"
V9_FILE_SHA = "2dbc9527ff78d80d92c53fd773695917a8a73fee1c8c973f223df1f4ee481ec6"
V9_FILE_SIZE = 50475


def atomic_write_bytes(path, data):
    """write_bytes() truncates in place -- a concurrent reader (another test file's own build
    script run, racing in a separate npm-test worker) can observe a partial/empty file mid-write.
    A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem: any reader
    sees either the old complete file or the new one, never a partial one. internal tracker (the
    SAME fix as build-rev10b.py's own atomic_write_bytes, applied here per a maintainer's own follow-up
    #ref: this script's bridge-block.js is the SAME kind of shared, concurrently-read target)."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


WRITE_REASONS = ("bad-args, document-unavailable, target-not-found, target-ambiguous, "
                  "group-not-found, group-child-index-out-of-range, group-child-not-reachable, "
                  "write-threw, write-not-observed")

WRITE_ENTRY = (
    '{ id: "docx.groupChild.image.resize.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one group-shape child image, resolved by { text, ordinal, groupChildIndex }: text is the '
    'exact text of the paragraph hosting the group (GetText, trailing CRLF stripped, the SAME exact-match '
    'convention every other text-anchored family already uses); ordinal (default 1) picks the ordinal-th GROUP '
    'drawing among those hosted by that paragraph, in document order (GetAllDrawingObjects filtered to '
    'classType===\\"group\\"); groupChildIndex picks the raw spTree member within that group (0-based -- the SAME '
    'ordinal read_images own groupShapeImages row reports for this session, never a text match: a group-shape '
    'child write has no single text of its own). The child is reached via private_GetImpl() (falling back to the '
    'raw .Drawing property when the method itself produces nothing, measured equivalent) -- there is no public '
    'Builder path on a group child at all (ApiGroup.prototype.* carries only GetClassType/Ungroup, source-read). '
    'Writes spPr.xfrm.setExtX/setExtY in the engine OWN internal millimetre unit (widthEmu/heightEmu divided by '
    '36000 before the call -- EMU = mm * 36000, the SAME constant docx-images-read.cjs own groupShapeImages row '
    'uses in the opposite direction). A post-write re-check reads getXfrmExtX/getXfrmExtY back and refuses '
    'write-not-observed unless both are within 0.01mm of the requested value. Does NOT resize or move any other '
    'spTree member of the SAME group. Scope: resize only -- the companion image-swap operation is a SEPARATE, '
    'not-yet-built capability (GH #485 U3, the U1 probe only measured a REPLACE using an existing sibling as '
    'donor, never a freshly uploaded image). reasons: ' + WRITE_REASONS +
    ' (GH #485 U3 Unit C, word /10)" }, '
)

HELPER = (
    'function eoGroupChildImageResize(args) { '
    'if (!args || typeof args !== "object" || typeof args.text !== "string" || args.text === "") return { ok: false, reason: "bad-args" }; '
    'var ordinal = args.ordinal === undefined ? 1 : args.ordinal; '
    'if (typeof ordinal !== "number" || ordinal !== Math.floor(ordinal) || ordinal < 1) return { ok: false, reason: "bad-args" }; '
    'if (typeof args.groupChildIndex !== "number" || args.groupChildIndex !== Math.floor(args.groupChildIndex) || args.groupChildIndex < 0) return { ok: false, reason: "bad-args" }; '
    'if (typeof args.widthEmu !== "number" || args.widthEmu !== Math.floor(args.widthEmu) || args.widthEmu < 1) return { ok: false, reason: "bad-args" }; '
    'if (typeof args.heightEmu !== "number" || args.heightEmu !== Math.floor(args.heightEmu) || args.heightEmu < 1) return { ok: false, reason: "bad-args" }; '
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
    'var objs; try { objs = para.GetAllDrawingObjects() || []; } catch (e) { return { ok: false, reason: "group-not-found" }; } '
    'var groups = []; '
    'for (var gi = 0; gi < objs.length; gi += 1) { var cls = null; try { cls = objs[gi].GetClassType(); } catch (e) { cls = null; } if (cls === "group") groups.push(objs[gi]); } '
    'var group = groups[ordinal - 1]; '
    'if (!group) return { ok: false, reason: "group-not-found" }; '
    'var groupRaw = null; '
    'try { groupRaw = typeof group.private_GetImpl === "function" ? group.private_GetImpl() : null; } catch (e) { groupRaw = null; } '
    'if (!groupRaw && group && typeof group === "object" && "Drawing" in group) groupRaw = group.Drawing || null; '
    'if (!groupRaw) return { ok: false, reason: "group-child-not-reachable" }; '
    'var spTree = Array.isArray(groupRaw.spTree) ? groupRaw.spTree : null; '
    'if (!spTree) return { ok: false, reason: "group-child-not-reachable" }; '
    'if (args.groupChildIndex >= spTree.length) return { ok: false, reason: "group-child-index-out-of-range" }; '
    'var target = spTree[args.groupChildIndex]; '
    'if (!target || !target.spPr || !target.spPr.xfrm || typeof target.spPr.xfrm.setExtX !== "function" || typeof target.spPr.xfrm.setExtY !== "function") return { ok: false, reason: "group-child-not-reachable" }; '
    'var widthMm = args.widthEmu / 36000; var heightMm = args.heightEmu / 36000; '
    'try { target.spPr.xfrm.setExtX(widthMm); target.spPr.xfrm.setExtY(heightMm); } '
    'catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'var afterX = null, afterY = null; '
    'try { afterX = typeof target.getXfrmExtX === "function" ? target.getXfrmExtX() : null; } catch (e) { afterX = null; } '
    'try { afterY = typeof target.getXfrmExtY === "function" ? target.getXfrmExtY() : null; } catch (e) { afterY = null; } '
    'if (typeof afterX !== "number" || typeof afterY !== "number" || Math.abs(afterX - widthMm) > 0.01 || Math.abs(afterY - heightMm) > 0.01) return { ok: false, reason: "write-not-observed" }; '
    'return { ok: true, value: { applied: ["group-child-resized"] } }; '
    '} '
)

WRITE_IMPL = (
    '"docx.groupChild.image.resize.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "text" && keys[i] !== "ordinal" && keys[i] !== "groupChildIndex" && keys[i] !== "widthEmu" && keys[i] !== "heightEmu") return { ok: false, reason: "unsupported-property" }; } '
    'var r = eoGroupChildImageResize(args); if (!r.ok) return r; return { ok: true, value: r.value }; '
    '}, '
)

REPLACE_WRITE_REASONS = ("bad-args, document-unavailable, target-not-found, target-ambiguous, "
                          "group-not-found, group-child-index-out-of-range, group-child-not-reachable, "
                          "source-unresolvable, write-threw, write-not-observed")

REPLACE_WRITE_ENTRY = (
    '{ id: "docx.groupChild.image.replace.write/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one group-shape child image\\u0027s own media, resolved by { text, ordinal, groupChildIndex } '
    '(the SAME addressing as docx.groupChild.image.resize.write/v1, measured equivalent); source is a '
    'data:image/(png|jpeg);base64,... URI of the REPLACEMENT image\\u0027s own bytes. The new raster id is produced '
    'by Api.CreateImage(source, 1, 1) -- its returned object\\u0027s raw impl (private_GetImpl(), falling back to '
    'the raw .Drawing property, the SAME private_GetImpl fallback the resize capability above already uses) '
    'carries `source` itself as blipFill.RasterImageId (MEASURED: Api.CreateImage source-read shows this is a '
    'verbatim store, never a derived value) -- then targetChild.blipFill.setRasterImageId(thatId). A post-write '
    're-check reads blipFill.RasterImageId back and refuses write-not-observed unless it equals the produced id. '
    'Does NOT resize the targeted child or touch any other spTree member of the SAME group -- a request naming '
    'widthEmu/heightEmu together with a replace is refused at the product layer, never reaching this handler. '
    'reasons: ' + REPLACE_WRITE_REASONS +
    ' (GH #485 U3 Unit C follow-up, word /10)" }, '
)

REPLACE_HELPER = (
    'function eoGroupChildImageReplace(args) { '
    'if (!args || typeof args !== "object" || typeof args.text !== "string" || args.text === "") return { ok: false, reason: "bad-args" }; '
    'var ordinal = args.ordinal === undefined ? 1 : args.ordinal; '
    'if (typeof ordinal !== "number" || ordinal !== Math.floor(ordinal) || ordinal < 1) return { ok: false, reason: "bad-args" }; '
    'if (typeof args.groupChildIndex !== "number" || args.groupChildIndex !== Math.floor(args.groupChildIndex) || args.groupChildIndex < 0) return { ok: false, reason: "bad-args" }; '
    'if (typeof args.source !== "string" || args.source === "") return { ok: false, reason: "bad-args" }; '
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
    'var objs; try { objs = para.GetAllDrawingObjects() || []; } catch (e) { return { ok: false, reason: "group-not-found" }; } '
    'var groups = []; '
    'for (var gi = 0; gi < objs.length; gi += 1) { var cls = null; try { cls = objs[gi].GetClassType(); } catch (e) { cls = null; } if (cls === "group") groups.push(objs[gi]); } '
    'var group = groups[ordinal - 1]; '
    'if (!group) return { ok: false, reason: "group-not-found" }; '
    'var groupRaw = null; '
    'try { groupRaw = typeof group.private_GetImpl === "function" ? group.private_GetImpl() : null; } catch (e) { groupRaw = null; } '
    'if (!groupRaw && group && typeof group === "object" && "Drawing" in group) groupRaw = group.Drawing || null; '
    'if (!groupRaw) return { ok: false, reason: "group-child-not-reachable" }; '
    'var spTree = Array.isArray(groupRaw.spTree) ? groupRaw.spTree : null; '
    'if (!spTree) return { ok: false, reason: "group-child-not-reachable" }; '
    'if (args.groupChildIndex >= spTree.length) return { ok: false, reason: "group-child-index-out-of-range" }; '
    'var target = spTree[args.groupChildIndex]; '
    'if (!target || !target.blipFill || typeof target.blipFill.setRasterImageId !== "function") return { ok: false, reason: "group-child-not-reachable" }; '
    'var apiImage; try { apiImage = Api.CreateImage(args.source, 1, 1); } catch (e) { return { ok: false, reason: "source-unresolvable", error: String(e).slice(0, 200) }; } '
    'var rawImage = null; '
    'try { rawImage = apiImage && typeof apiImage.private_GetImpl === "function" ? apiImage.private_GetImpl() : null; } catch (e) { rawImage = null; } '
    'if (!rawImage && apiImage && typeof apiImage === "object" && "Drawing" in apiImage) rawImage = apiImage.Drawing || null; '
    'if (!rawImage || !rawImage.blipFill || typeof rawImage.blipFill.RasterImageId !== "string" || rawImage.blipFill.RasterImageId === "") return { ok: false, reason: "source-unresolvable" }; '
    'var newRasterId = rawImage.blipFill.RasterImageId; '
    'try { target.blipFill.setRasterImageId(newRasterId); } '
    'catch (e) { return { ok: false, reason: "write-threw", error: String(e).slice(0, 200) }; } '
    'var afterId = null; '
    'try { afterId = target.blipFill.RasterImageId; } catch (e) { afterId = null; } '
    'if (afterId !== newRasterId) return { ok: false, reason: "write-not-observed" }; '
    'return { ok: true, value: { applied: ["group-child-replaced"] } }; '
    '} '
)

REPLACE_WRITE_IMPL = (
    '"docx.groupChild.image.replace.write/v1": function (args) { '
    'var keys = args && typeof args === "object" ? Object.keys(args) : []; '
    'for (var i = 0; i < keys.length; i += 1) { if (keys[i] !== "text" && keys[i] !== "ordinal" && keys[i] !== "groupChildIndex" && keys[i] !== "source") return { ok: false, reason: "unsupported-property" }; } '
    'var r = eoGroupChildImageReplace(args); if (!r.ok) return r; return { ok: true, value: r.value }; '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /9 block
SUBS = [
    ('patchVersion: "euro-office-bridge-word-v1/9.3.5.0/9"', 'patchVersion: "euro-office-bridge-word-v1/9.3.5.0/10"'),
    ('(GH #470, word /8)" }, ], };', '(GH #470, word /8)" }, ' + WRITE_ENTRY + REPLACE_WRITE_ENTRY + '], };'),
    ('var EO_BRIDGE_WRITES = { ', HELPER + REPLACE_HELPER + 'var EO_BRIDGE_WRITES = { ' + WRITE_IMPL + REPLACE_WRITE_IMPL),
]
MARKERS = ['"docx.groupChild.image.resize.write/v1": function', 'function eoGroupChildImageResize(',
           '"docx.groupChild.image.replace.write/v1": function', 'function eoGroupChildImageReplace(']


def build_block():
    raw = V9_FILE.read_bytes()
    if sha(raw) != V9_FILE_SHA or len(raw) != V9_FILE_SIZE:
        sys.exit(f"REFUSE: /9 block file sha {sha(raw)} / size {len(raw)} != pinned ({V9_FILE_SHA} / {V9_FILE_SIZE}); NO OUTPUT")
    v9 = raw.decode("utf-8").rstrip()
    t = v9
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a /10 marker already present in the /9 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v9.encode("utf-8"), t.encode("utf-8")


def main():
    v9, v10 = build_block()
    out = {"v9_block_sha": sha(v9), "v9_block_size": len(v9), "v10_block_sha": sha(v10), "v10_block_size": len(v10)}
    sdk = None
    if "--sdk" in sys.argv:
        sdk = Path(sys.argv[sys.argv.index("--sdk") + 1]).read_bytes()
        text = sdk.decode("utf-8")
        old, new = v9.decode("utf-8"), v10.decode("utf-8")
        if text.count(old) != 1:
            sys.exit("REFUSE: /9 block not exactly once in the sdk input; NO OUTPUT")
        if any(text.count(m) for m in MARKERS):
            sys.exit("REFUSE: a /10 marker already present in the input; NO OUTPUT")
        patched = text.replace(old, new, 1).encode("utf-8")
        manifest_path = HERE / "manifest.json"
        manifest = {
            "format": "sdk-all.js", "name": "euro-office-bridge-word-v1", "runtime": "9.3.5.0", "target": "sdk-all.js",
            "original_sha256": sha(sdk), "patched_sha256": sha(patched),
            "original_size": len(sdk), "patched_size": len(patched),
            "_patched_sha256_NOTE": "computed by build-rev10.py from the SERVED /9 word sdk-all.js; CANDIDATE, NOT applied to any Document Server (DS_PATCH_APPLY=HOLD).",
        }
        manifest_path.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
        out["manifest_written"] = str(manifest_path)
        out_path = Path(sys.argv[sys.argv.index("--out") + 1]) if "--out" in sys.argv else (HERE / "sdk-all.patched.js")
        atomic_write_bytes(out_path, patched)
        out["patched_written"] = str(out_path)
    atomic_write_bytes(HERE / "bridge-block.js", v10)
    atomic_write_bytes(HERE / "old.txt", v9)
    atomic_write_bytes(HERE / "new.txt", v10)
    print(json.dumps(out, indent=2))


if __name__ == "__main__":
    main()
