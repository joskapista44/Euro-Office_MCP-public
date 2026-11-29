#!/usr/bin/env python3
"""
GH #428 B2 -- OFFLINE build of the euro-office-bridge-word-v1 patchVersion /7 CANDIDATE on DS 9.3.5.

/7 = /6 + exactly ONE new capability:
  docx.document.protection.read/v1   (kind READ, mutation NO)

Measured behind it (B1b/B1c LIVE probes on prod, tracker card
an internal branch): the document's write-protection state lives
on the internal doc.Document.Settings.DocumentProtection object (not on ApiDocument, not on
doc.Document directly -- a public wrapper's "the internal object sits on a capitalised property"
convention, the SAME shape /3's section-variant capability already uses for ApiSection.Section). No
public ApiDocument wrapper exposes it.

REVISED after the review decision on this card: B1c measured the object's OWN `edit` (number) and `enforcement`
(boolean) FIELDS directly -- never asc_getEditType()/getEnforcement() method CALLS (those return
values were never recorded by either LIVE probe). This candidate reads exactly those two own fields,
nothing else -- no getter is ever invoked, so the earlier "only Get-prefixed getters, never Set" frame
was itself moot (there was no call to frame). And CRITICALLY, on the unprotected copy B1c measured the
object ITSELF as present with `edit: null, enforcement: null` -- a bare `if (!dp)` guard therefore
NEVER fires on an unprotected document, and `enforcement` being `null` (not a boolean) must NOT be
answered as `not-boolean` (that would fail-closed, in the single most common state: every unprotected
docx write would be refused). The corrected rule: `present = (enforcement === true)`; `enforcement ===
null` or `=== false` both answer `present: false` (edit/rawEdit are still reported, unaffected by
present); only a non-null, non-boolean enforcement is `not-boolean`.

The raw edit number's meaning was MEASURED, not guessed, across the four protection modes plus the
unprotected case:
  0 = comments | 1 = forms | 3 = readOnly | 4 = trackedChanges | unprotected = edit field is null
value 2 is NOT YET MEASURED -- it answers edit:'unknown' with rawEdit carrying the raw number, never a
guessed name. Hash/salt/algorithm/password-shaped fields on the same object are never read by this
capability at all (it reads exactly the two named own fields, nothing else) -- the SAME boundary the
card's own B1b/B1c probes already hold on the MCP side, enforced here independently on the Bridge side.

Deterministic: the /7 block is derived from the /6 candidate block (../rev6-candidate/bridge-block.js,
sha pinned) by THREE exact substitutions, each asserted once -- the SAME discipline build-rev6.py uses.

Usage:
  build-rev7.py                          -> writes bridge-block.js, old.txt, new.txt next to this file
  build-rev7.py --sdk <served /6 word sdk-all.js> [--out <file>]
                                         -> also writes manifest.json (whole-block replace, /6 output sha -> /7 sha)
This script never writes a Document Server file.
"""
import hashlib, json, sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V6_FILE = HERE.parent / "rev6-candidate" / "bridge-block.js"
V6_FILE_SHA = "f7f956420943efeac6048ecd8e70617a0f01719671b6f9477ea7ffa11d1117f3"

READ_ENTRY = (
    '{ id: "docx.document.protection.read/v1", version: 1, kind: "READ", format: "DOCX", mutation: "NO", '
    'semanticContract: "the document\'s own write-protection state, read once, no arguments: {present: '
    'boolean, edit: \'comments\'|\'forms\'|\'readOnly\'|\'trackedChanges\'|\'unknown\'|null, enforcement: '
    'boolean|null, rawEdit: number|null}. present is TRUE ONLY when enforcement===true; enforcement===null '
    '(the measured unprotected shape) or ===false both answer present:false, with edit/rawEdit reported '
    'unaffected -- present is never derived from edit/rawEdit alone. The source is the internal '
    'doc.Document.Settings.DocumentProtection object\'s own edit/enforcement FIELDS, read directly (no '
    'public ApiDocument wrapper exposes either, and no getter is ever called -- B1c measured the fields '
    'themselves, never a method return); rawEdit -> edit is a MEASURED mapping (0=comments, 1=forms, '
    '3=readOnly, 4=trackedChanges, null=null), any OTHER numeric value (incl. 2, not yet measured) '
    'answers edit:\'unknown\' with rawEdit carrying the raw number, never a silent guess. The object\'s '
    'own hash/salt/algorithm/password-related fields are never read by this capability -- it reads only '
    'the two named own fields, nothing else. Mutation=NO: a field read only, no method is ever invoked '
    '(not even a Get-prefixed one); reasons: document-unavailable, reader-missing, reader-threw, '
    'not-boolean (GH #428, word /7)" }, '
)

READ_IMPL = (
    '"docx.document.protection.read/v1": function (args) { '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || !doc.Document) return { ok: false, reason: "document-unavailable" }; '
    'var settings; try { settings = doc.Document.Settings; } catch (e) { settings = null; } '
    'var dp; try { dp = settings ? settings.DocumentProtection : null; } catch (e) { dp = null; } '
    'if (!dp) return { ok: true, value: { present: false, edit: null, enforcement: null, rawEdit: null } }; '
    'if (!("edit" in dp) || !("enforcement" in dp)) return { ok: false, reason: "reader-missing" }; '
    'var rawEdit, enforcement; '
    'try { rawEdit = dp.edit; enforcement = dp.enforcement; } catch (e) { return { ok: false, reason: "reader-threw" }; } '
    'if (enforcement !== null && typeof enforcement !== "boolean") return { ok: false, reason: "not-boolean" }; '
    'var edit = rawEdit === null ? null : rawEdit === 0 ? "comments" : rawEdit === 1 ? "forms" : rawEdit === 3 ? "readOnly" : rawEdit === 4 ? "trackedChanges" : "unknown"; '
    'return { ok: true, value: { present: enforcement === true, edit: edit, enforcement: enforcement, rawEdit: rawEdit } }; '
    '}, '
)

# (old, new) -- each `old` must occur EXACTLY once in the /6 block
SUBS = [
    ('patchVersion: "euro-office-bridge-word-v1/9.3.5.0/6"', 'patchVersion: "euro-office-bridge-word-v1/9.3.5.0/7"'),
    ('(GH #378 U2b-2, word /6)" }, ], };', '(GH #378 U2b-2, word /6)" }, ' + READ_ENTRY + '], };'),
    ('return { ok: true, value: { titlePage: tp, evenAndOdd: eo } }; }, };',
     'return { ok: true, value: { titlePage: tp, evenAndOdd: eo } }; }, ' + READ_IMPL + '};'),
]
MARKERS = ['"docx.document.protection.read/v1": function']


def sha(b):
    return hashlib.sha256(b).hexdigest()


def build_block():
    raw = V6_FILE.read_bytes()
    if sha(raw) != V6_FILE_SHA: sys.exit(f"REFUSE: /6 block file sha {sha(raw)} != pinned; NO OUTPUT")
    v6 = raw.decode("utf-8").rstrip()
    if not v6.endswith(","): sys.exit("REFUSE: /6 block file does not end with the separator comma; NO OUTPUT")
    v6 = v6[:-1]
    t = v6
    if any(t.count(m) for m in MARKERS): sys.exit("REFUSE: a /7 marker already in the /6 block; NO OUTPUT")
    for old, new in SUBS:
        n = t.count(old)
        if n != 1: sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    for m in MARKERS:
        if t.count(m) != 1: sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    return v6.encode("utf-8"), t.encode("utf-8")


def main():
    v6, v7 = build_block()
    out = {"v6_block_sha": sha(v6), "v6_block_size": len(v6), "v7_block_sha": sha(v7), "v7_block_size": len(v7)}
    sdk = None
    if "--sdk" in sys.argv:
        sdk = Path(sys.argv[sys.argv.index("--sdk") + 1]).read_bytes()
        text = sdk.decode("utf-8")
        old, new = v6.decode("utf-8"), v7.decode("utf-8")
        if text.count(old) != 1: sys.exit("REFUSE: /6 block not exactly once in the sdk input; NO OUTPUT")
        if any(text.count(m) for m in MARKERS): sys.exit("REFUSE: a /7 marker already present in the input; NO OUTPUT")
        patched = text.replace(old, new, 1).encode("utf-8")
        manifest_path = HERE / "manifest.json"
        manifest = {
            "format": "sdk-all.js", "name": "euro-office-bridge-word-v1", "runtime": "9.3.5.0", "target": "sdk-all.js",
            "original_sha256": sha(sdk), "patched_sha256": sha(patched),
            "original_size": len(sdk), "patched_size": len(patched),
            "_patched_sha256_NOTE": "computed by build-rev7.py from the SERVED /6 word sdk-all.js; CANDIDATE, NOT applied to any Document Server (DS_PATCH_APPLY=HOLD).",
        }
        manifest_path.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
        out["manifest_written"] = str(manifest_path)
        out_path = Path(sys.argv[sys.argv.index("--out") + 1]) if "--out" in sys.argv else (HERE / "sdk-all.patched.js")
        out_path.write_bytes(patched)
        out["patched_written"] = str(out_path)
    (HERE / "bridge-block.js").write_bytes(v7)
    (HERE / "old.txt").write_bytes(v6)
    (HERE / "new.txt").write_bytes(v7)
    print(json.dumps(out, indent=2))


if __name__ == "__main__":
    main()
