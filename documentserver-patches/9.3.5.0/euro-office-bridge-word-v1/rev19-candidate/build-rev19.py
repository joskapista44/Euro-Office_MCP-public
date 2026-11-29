#!/usr/bin/env python3
"""
Bridge /19, built in one deterministic pass over the /18 block, THREE changes (GH #507 U19 + GH #508):
  1. NEW capability docx.style.nextLink.clear/v1 -- clears one style's next / linked style (GH #507; write/v1's own
     semantics are UNCHANGED, clearing was never offered there -- the handler's first check on a null/empty target is
     "bad-args", no clear code path exists, byte-identical since rev4). Args {style, field} ONLY, no target: 'next' is
     cleared on the named style alone; 'link' clears BOTH sides of the pair, the partner resolved by its internal id
     via doc.GetAllStyles() (never a caller-supplied name -- the GH #507 U19 LIVE probe measured the engine accepts
     and stores a non-existent id as a dangling next/link reference, so the handler never trusts a name it was not
     given; it refuses target-not-found if the partner cannot be enumerated).
  2. FIX eoListMembers() (serves docx.numbering.listMembers.read/v1 AND is the first step of
     docx.numbering.listDetach.write/v1's own target resolution) and the SEPARATE, byte-identical-until-now inline
     search in docx.paragraph.numbering.remove/v1: both identified a target paragraph with
     `doc.Search(text).filter(r => r.GetText() === text)` -- a RANGE match, so a text that is a PREFIX of another
     paragraph's text (e.g. "Item 1" is a prefix of "Item 10", "2" of "2.1") produces a SECOND range whose own text
     equals the shorter target, making an unambiguous paragraph look target-ambiguous (GH #508). The SAME fix
     docx-driver.cjs's own GH #506 commit (ref) already applied client-side for the list-members OBSERVATION
     path: match the hit's OWN PARAGRAPH's full text (trailing line break stripped) against the target, and
     deduplicate hits per paragraph -- never per range. This unit applies the identical fix inside the two Bridge
     handlers that run the SAME stale pattern server-side.
  3. patchVersion /18 -> /19.

THIS BUILD SCRIPT HAS NOT BEEN RUN AGAINST A REAL DS ENGINE with this handler. The LIVE round on a disposable test
instance is the acceptance gate.

Usage:
  build-rev19.py        -> writes bridge-block.js, old.txt, new.txt next to this file
This script never writes a Document Server file.
"""
import hashlib
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
V18_FILE = HERE.parent / "rev18-candidate" / "bridge-block.js"
V18_FILE_SHA = "3e6234fa61a591b063c506941c8c6a2a017658c4bc68376518a6d81c1d331f2c"
V18_FILE_SIZE = 182504


def atomic_write_bytes(path, data):
    """A temp file in the SAME directory + os.replace() is atomic on a POSIX filesystem -- the SAME
    fix every prior build-revN.py in this tree already carries, reused verbatim."""
    tmp = path.with_name(path.name + f".tmp-{os.getpid()}")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def sha(b):
    return hashlib.sha256(b).hexdigest()


CLEAR_REASONS = "bad-args, unsupported-property, unsupported-field, document-unavailable, style-not-found, internal-missing, getter-threw, no-change, target-not-found, already-linked-elsewhere, clear-threw, clear-not-observed"

CLEAR_ENTRY = (
    '{ id: "docx.style.nextLink.clear/v1", version: 1, kind: "WRITE", format: "DOCX", mutation: "TARGETED", '
    'semanticContract: "one style per call: {style: its exact name, field: next|link}; clears the field the editor '
    'internal setters Set_Next / Set_Link write (no public clear/unset exists on either). next: cleared on the named '
    'style alone (one-directional, no reciprocal field). link: BOTH sides of the pair are cleared -- the partner is '
    'resolved by the CURRENT internal id doc.GetAllStyles() enumerates, never a caller-supplied name (the engine also '
    'stores a non-existent id as a dangling reference -- GH #507 U19 LIVE probe -- so a partner '
    'that cannot be enumerated is refused, never guessed); a value already null is no-change, never a silent success. '
    'The result is an operation receipt {applied:[next-cleared|link-cleared], before:{value}} and NOT a verification '
    '-- the caller verifies with a fresh read. Named refusals: ' + CLEAR_REASONS + ' (GH #507 U19, word /19)" }, '
)

CLEAR_HELPER = (
    'function eoStyleNextLinkClear(args) { '
    'if (!args || typeof args !== "object" || typeof args.style !== "string" || args.style === "") return { ok: false, reason: "bad-args" }; '
    'var keys = Object.keys(args); for (var ck = 0; ck < keys.length; ck += 1) { if (keys[ck] !== "style" && keys[ck] !== "field") return { ok: false, reason: "unsupported-property" }; } '
    'if (args.field !== "next" && args.field !== "link") return { ok: false, reason: "unsupported-field" }; '
    'var doc; try { doc = Api.GetDocument(); } catch (e) { return { ok: false, reason: "document-unavailable" }; } '
    'if (!doc || typeof doc.GetStyle !== "function") return { ok: false, reason: "document-unavailable" }; '
    'function byName(name) { var st; try { st = doc.GetStyle(name); } catch (e) { return null; } if (!st || typeof st.GetName !== "function") return null; var nm; try { nm = st.GetName(); } catch (e) { return null; } return nm === name ? st : null; } '
    'var s = byName(args.style); if (!s) return { ok: false, reason: "style-not-found" }; '
    'var si = s.Style; '
    'var setter = args.field === "next" ? "Set_Next" : "Set_Link", getter = args.field === "next" ? "Get_Next" : "Get_Link"; '
    'if (!si || typeof si.GetId !== "function" || typeof si[setter] !== "function" || typeof si[getter] !== "function") return { ok: false, reason: "internal-missing" }; '
    'function val(v) { return v === undefined || v === null || v === "" ? null : String(v); } '
    'var sid, before; '
    'try { sid = String(si.GetId()); before = val(si[getter]()); } catch (e) { return { ok: false, reason: "getter-threw" }; } '
    'if (before === null) return { ok: false, reason: "no-change", before: { value: before } }; '
    'var ti = null; '
    'if (args.field === "link") { '
    'if (typeof doc.GetAllStyles !== "function") return { ok: false, reason: "internal-missing", before: { value: before } }; '
    'var all; try { all = doc.GetAllStyles() || []; } catch (e) { return { ok: false, reason: "getter-threw", before: { value: before } }; } '
    'for (var j = 0; j < all.length; j += 1) { '
    'var cand = all[j] && all[j].Style; '
    'if (cand && typeof cand.GetId === "function") { var cid; try { cid = String(cand.GetId()); } catch (e2) { continue; } if (cid === before) { ti = cand; break; } } '
    '} '
    'if (!ti || typeof ti.Get_Link !== "function" || typeof ti.Set_Link !== "function") return { ok: false, reason: "target-not-found", before: { value: before } }; '
    'var tBefore; try { tBefore = val(ti.Get_Link()); } catch (e) { return { ok: false, reason: "getter-threw", before: { value: before } }; } '
    'if (tBefore !== sid) return { ok: false, reason: "already-linked-elsewhere", before: { value: before, targetValue: tBefore } }; '
    '} '
    'try { si[setter](null); if (ti) ti.Set_Link(null); } catch (e) { return { ok: false, reason: "clear-threw", error: String(e).slice(0, 200), before: { value: before } }; } '
    'var after, tAfter = null; '
    'try { after = val(si[getter]()); if (ti) tAfter = val(ti.Get_Link()); } catch (e) { return { ok: false, reason: "clear-not-observed", before: { value: before } }; } '
    'if (after !== null || (ti && tAfter !== null)) return { ok: false, reason: "clear-not-observed", before: { value: before } }; '
    'return { ok: true, value: { applied: [args.field === "next" ? "next-cleared" : "link-cleared"], before: { value: before } } }; '
    '} '
)

CLEAR_IMPL = (
    '"docx.style.nextLink.clear/v1": function (args) { return eoStyleNextLinkClear(args); }, '
)

# GH #508: the OLD range-match-and-filter block, byte-identical in BOTH eoListMembers() and docx.paragraph.numbering.remove/v1
OLD_HITS = 'hits = (doc.Search(args.text, { MatchCase: true }) || []).filter(function (r) { return String(r.GetText({ Numbering: false }) || "") === args.text; });'
NEW_HITS = (
    'var __raw = doc.Search(args.text, { MatchCase: true }) || []; '
    'var __seen = []; var __matched = []; '
    'for (var __hi = 0; __hi < __raw.length; __hi += 1) { '
    'var __r0 = __raw[__hi]; '
    'var __p0 = typeof __r0.GetParagraph === "function" ? __r0.GetParagraph(0) : null; '
    'if (!__p0 || typeof __p0.GetText !== "function") continue; '
    'var __paraText = String(__p0.GetText({ Numbering: false }) || "").replace(/[\\r\\n]+$/, ""); '
    'if (__paraText !== args.text || __seen.indexOf(__p0) >= 0) continue; '
    '__seen.push(__p0); __matched.push(__p0); '
    '} '
    'hits = __matched;'
)
# the old line above sat inside `try { hits = ...; } catch (e) { return { ok: false, reason: "search-threw" }; }` --
# the try/catch wrapping is UNTOUCHED; only the assignment statement changes.

# GH #508: the OLD downstream unwrap, byte-identical in both handlers (hits[0] used to be a RANGE; now it IS the paragraph)
OLD_UNWRAP = 'var p; try { p = hits[0].GetParagraph(0); } catch (e) { p = null; }'
NEW_UNWRAP = 'var p = hits[0];'

MARKERS = ['"docx.style.nextLink.clear/v1": function', 'function eoStyleNextLinkClear(']
MARKERS_X2 = ['__matched = []']  # applied once per handler (eoListMembers + numbering.remove/v1), so twice total


def build_block():
    raw = V18_FILE.read_bytes()
    if sha(raw) != V18_FILE_SHA or len(raw) != V18_FILE_SIZE:
        sys.exit(f"REFUSE: /18 block file sha {sha(raw)} / size {len(raw)} != pinned ({V18_FILE_SHA} / {V18_FILE_SIZE}); NO OUTPUT")
    v18 = raw.decode("utf-8").rstrip()
    t = v18
    if any(t.count(m) for m in MARKERS):
        sys.exit("REFUSE: a /19 marker already present in the /18 block; NO OUTPUT")

    n = t.count(OLD_HITS)
    if n != 2:
        sys.exit(f"REFUSE: GH #508 hits-anchor occurs {n}x (want 2, one per handler): {OLD_HITS[:60]!r}; NO OUTPUT")
    t = t.replace(OLD_HITS, NEW_HITS)

    n = t.count(OLD_UNWRAP)
    if n != 2:
        sys.exit(f"REFUSE: GH #508 unwrap-anchor occurs {n}x (want 2, one per handler): {OLD_UNWRAP[:60]!r}; NO OUTPUT")
    t = t.replace(OLD_UNWRAP, NEW_UNWRAP)

    subs = [
        ('(GH #453 D, word /18)" }, ], };', '(GH #453 D, word /18)" }, ' + CLEAR_ENTRY + '], };'),
        ('var EO_BRIDGE_WRITES = { ', CLEAR_HELPER + 'var EO_BRIDGE_WRITES = { ' + CLEAR_IMPL),
    ]
    for old, new in subs:
        n = t.count(old)
        if n != 1:
            sys.exit(f"REFUSE: substitution anchor occurs {n}x (want 1): {old[:60]!r}; NO OUTPUT")
        t = t.replace(old, new, 1)
    t = t.replace('euro-office-bridge-word-v1/9.3.5.0/18', 'euro-office-bridge-word-v1/9.3.5.0/19', 1)
    for m in MARKERS:
        if t.count(m) != 1:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)}; NO OUTPUT")
    for m in MARKERS_X2:
        if t.count(m) != 2:
            sys.exit(f"REFUSE: marker {m!r} count {t.count(m)} (want 2); NO OUTPUT")
    return v18.encode("utf-8"), t.encode("utf-8")


def main():
    v18, v19 = build_block()
    atomic_write_bytes(HERE / "bridge-block.js", v19)
    atomic_write_bytes(HERE / "old.txt", v18)
    atomic_write_bytes(HERE / "new.txt", v19)
    print('{"v18_block_sha": "%s", "v18_block_size": %d, "v19_block_sha": "%s", "v19_block_size": %d}' % (sha(v18), len(v18), sha(v19), len(v19)))


if __name__ == "__main__":
    main()
