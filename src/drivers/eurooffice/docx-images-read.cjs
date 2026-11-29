'use strict';

/**
 * GH #268b (docs/GH268B-DOCX-READ-IMAGES-PRODUCT-DECISION.md): the PAGE-SIDE image read of the DOCX driver's readLive. `readImagesInto` is injected into the callCommand body as its own SOURCE
 * (`IMAGES_READ_CALL`), so it MUST stay self-contained: no outer variable, no require, no regex literal with a backslash, no backtick / dollar-brace (the body is a template literal).
 *
 * PUBLIC API only: doc.GetAllImages() (ApiDocument inherits it from ApiDocumentContent) and, per image, GetParentParagraph().GetText() + the PROJECTION of ApiDrawing.ToJSON(): docPr.descr / title,
 * extent.cx / cy (EMU), drawingType, wrapType. ToJSON ALSO serialises the image BYTES (graphic ... blipFill.rasterImageId, base64) -- they are parsed here and DROPPED: only the primitive fields
 * above are copied into the row, and a field of an unexpected type is null, so an object (or a string of bytes) can never ride along in a field. The result is rows of primitives; a failed read is
 * 'UNOBSERVABLE:<reason>' (a failed ToJSON marks the JSON-derived fields of THAT row via `json`), never a guessed value.
 *
 * GH #306 part 4: the placement projection (behindDoc, hRel / hAlign / hOffset, vRel / vAlign / vOffset), the same fields docx-shapes-read.cjs reads for a shape.
 *
 * GH #426 U2 (LIVE, prod /7, zero): distT / distB / distL / distR (EMU) -- the wrap distances,
 * read the SAME way as behindDoc/wrapType above (flat top-level fields on ToJSON()'s own
 * projection, never a dedicated getter: none exists, LIVE-measured no-such-method on all seven
 * targeted candidates). MEASURED LIMIT, named here because it is easy to miss: the engine's own
 * value may be off by up to 1 EMU from the stored wp:anchor attribute (a seeded 150000 read back
 * 149999 on every one of the four) -- a ToJSON serialization rounding artefact, not a defect of
 * this read or evidence that a write was ignored.
 *
 * GH #306b: `part` (body/header/footer). This read's OWN scope text used to claim "header / footer
 * images ... are not listed" -- LIVE-measured FALSE (docx-gh306b-header-image-probe.live.cjs, LIVE
 * PASS, 2026-10-28): doc.GetAllImages() lists them, unlabeled. There is NO public image-to-part path
 * (LIVE-measured, docx-gh306b-image-part-discriminator-probe.live.cjs: GetParent/GetParentContent/
 * GetParentDocumentContent/GetDocumentContent do not exist on an image or its GetParentParagraph();
 * GetSection()/GetPosInParent() on the parent paragraph do not discriminate). The RAW enumeration
 * direction that works (LIVE PASS, docx-gh306b-image-part-enumeration-probe.live.cjs): walk the
 * containers (body + table cells via a recursive walk; every section's header/footer parts, every
 * variant) using `paragraph.GetAllDrawingObjects()` filtered to `GetClassType() === 'image'` -- the
 * SAME pattern GH #309's own docx-shapes-read.cjs already uses for shapes.
 *
 * THE JOIN BACK TO `doc.GetAllImages()`: identity (`===`) is LIVE-MEASURED FALSE against this exact
 * product code path (2026-10-28: 0/3 images matched, even inside one synchronous page-side
 * execution -- the fourth instance of the wrapper-identity-never-matches class). The replacement is
 * `ToJSON().docPr.id`: a FOLLOW-UP probe (docx-gh306b-image-docpr-id-probe.live.cjs, LIVE PASS,
 * 2026-10-28) measured it readable+unique on BOTH enumerations, with the two id-sets identical,
 * WITHIN one callCommand execution. The SAME probe also measured the id's own limit: it is a
 * runtime-generated number, NOT the stored XML docPr id (that one was 1/2 in a separate probe) --
 * valid ONLY as a same-call join key, never persisted or compared across sessions. Because that
 * uniqueness was measured on ONE fixture (3 images, no duplicates), the code below does NOT assume
 * it holds generally: it checks, on every read, (a) every id is readable on both sides, (b) no id
 * repeats on either side, and (c) the two id-sets match element-for-element -- if ANY of the three
 * fails, EVERY row's part is the matching NAMED gap, never a guessed/missing value (a bare null
 * looked like a valid absence once already and was not -- the dangerous direction for a silent
 * defect, measured the first time this join was attempted by identity).
 *
 * The EXISTING `doc.GetAllImages()` array order and `index` numbering are kept BYTE-IDENTICAL to
 * before this change regardless of the join's own fate -- `set_image_size`/`set_image_wrap`
 * (image.cjs's own commandBody) address an image by `doc.GetAllImages()[selector.index]` directly,
 * so renumbering would silently misaddress an UNRELATED image; `part` is an ADDITIONAL field, never
 * a reordering.
 *
 * GH #375 (LIVE r1): `doc.GetAllImages()` does NOT include a group-shape (or
 * locked-canvas) child image, even though the SAME walk this file already did for GH #306b's part/
 * paragraphIndex join reaches it fine (`paragraph.GetAllDrawingObjects()` recurses into a group's own
 * children; `GetAllImages()`'s internal filter requires each flat-array entry to carry a `.GraphicObj`
 * wrapper, which a bare group-spTree member does not). Two consequences, both fixed here: (1) that
 * mismatch used to fail the WHOLE part/paragraphIndex join for EVERY row the moment one group existed
 * anywhere in the document (the join is now PER ID, see the comment at its definition below); (2) the
 * group's own images were silently absent from the result ENTIRELY (not even a gap was named). They
 * are now listed in a sibling field, `docInfo.groupShapeImages` (part/paragraphIndex/paragraph plus
 * whatever of descr/title/extent its own getters give, or a named `UNOBSERVABLE:...` STRING for the
 * whole field when a detected group's children could not be read at all) -- deliberately WITHOUT an
 * `index`: `images[].index` is the only key set_image_size/set_image_wrap/delete_image/replace_image
 * ever resolve against (image.cjs's `targetRow`), so a group child, never being IN `images`, is
 * structurally unreachable by any image write intent -- not a refusal added to the write path, a
 * consequence of where it is (and is not) listed.
 *
 * GH #375 (LIVE r2): r1's first attempt was WRONG on two counts, both source-read
 * errors this round corrects (offline, against the same sdk-all.js this file already cites):
 *   (a) `paragraph.GetAllDrawingObjects()` does NOT hand back the group's children at all -- it hands
 *       back ONE Api-wrapped entry for the group itself (`GetClassType() === 'group'`, confirmed LIVE
 *       (r2 CC_CHAIN) via `ApiGroup.prototype.GetClassType`); the OLD code's `if (dcls !== 'image')
 *       continue` discarded that entry outright, so `groupShapeImages` stayed `[]` even with a real
 *       group present -- a FALSE EMPTY, worse than a named gap (r2's own verdict on itself).
 *   (b) the `.group` property this file read as a "positive, measured" signal is on each group
 *       CHILD, not reachable this way at all: nothing ever got far enough to read it, because (a)
 *       discarded the group's own wrapper before ever descending into its spTree.
 * The fix descends through the group's children using the SAME `private_GetImpl()` pattern this file
 * (and GH #375's own CC_CHAIN probe) already uses for an inline SDT's `.Sdt` -- an internal property
 * the engine's OWN public methods already rely on (ApiDrawing's own `this.Drawing`), not a construction
 * of any internal class (`new ApiImage(...)`/`AscBuilder.*` are NOT globals in this execution context --
 * r2's CC_CHAIN measured `new ApiImage(...)` fail with "ApiImage is not defined", LIVE). Each spTree
 * child's own kind is read with the SAME calibration discipline GH #306b's id-join already uses: this
 * file FIRST reads `getObjectType()` off an ALREADY-CONFIRMED image (any row `doc.GetAllImages()` itself
 * returned, via that SAME `private_GetImpl()`) and compares every spTree child against THAT live value
 * -- never a guessed/hardcoded `AscDFH` constant (not a global either). If no such calibration anchor
 * exists in this document (no plain image anywhere to calibrate from), the fallback is a structural,
 * duck-typed check (`child.blipFill` carrying a string `RasterImageId` -- `CImageShape`'s OWN property,
 * confirmed by its constructor and its own `getAllImages()` method, both source-read; a generic shape's
 * picture-fill lives at `spPr.Fill.fill` instead and is NOT matched by this check, so it cannot
 * false-positive on a filled non-picture shape). descr/title/extent per child come from
 * `CGraphicObjectBase.prototype.getDescription/getTitle/getXfrmExtX/getXfrmExtY` -- plain method calls
 * on an object already reached through the engine's own object graph, needing no class reference.
 * If a group IS detected (a paragraph-level drawing classified 'group') but its `private_GetImpl()`/
 * `.spTree` cannot be read at all, `docInfo.groupShapeImages` is the STRING
 * `'UNOBSERVABLE:group-children-unreachable'` for the WHOLE field, never a silent `[]` that would read
 * as "this document has no group images" when it in fact has an unreadable one -- `inventory.cjs`'s
 * `groupShapeImageRowOf` projection and `image.cjs`'s own `groupShapeImageRows()` already treat a
 * non-array value as an empty list for write-side purposes (both source-read, unchanged by this fix),
 * so this is additive, not a new failure mode for any existing caller.
 *
 * GH #375 (LIVE r2): the SAME block-level content control (SDT) gap r1's own set-mismatch had been
 * hiding -- `part`/`paragraphIndex` = `UNOBSERVABLE:part-docpr-id-not-found-in-walk` for a plain image
 * inside a `blockLvlSdt` (`doc.GetAllImages()` lists it; the walk below never entered the SDT's own
 * content, so no walked id ever matched it). `ApiBlockLvlSdt.prototype.GetAllDrawingObjects()` is
 * PUBLIC (source-read) and returns the SAME kind of Api-wrapped array a paragraph's own call does (it
 * delegates to `this.Sdt.GetAllDrawingObjects()` then wraps via the engine's own internal helper) --
 * walking a `blockLvlSdt` top-level element now calls that directly, through the SAME image/group
 * classification this fix already added for paragraphs, instead of skipping the element outright (the
 * OLD walk only recognised `'paragraph'`/`'table'`, per-element `GetClassType()`; `'blockLvlSdt'` fell
 * through unrecognised). `paragraphIndex` for anything found this way is the SDT's own top-level index
 * when the SDT sits at `part`'s own top level, else `null` -- the SAME ambiguity treatment this file
 * already gives a table-cell image (a nested container has no single top-level `GetElement(i)` slot of
 * its own).
 */
function readImagesInto(doc, docInfo) {
  const unobservable = e => 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80);
  const str = v => (typeof v === 'string' ? v : null);
  const num = v => (typeof v === 'number' && isFinite(v) ? v : null);
  // GH #440 U2 kor9: a measured table (3 vertical relativeFrom frames x 5 requested aligns, image,
  // LIVE, after a real reopen) found the live ToJSON() vertical align 'outside' reachable ONLY
  // through a stored 'top' in every observed case -- a genuinely stored 'outside' seed's own live
  // reading was never captured by that table (unmeasured), so this mapping is named narrowly:
  // vertical axis only, image only, 'outside'->'top' only. Normalized HERE, at the row itself, so
  // read_images and every downstream check (verifyPrimitive, wholeTaskChecks) see the SAME value
  // without each needing its own alias logic.
  const liveVerticalAlignToStored = v => (v === 'outside' ? 'top' : v);
  const docPrIdOf = j => {
    const dp = j && typeof j === 'object' && j.docPr && typeof j.docPr === 'object' ? j.docPr : null;
    const id = dp ? dp.id : undefined;
    // readable means a primitive (string/number) id, never an object/array/boolean standing in
    // for one -- an id of an unexpected type is treated the same as a missing one, UNREADABLE.
    if (typeof id === 'number' && isFinite(id)) return id;
    if (typeof id === 'string' && id !== '') return id;
    return null;
  };
  // GH #485 U2 (LIVE-measured on docx-gh485-u1-linked-image-mechanism-probe.live.cjs
  // and docx-gh485-u1-group-shape-internal-write-probe.live.cjs, both reporting rawSource:'Drawing-
  // property-fallback'): private_GetImpl() is ABSENT on every ApiImage/ApiDrawing in THIS execution
  // context (an embedded callCommand script), even though the method exists on ApiDrawing.prototype
  // (source-read, sdk-all.js). ApiDrawing's own constructor ('function ApiDrawing(Drawing){
  // this.Drawing=Drawing}') sets '.Drawing' DIRECTLY to the SAME raw object private_GetImpl
  // ('ApiDrawing.prototype.private_GetImpl=function(){return this.Drawing}') would have returned --
  // tried ONLY when the method itself produced nothing, so a build where the method DOES work never
  // silently prefers this.
  const rawImplOf = obj => {
    if (obj && typeof obj.private_GetImpl === 'function') {
      try { const r = obj.private_GetImpl(); if (r) return r; } catch { /* fall through to the property */ }
    }
    if (obj && typeof obj === 'object' && 'Drawing' in obj) return obj.Drawing || null;
    return null;
  };
  // GH #485 U2b (LIVE-measured, docx-gh485-u1-group-shape-internal-write-probe.live.cjs before
  // this fix: widthEmu/heightEmu came back 25.4 for a fixture child the stored package
  // carries at cx=cy=914400 -- 25.4 is exactly 1 inch in MILLIMETRES, and 914400 / 25.4 = 36000
  // exactly, the standard OOXML EMU-per-millimetre constant (914400 EMU/inch, 25.4 mm/inch)).
  // getXfrmExtX()/getXfrmExtY() (CGraphicObjectBase.prototype, source-read sdk-all.js) return
  // spPr.xfrm.extX/extY DIRECTLY -- the engine's OWN internal shape-geometry unit (millimetres)
  // -- unlike the top-level path above (ToJSON().extent.cx/cy, line ~341), which the engine
  // ALREADY serialises in EMU before this file ever reads it; this conversion is scoped to the
  // group-child path ONLY -- LIVE-measured, docx-gh485-u1-group-shape-internal-write-probe.live.cjs,
  // the top-level path is untouched (its own extent.cx/cy came back correct, unaffected).
  const mmToEmu = mm => (typeof mm === 'number' && isFinite(mm) ? Math.round(mm * 36000) : null);
  try {
    if (!doc || typeof doc.GetAllImages !== 'function') { docInfo.images = 'UNOBSERVABLE:no-GetAllImages'; docInfo.groupShapeImages = 'UNOBSERVABLE:no-GetAllImages'; return; }
    const allImages = doc.GetAllImages() || [];
    const allImagesJson = allImages.map(im => {
      let j = null;
      let err = null;
      try { j = JSON.parse(im.ToJSON(false, false)); } catch (e) { err = e; }
      return { j, err };
    });
    const allIds = allImagesJson.map(entry => docPrIdOf(entry.j));

    // GH #375 (LIVE r2): calibrate the raw engine's own "this is a picture" signal against an image
    // GetAllImages() ALREADY confirmed -- never a guessed/hardcoded constant (AscDFH is not a global
    // in this execution context, measured LIVE: r2's own CC_CHAIN construction attempt failed the
    // same way). 'rawImplOf' (above) is the SAME internal-property access this file's inline-SDT
    // path already uses ('sdt.Sdt') -- here on an ApiImage, returning its raw GraphicObj.
    let imageObjectTypeValue = null;
    for (const im of allImages) {
      try {
        const raw = rawImplOf(im);
        if (raw && typeof raw.getObjectType === 'function') { imageObjectTypeValue = raw.getObjectType(); break; }
      } catch { /* try the next image, if any */ }
    }
    // Fallback when no plain image exists anywhere to calibrate from: CImageShape's OWN '.blipFill'
    // (set directly on it, per its constructor -- source-read) carrying a string 'RasterImageId'. A
    // generic shape's picture-fill lives at 'spPr.Fill.fill' instead (its own 'getAllImages()', source-
    // read) and is NOT matched here, so a filled non-picture shape cannot false-positive on this check.
    const isImageLikeRaw = raw => {
      if (!raw) return false;
      if (imageObjectTypeValue !== null) {
        try { if (typeof raw.getObjectType === 'function') return raw.getObjectType() === imageObjectTypeValue; } catch { /* fall through to the structural check */ }
      }
      try { return !!(raw.blipFill && typeof raw.blipFill.RasterImageId === 'string'); } catch { return false; }
    };

    // GH #306b: the part-map, built by walking every container (body, table cells, every section's
    // header/footer part + variant) and recording each walked image's own docPr.id alongside its
    // part label -- the join target for the GetAllImages() side, below. Group-shape children are NOT
    // collected into these parallel arrays at all (GH #375 LIVE r2): they are never in GetAllImages(),
    // so no id-join ever applies to them -- they get their OWN rows, in groupChildRows below.
    const walkedIds = [];
    const walkedParts = [];
    // GH #317 follow-up: the image's paragraph index among its part's OWN top-level elements (the SAME
    // GetElement(i) index the header/footer write addresses); null for an image inside a table cell.
    // The paragraph TEXT cannot serve as that identity: GetText() drops a real tab (GH #317 LIVE).
    const walkedParaIdx = [];
    const walkedJson = [];

    // GH #375 (LIVE r2): one row per group-shape (or locked-canvas) CHILD image found, built directly
    // from the raw spTree member's own getters -- it never has a ToJSON() of its own (that method
    // lives on ApiDrawing, which wraps a ParaDrawing, not a bare group-spTree member). 'groupsSeen'
    // counts every group-classified drawing found (whether or not its children were readable);
    // 'groupsUnreadable' counts how many of those could not be descended into at all -- the field-level
    // UNOBSERVABLE decision below reads the second counter, not an empty groupChildRows.
    const groupChildRows = [];
    let groupsSeen = 0;
    let groupsUnreadable = 0;
    const collectGroupChildren = (groupDrawing, label, paraIdxValue, paraText) => {
      groupsSeen += 1;
      const raw = rawImplOf(groupDrawing);
      const spTree = raw && Array.isArray(raw.spTree) ? raw.spTree : null;
      if (!spTree) { groupsUnreadable += 1; return; }
      // GH #485 U3 Unit B: groupChildIndex -- the child's own position in
      // THIS group's raw spTree array, counting EVERY member (image-like or not), never a
      // separate "image-only" counter. A future write intent addressing a group child (U3's own
      // design) needs to re-enter the SAME spTree this read already walked and index
      // into it directly (spTree[groupChildIndex]) -- an image-only counter would silently
      // misaddress the moment a group ever mixes an image child with a non-image one (a shape, a
      // text box), since the two counters would diverge. Valid WITHIN ONE read only (the SAME
      // "session-local, never persisted" discipline 'index' on the top-level images[] array
      // already carries) -- never assumed stable across saves or re-opens.
      for (let spTreeIndex = 0; spTreeIndex < spTree.length; spTreeIndex += 1) {
        const child = spTree[spTreeIndex];
        if (!child || !isImageLikeRaw(child)) continue;
        let descr = null;
        let title = null;
        let cx = null;
        let cy = null;
        try { const d = child.getDescription(); descr = typeof d === 'string' ? d : null; } catch { /* leave null */ }
        try { const t = child.getTitle(); title = typeof t === 'string' ? t : null; } catch { /* leave null */ }
        try { cx = mmToEmu(child.getXfrmExtX()); } catch { /* leave null */ }
        try { cy = mmToEmu(child.getXfrmExtY()); } catch { /* leave null */ }
        groupChildRows.push({ part: label, paragraphIndex: paraIdxValue, paragraph: paraText, groupChildIndex: spTreeIndex, descr, title, cx, cy, drawingType: null, wrapType: null, json: null });
      }
    };
    // GH #375 (LIVE r2): shared per-drawing classification -- used for both a paragraph's own
    // GetAllDrawingObjects() (unchanged shape) and a blockLvlSdt's own (new, below). A 'group' entry
    // used to be silently discarded by the old 'dcls !== 'image'' filter before ever being descended
    // into -- that was r1's false-empty groupShapeImages, not a genuine absence of groups.
    const collectDrawings = (objs, label, paraIdxValue, paraText) => {
      for (const d of (objs || [])) {
        let dcls = null;
        try { dcls = d.GetClassType(); } catch { dcls = null; }
        if (dcls === 'image') {
          let wj = null;
          try { wj = JSON.parse(d.ToJSON(false, false)); } catch { wj = null; }
          walkedIds.push(docPrIdOf(wj));
          walkedParts.push(label);
          walkedParaIdx.push(paraIdxValue);
          walkedJson.push(wj);
        } else if (dcls === 'group') {
          collectGroupChildren(d, label, paraIdxValue, paraText);
        }
      }
    };
    const walkContainer = (container, label, topLevel) => {
      if (!container || typeof container.GetElementsCount !== 'function') return;
      let n = 0;
      try { n = container.GetElementsCount(); } catch { return; }
      for (let i = 0; i < n; i += 1) {
        let el = null;
        try { el = container.GetElement(i); } catch { continue; }
        if (!el || typeof el.GetClassType !== 'function') continue;
        let cls = null;
        try { cls = el.GetClassType(); } catch { cls = null; }
        if (cls === 'paragraph' && typeof el.GetAllDrawingObjects === 'function') {
          let objs = [];
          try { objs = el.GetAllDrawingObjects() || []; } catch { objs = []; }
          let paraText = null;
          if (objs.length > 0) {
            try { const t = String(el.GetText({ Numbering: false })); let m = t.length; while (m > 0 && (t.charCodeAt(m - 1) === 10 || t.charCodeAt(m - 1) === 13)) m -= 1; paraText = t.slice(0, m); } catch (e) { paraText = unobservable(e); }
          }
          collectDrawings(objs, label, topLevel ? i : null, paraText);
        } else if (cls === 'table' && typeof el.GetRowsCount === 'function') {
          try {
            const rc = el.GetRowsCount();
            for (let r = 0; r < rc; r += 1) {
              const row = el.GetRow(r);
              const cc = row.GetCellsCount();
              for (let c = 0; c < cc; c += 1) walkContainer(row.GetCell(c).GetContent(), label, false);
            }
          } catch { /* unread table content, skip -- a resulting join mismatch catches it */ }
        } else if (cls === 'blockLvlSdt' && typeof el.GetAllDrawingObjects === 'function') {
          // GH #375 (LIVE r2): the walk used to skip a blockLvlSdt element outright (only 'paragraph'/
          // 'table' were recognised) -- its own images were in GetAllImages() but never in this walk,
          // so the id-join named them 'part-docpr-id-not-found-in-walk'. ApiBlockLvlSdt's own
          // GetAllDrawingObjects() is PUBLIC (source-read) and gives the SAME kind of array a
          // paragraph's own call does; paragraphIndex is the SDT's own top-level slot when it sits at
          // one, else null -- the SAME ambiguity treatment a table-cell image already gets, since a
          // nested container has no single top-level GetElement(i) index of its own.
          let objs = [];
          try { objs = el.GetAllDrawingObjects() || []; } catch { objs = []; }
          collectDrawings(objs, label, topLevel ? i : null, null);
        }
      }
    };
    walkContainer(doc, 'body', true);
    let secs = [];
    try { secs = typeof doc.GetSections === 'function' ? (doc.GetSections() || []) : []; } catch { secs = []; }
    for (let si = 0; si < secs.length; si += 1) {
      const sec = secs[si];
      const variants = ['default', 'even', 'title'];
      for (let vi = 0; vi < variants.length; vi += 1) {
        const v = variants[vi];
        let hdr = null;
        let ftr = null;
        try { hdr = sec.GetHeader(v, false); } catch { hdr = null; }
        try { ftr = sec.GetFooter(v, false); } catch { ftr = null; }
        if (hdr) walkContainer(hdr, 'header:' + si + ':' + v, true);
        if (ftr) walkContainer(ftr, 'footer:' + si + ':' + v, true);
      }
    }

    // GH #306b (LIVE PASS, docPr.id probe, 2026-10-28): the join key is docPr.id, measured
    // readable+unique on both enumerations with identical id-sets -- WITHIN one callCommand
    // execution only (the id is runtime-generated, never persisted). That measurement covered ONE
    // fixture; it does not license assuming uniqueness generally, so every read re-checks readability
    // and uniqueness before trusting a join.
    //
    // GH #375 (LIVE r1): a group shape's CHILDREN are never pushed into walkedIds at
    // all (they never reach GetAllImages() either -- see collectGroupChildren above). Before
    // this fix the join required the WHOLE sorted id-SET to match and, on a mismatch, named EVERY row's
    // part/paragraphIndex 'UNOBSERVABLE:part-docpr-id-set-mismatch' -- so one group anywhere in the
    // document blinded the part/paragraphIndex of every OTHER, perfectly joinable image too. The join
    // is now PER ID: a row only fails if ITS OWN id is unreadable, ambiguous on the GetAllImages() side,
    // or has no exact 1:1 counterpart in the walk -- an id that exists only on the walked side (a group
    // child, or anything else GetAllImages() does not report) no longer costs every OTHER row its part.
    const walkedIdCounts = new Map();
    for (const id of walkedIds) { if (id !== null) walkedIdCounts.set(id, (walkedIdCounts.get(id) || 0) + 1); }
    const allIdCounts = new Map();
    for (const id of allIds) { if (id !== null) allIdCounts.set(id, (allIdCounts.get(id) || 0) + 1); }
    const partFailReasonFor = id => {
      if (id === null) return 'UNOBSERVABLE:part-docpr-id-unreadable';
      if ((allIdCounts.get(id) || 0) > 1) return 'UNOBSERVABLE:part-docpr-id-duplicate';
      const wc = walkedIdCounts.get(id) || 0;
      if (wc === 0) return 'UNOBSERVABLE:part-docpr-id-not-found-in-walk';
      if (wc > 1) return 'UNOBSERVABLE:part-docpr-id-duplicate-in-walk';
      return null;
    };
    const idToPart = new Map();
    const idToParaIdx = new Map();
    for (let i = 0; i < walkedIds.length; i += 1) { idToPart.set(walkedIds[i], walkedParts[i]); idToParaIdx.set(walkedIds[i], walkedParaIdx[i]); }

    docInfo.images = allImages.map((im, index) => {
      const entry = allImagesJson[index];
      const failReason = partFailReasonFor(allIds[index]);
      const row = { index, part: failReason || idToPart.get(allIds[index]), paragraphIndex: failReason || idToParaIdx.get(allIds[index]), descr: null, title: null, cx: null, cy: null, drawingType: null, wrapType: null, behindDoc: null, hRel: null, hAlign: null, hOffset: null, vRel: null, vAlign: null, vOffset: null, distT: null, distB: null, distL: null, distR: null, paragraph: null, json: null };
      try { const p = im.GetParentParagraph(); if (p) { const t = String(p.GetText({ Numbering: false })); let n = t.length; while (n > 0 && (t.charCodeAt(n - 1) === 10 || t.charCodeAt(n - 1) === 13)) n -= 1; row.paragraph = t.slice(0, n); } } catch (e) { row.paragraph = unobservable(e); }   // GetText ends with CR LF (g268v1 LIVE: "GH268 para A\r\n"); the driver's other paragraph reads strip it -- no backslash / regex here (template-literal injection)
      if (entry.err) { row.json = unobservable(entry.err); return row; }
      const j = entry.j;
      if (j && typeof j === 'object') {
        const dp = j.docPr && typeof j.docPr === 'object' ? j.docPr : null;
        if (dp) { row.descr = str(dp.descr); row.title = str(dp.title); }
        const ex = j.extent && typeof j.extent === 'object' ? j.extent : null;
        if (ex) { row.cx = num(ex.cx); row.cy = num(ex.cy); }
        row.drawingType = str(j.drawingType);
        row.wrapType = str(j.wrapType);
        // GH #306 part 4: the SAME placement projection docx-shapes-read.cjs reads for a shape (behindDoc, positionH / positionV relativeFrom + align or posOffset in EMU);
        // LIVE-measured for an image (docx-gh306-cell-floating-image-probe.live.cjs): it matched the stored wp:anchor behindDoc / positionH / positionV for every floating variant.
        row.behindDoc = [true, false].includes(j.behindDoc) ? j.behindDoc : null;
        const ph = Object(j.positionH);
        const pv = Object(j.positionV);
        row.hRel = str(ph.relativeFrom); row.hAlign = str(ph.align); row.hOffset = num(ph.posOffset);
        row.vRel = str(pv.relativeFrom); row.vAlign = liveVerticalAlignToStored(str(pv.align)); row.vOffset = num(pv.posOffset);
        // GH #426 U2 LIVE (prod /7, zero): ToJSON() carries the wrap distances as flat top-level
        // EMU fields, the SAME shape as behindDoc/wrapType above -- measured directly off the
        // registered product binary (a seeded distT/B/L/R=150000 image read back 149999 on every
        // one of the four): the engine's own value may be OFF BY UP TO 1 EMU from the stored
        // wp:anchor attribute, a rounding artefact of ToJSON's own serialization, not a defect of
        // this read. The field is EMU, same unit as hOffset/vOffset/cx/cy above.
        row.distT = num(j.distT); row.distB = num(j.distB); row.distL = num(j.distL); row.distR = num(j.distR);
      }
      return row;
    });

    // GH #375 (LIVE r1): group-shape (or locked-canvas) children are never part of
    // docInfo.images above -- that array's order/length stays BYTE-IDENTICAL to before this change
    // (set_image_size/set_image_wrap/delete_image/replace_image address an image by that array's own
    // index; a group child could never safely share it). Surfaced here instead, as its OWN sibling
    // field, with NO index of any kind -- "avoid silent incomplete lists" (the GH #375 issue's own
    // goal) without creating a new way to mistarget a write.
    //
    // GH #375 (LIVE r2): r1's own groupChildRows-equivalent went through collectDrawings/collectGroupChildren
    // above as the walk ran, rather than being filtered out of the id-join arrays afterwards (r1's
    // '.group'-based filter never had anything to filter -- it never got reached, see the file header).
    // 'groupsSeen === 0' means no group was ever found -- '[]' is a genuine absence, not a gap.
    // 'groupsUnreadable > 0' means at least one group WAS found but its children could not be read at
    // all (private_GetImpl()/.spTree failed) -- the FIELD becomes a named UNOBSERVABLE string rather
    // than a silent '[]' that would read as "this document has no group images" when it has an
    // unreadable one (r2's own verdict on why r1's '[]' was a false empty, not a true one).
    try {
      docInfo.groupShapeImages = groupsSeen > 0 && groupsUnreadable > 0 ? 'UNOBSERVABLE:group-children-unreachable' : groupChildRows;
    } catch (e) { docInfo.groupShapeImages = unobservable(e); }
  } catch (e) { docInfo.images = unobservable(e); if (docInfo.groupShapeImages === undefined) docInfo.groupShapeImages = unobservable(e); }
}

const IMAGES_READ_CALL = `(${readImagesInto.toString()})(doc, docInfo);`;

module.exports = { readImagesInto, IMAGES_READ_CALL };
