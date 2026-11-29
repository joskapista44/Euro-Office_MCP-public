'use strict';

/**
 * R2: the DOCX READ implementation that is not a pure projection, moved verbatim from read-tools.cjs:
 *   - FORMAT: the record readOnce runs (inventory / readLive request / projection / completeness), with the
 *     READ-REWRITES-STORED readLive guard stash;
 *   - enrichDocxRead: readOnce's DOCX-only step between normalizeInventory and the projection -- every STORED-package
 *     read (GH #429 core properties, GH #430 note numbering, GH #455/#464/#424 page setup, GH #485/#440/#447/#448/#446
 *     images, GH #441/#442/#443 shapes, GH #454 charts, GH #423/#480 text, GH #417 tables, GH #483 formatting,
 *     GH #484 comments, GH #480 tracked changes, GH #440 shape alignment). The branches, their ORDER (read_shapes has
 *     two), every named gap and every refusal are unchanged; a refusal is returned as { failed } so readOnce returns it
 *     exactly where it returned it before.
 * The broker package source (`corePropertiesSource`) and the render seams (`renderDeps`) are the same parameters
 * readOnce has always taken.
 */

const docxInventory = require('../adapters/docx/inventory.cjs');
const { extractZipEntry, parseCoreXml } = require('../adapters/docx/core-xml.cjs'); // GH #429: read_core_properties only, OUTSIDE the adapter's own transport-boundary gate
const { storedPageBreaks } = require('../adapters/docx/page-break-xml.cjs'); // GH #455 U2: read_page_setup's additive `pageBreaks` list
const { storedSectionDistances } = require('../adapters/docx/section-distance-xml.cjs'); // GH #464 U1c-b: stored header/footer distances
const { storedSectionPageNumbers } = require('../adapters/docx/section-pgnum-xml.cjs'); // GH #424 U1a: stored page numbering; required by readOnce
const { parseNoteNumbering } = require('../adapters/docx/note-numbering-xml.cjs'); // GH #430: read_note_numbering only, same stored-package pattern as GH #429
const { storedGroups, attachGroupPaths } = require('../adapters/docx/group-stored-xml.cjs'); // GH #446 U2: read_shapes' document-level `groups` + read_images' groupShapeImages groupPath, the stored package
const { storedTextBoxes, attachTextBoxes } = require('../adapters/docx/textbox-stored-xml.cjs'); // GH #441 U2: read_shapes' own `textbox` (insets / vertical align / every paragraph), the stored package, joined by RECONCILED position
const { storedChartFormats, attachChartFormat } = require('../adapters/docx/chart-stored-xml.cjs'); // GH #454 U2: read_charts' own `format` (plot / axes / series fill-line-marker-labels / workbook agreement), the stored word/charts + embeddings
const { imageRelationships } = require('../adapters/docx/linked-image-relations.cjs'); // GH #485 U2: read_images' own linkedImages augmentation, same stored-package pattern as GH #429/#430
const { attachTableStyleEffect, LIMITS: TABLE_STYLE_EFFECT_LIMITS } = require('../adapters/docx/table-style-effect-xml.cjs'); // GH #417 U3b: read_tables' style-resolved `effective` borders / shading / margins (stored word/styles.xml + document.xml)
const { attachRowCellProperties } = require('../adapters/docx/table-row-cell-props-xml.cjs'); // GH #417 U2: read_tables' row header / cantSplit and cell vAlign / textDirection (stored package, reconciled with the live grid)
const { attachCrossReferences } = require('../adapters/docx/cross-reference-xml.cjs'); // GH #423 U2: read_text's cross-reference fields (type/target/switches live; cached result + target resolution from the stored package)
const { attachTableListRevisionViews, storedTablesWithRevisionsIn, storedListsWithRevisionsIn } = require('../adapters/docx/table-list-revision-view-xml.cjs'); // GH #480 U2 A/B + U3: read_text's views.original/markup (A) and read_tracked_changes' stored w:id lookup (B, table cell; U3, list item) for a table cell or list item, from the stored package's own w:ins/w:del (same stored-package pattern as GH #423/#417)
const { reconcileRunNoProof } = require('../adapters/docx/noproof-xml.cjs'); // GH #483 U4: read_formatting's own noProof field only, same stored-package pattern as GH #429/#430
const { resolveLiveCommentAnchors } = require('../adapters/docx/comment-anchor-xml.cjs'); // GH #484 U7/U7d: read_comments' own anchor field, mapping the live-engine id to the stored w:id first
const { attachFloatingAlign } = require('../adapters/docx/image-shape-placement-align-xml.cjs'); // GH #440 U2 kor4 (+ GH #447/#448 kor4 family filter): read_images/read_shapes' hAlign/vAlign, reconciled against the stored word/document.xml wp:align (same stored-package pattern)
const { storedImageParts, attachImageIds } = require('../adapters/docx/image-id-xml.cjs'); // structured image addressing: read_images' `imageId` (the stored wp:docPr@id + the part label) + the `imageIdRead` anchor, reconciled against the stored package
const { attachZOrder } = require('../adapters/docx/image-shape-zorder-xml.cjs'); // GH #447/#448 U1+kor4: read_images/read_shapes' relativeHeight, reconciled against the stored word/document.xml wp:anchor (same stored-package pattern, same subset, family-filtered against mixed documents)
const { renderToBytes } = require('./docx-render-pdf-tool.cjs'); // GH #442 U3: read_shapes' opt-in renderOverflow -- the SAME ROUTE_II render docx_render_pdf already uses, in-process
const { extractWordBoxes } = require('./pdf-word-bbox.cjs'); // GH #442 U3: the rendered page's own word layer (poppler pdftotext -bbox)
const { overflowFromRender } = require('./shape-overflow-from-render.cjs'); // GH #442 U3: the box-footprint-vs-render-text geometry that decides overflow
const { readFailed } = require('./read-contract.cjs');
const { stashReadGuard } = require('./read-session.cjs');
const { DOCX_PROJECTIONS } = require('./docx-read-projections.cjs');

  // GH #227: includeSectionVariantState is requested ONLY for read_section_flags -- the B21 Bridge READ
  // (docx.section.variantState.read/v1) and its runtime gate stay unexercised for every other docx operation,
  // the SAME opt-in pattern GH #225 established for numberingFormat below.
  // GH #225: numberingFormat (the extra per-paragraph ToJSON() call, docx-driver.cjs:160/240-279) is requested
  // ONLY for read_numbering -- every other docx operation keeps paying zero for it, unchanged by this unit.
  // GH #429: read_core_properties does NOT request includeCoreProperties here -- its fields come
  // entirely from the stored docProps/core.xml (readOnce's own enrichment step), never the live
  // GetCore() read (proven unreliable for lastModifiedBy/modified, U1 LIVE finding) -- requesting
  // it here would be a wasted call whose result readOnce always discards for this one operation.
const FORMAT = { inventory: docxInventory, read: (d, v) => Promise.resolve(d.readLive(null, { guardDirty: true, includeSectionVariantState: v.operation === 'read_section_flags', numberingFormat: v.operation === 'read_numbering', includeComments: v.operation === 'read_comments', ...(v.operation === 'read_styles' && v.args && v.args.names ? { styleNames: v.args.names } : {}) })).then(r => { stashReadGuard(d, r); return r; }), project: (p, v) => DOCX_PROJECTIONS[v.operation](p, v.args), complete: p => p.propertyRead === true && typeof p.richUnobservable !== 'string' };

/**
 * R2 (de-duplication): the stored word/document.xml fetch SIX enrichment branches carried as identical copies
 * (read_text, read_tables, read_formatting, read_comments, read_tracked_changes, the read_shapes alignment pass)
 * -> { pkg, documentXml } | { reason }. `reason` is the exact text each copy reported after its own prefix ('no broker
 * package source configured' | 'broker threw: <msg>' | the broker detail or 'package read failed' | 'zip read threw:
 * <msg>' | 'word/document.xml missing or unreadable in the stored package'). Only the broker call and the zip read are
 * guarded here -- exactly what each copy guarded; the parse / attach after it stays outside, as before. The other
 * stored reads (core properties, note numbering, page setup, images, the first read_shapes pass, charts) are NOT routed
 * here: they name their gaps differently and guard a wider span, so they are not the same code.
 */
async function storedDocumentXmlOf(corePropertiesSource, fileId) {
  if (!corePropertiesSource) return { reason: 'no broker package source configured' };
  let pkg;
  try { pkg = await corePropertiesSource.readPackage(fileId); } catch (err) { return { reason: `broker threw: ${err.message}` }; }
  if (!pkg || pkg.ok !== true || !pkg.bytes) return { reason: (pkg && pkg.detail) || 'package read failed' };
  let documentXml;
  try { documentXml = extractZipEntry(pkg.bytes, 'word/document.xml'); } catch (err) { return { reason: `zip read threw: ${err.message}` }; }
  if (documentXml === null) return { reason: 'word/document.xml missing or unreadable in the stored package' };
  return { pkg, documentXml };
}

/**
 * R2 (de-duplication): read_images' and read_shapes' floating-row reconciliation, the SAME two passes on the SAME
 * rows in both (they differed only in the family filter): hAlign/vAlign (attachFloatingAlign) replaces the subset's
 * rows only when the join reconciled, then relativeHeight (GH #447/#448 U1: attachZOrder, a second, independent
 * reconciliation pass with its own fail-closed count check) is merged onto the SAME rows either way.
 * `rows` the whole live list, `idx` the in-scope (floating) positions, `xml` the stored word/document.xml or null with
 * `why` the named reason, `family` 'image' | 'shape' -> { next (a copy of rows), rec, zRec }.
 */
function reconcileFloatingRows(rows, idx, xml, why, family) {
  const subset = idx.map(i => rows[i]);
  const rec = attachFloatingAlign(subset, xml, why, family);
  const next = rows.slice();
  if (rec.reconciled) idx.forEach((origI, k) => { next[origI] = rec.rows[k]; });
  const zRec = attachZOrder(subset, xml, why, family);
  idx.forEach((origI, k) => { next[origI] = Object.freeze({ ...next[origI], relativeHeight: zRec.rows[k].relativeHeight }); });
  return { next, rec, zRec };
}

/**
 * enrichDocxRead(primary, v, corePropertiesSource, renderCtx, renderDeps) -> { primary } | { failed }
 * readOnce's DOCX enrichment step (see readOnce in read-tools.cjs for the full contract of each branch). Runs inside
 * readOnce's own try/catch, so a throw here is still readOnce's READ_FAILED, as before the split.
 */
async function enrichDocxRead(primary, v, corePropertiesSource = null, renderCtx = null, renderDeps = {}) {
  const renderToBytesFn = renderDeps.renderToBytes || renderToBytes;
  const extractWordBoxesFn = renderDeps.extractWordBoxes || extractWordBoxes;
  const overflowFromRenderFn = renderDeps.overflowFromRender || overflowFromRender;
  if (v.operation === 'read_core_properties') {
    if (!corePropertiesSource) return { failed: readFailed('core-properties-stored-read-unavailable: no broker package source configured') };
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return { failed: readFailed(`core-properties-stored-read-unavailable: ${(pkg && pkg.detail) || 'package read failed'}`) };
    let xml;
    try { xml = extractZipEntry(pkg.bytes, 'docProps/core.xml'); } catch (err) { return { failed: readFailed(`core-properties-stored-read-unavailable: zip read threw: ${err.message}`) }; }
    const core = parseCoreXml(xml || '');
    // `primary`/`primary.document` are both frozen (inventory.cjs's own normalizeInventory) --
    // the stored-core value replaces the live GetCore()-sourced one via a fresh, re-frozen copy,
    // never a mutation of the frozen originals.
    primary = Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, core }) });
  }
  // GH #455 U2: read_page_setup's ADDITIVE `pageBreaks` list -- the manual page breaks of the STORED package (no public getter exposes a run-level break). UNLIKE read_core_properties / read_note_numbering
  // above, a failure here never refuses the section read: `pageBreaks` itself then carries ONE named gap string (the SAME additive discipline as read_images' `linkedImages`), never a guessed empty list.
  if (v.operation === 'read_page_setup') {
    let pageBreaks; let sectionDistances; let sectionPageNumbers;
    const gap = why => `UNOBSERVABLE:page-breaks-stored-read-unavailable: ${why}`;
    // GH #464 U1c-b: the SAME stored package read also feeds the per-section header / footer distance; its own named gap, never a guessed default
    // GH #424 U1a: the SAME stored package read also feeds the per-section pgNumType; its own named gap
    const pgap = why => `UNOBSERVABLE:section-page-numbers-stored-read-unavailable: ${why}`;
    const dgap = why => `UNOBSERVABLE:section-distances-stored-read-unavailable: ${why}`;
    if (!corePropertiesSource) { pageBreaks = gap('no broker package source configured'); sectionDistances = dgap('no broker package source configured'); sectionPageNumbers = pgap('no broker package source configured'); }
    else {
      try {
        const pkg = await corePropertiesSource.readPackage(v.fileId);
        if (!pkg || pkg.ok !== true || !pkg.bytes) { pageBreaks = gap((pkg && pkg.detail) || 'package read failed'); sectionDistances = dgap((pkg && pkg.detail) || 'package read failed'); sectionPageNumbers = pgap((pkg && pkg.detail) || 'package read failed'); }
        else {
          const xml = extractZipEntry(pkg.bytes, 'word/document.xml');
          const sd = xml === null ? { sections: null, reason: 'word/document.xml missing or unreadable in the stored package' } : storedSectionDistances(typeof xml === 'string' ? xml : xml.toString('utf8'));
          sectionDistances = Array.isArray(sd.sections) ? sd.sections : dgap(sd.reason);
          const sn = xml === null ? { sections: null, reason: 'word/document.xml missing or unreadable in the stored package' } : storedSectionPageNumbers(typeof xml === 'string' ? xml : xml.toString('utf8'));
          sectionPageNumbers = Array.isArray(sn.sections) ? sn.sections : pgap(sn.reason);
          const sb = xml === null ? { paragraphs: null, gap: gap('word/document.xml missing or unreadable in the stored package') } : storedPageBreaks(xml);
          pageBreaks = Array.isArray(sb.paragraphs) ? sb.paragraphs.filter(p => p.count > 0).map(p => ({ paragraph: p.text, count: p.count, endsWithBreak: p.endsWithBreak })) : sb.gap;
        }
      } catch (err) { pageBreaks = gap(String(err && err.message || err).slice(0, 120)); sectionDistances = dgap(String(err && err.message || err).slice(0, 120)); sectionPageNumbers = pgap(String(err && err.message || err).slice(0, 120)); }
    }
    primary = Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, pageBreaks, sectionDistances, sectionPageNumbers }) });
  }
  if (v.operation === 'read_note_numbering') {
    if (!corePropertiesSource) return { failed: readFailed('note-numbering-stored-read-unavailable: no broker package source configured') };
    const pkg = await corePropertiesSource.readPackage(v.fileId);
    if (!pkg || pkg.ok !== true || !pkg.bytes) return { failed: readFailed(`note-numbering-stored-read-unavailable: ${(pkg && pkg.detail) || 'package read failed'}`) };
    let settingsXml, documentXml;
    try { settingsXml = extractZipEntry(pkg.bytes, 'word/settings.xml'); documentXml = extractZipEntry(pkg.bytes, 'word/document.xml'); }
    catch (err) { return { failed: readFailed(`note-numbering-stored-read-unavailable: zip read threw: ${err.message}`) }; }
    // GH #430 v3 review: word/document.xml missing/unreadable is a MALFORMED PACKAGE (every
    // real docx has one) -- a named refusal, never a silent sections:[]. word/settings.xml missing
    // is LEGITIMATE (an optional part): every field simply has no document-wide value to fall back
    // to, which parseNoteNumbering already expresses as 'absent' when given ''.
    if (documentXml === null) return { failed: readFailed('note-numbering-stored-read-unavailable: word/document.xml missing or unreadable in the stored package') };
    const noteNumbering = parseNoteNumbering(settingsXml || '', documentXml);
    primary = Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, noteNumbering }) });
  }
  // GH #485 U2: read_images' own `linkedImages` augmentation -- a DOCUMENT-LEVEL list, never a
  // per-row `linked` flag merged onto `images[]`: docx-images-read.cjs's own header comment
  // establishes that the live engine's docPr.id is a PER-CALL, runtime-generated value, never the
  // stored XML id, so there is no non-guessed way to join a rels-parsed relationship id back to a
  // SPECIFIC row of the live list (the SAME ambiguity that file already names for part/
  // paragraphIndex). UNLIKE read_core_properties/read_note_numbering above, a failure here never
  // fails the WHOLE read_images call: the live image list is useful on its own, and this is a
  // purely additive augmentation over it -- `linkedImages` itself carries its own named gap
  // instead ('UNOBSERVABLE:...'), read_images' own `complete`/`incomplete` machinery is untouched.
  if (v.operation === 'read_images') {
    let linkedImages;
    // GH #440 U2 kor4 (decision B, zero): images[]' own hAlign/vAlign,
    // reconciled against the stored word/document.xml wp:align -- the SAME `pkg` fetch as
    // linkedImages above, not a second readPackage call (the GH #423 U2 review lesson: two
    // attaches for one operation each doing their own fetch doubles it). Scope v1: BODY,
    // FLOATING rows only (image-shape-placement-align-xml.cjs's own header explains why a
    // header/footer row is left unreconciled, not wrong).
    let placementAlignReason = 'stored-read-unavailable: no broker package source configured';
    let placementAlignDocumentXml = null;
    let imageIdStored = { parts: null, reason: 'no broker package source configured' };
    if (!corePropertiesSource) {
      linkedImages = 'UNOBSERVABLE:images-stored-read-unavailable:no-broker-package-source';
    } else {
      try {
        const pkg = await corePropertiesSource.readPackage(v.fileId);
        if (!pkg || pkg.ok !== true || !pkg.bytes) {
          linkedImages = `UNOBSERVABLE:images-stored-read-unavailable:${(pkg && pkg.detail) || 'package read failed'}`;
          placementAlignReason = `stored-read-unavailable: ${(pkg && pkg.detail) || 'package read failed'}`;
          imageIdStored = { parts: null, reason: placementAlignReason };
        } else {
          const relsXml = extractZipEntry(pkg.bytes, 'word/_rels/document.xml.rels');
          // a missing/unreadable rels part is a LEGITIMATE "no relationships at all" (a document
          // with no images, hyperlinks, etc. carries none) -- never a named gap, the SAME
          // "optional part" reasoning read_note_numbering's own settingsXml fallback above uses.
          linkedImages = relsXml === null
            ? []
            : imageRelationships(relsXml).filter(rel => rel.external === true).map(rel => ({ relationshipId: rel.id, target: rel.target }));
          try {
            placementAlignDocumentXml = extractZipEntry(pkg.bytes, 'word/document.xml');
            if (placementAlignDocumentXml === null) placementAlignReason = 'stored-read-unavailable: word/document.xml missing or unreadable in the stored package';
            else imageIdStored = storedImageParts(placementAlignDocumentXml, relsXml === null ? undefined : relsXml, name => { try { return extractZipEntry(pkg.bytes, name); } catch { return null; } }); // structured image addressing
          } catch (err) {
            placementAlignReason = `stored-read-unavailable: zip read threw: ${err.message}`;
          }
        }
      } catch (err) {
        linkedImages = `UNOBSERVABLE:images-stored-read-unavailable:zip read threw: ${err.message}`;
        placementAlignReason = `stored-read-unavailable: broker threw: ${err.message}`;
        imageIdStored = { parts: null, reason: placementAlignReason };
      }
    }
    // `images` genuinely unread (null, or a named gap string) -- never turn that into a
    // confirmed-empty `[]`: skip the reconciliation attach entirely, same discipline the
    // read_tables block above uses (`Array.isArray(primary.document.tables)` gates it).
    if (Array.isArray(primary.document && primary.document.images)) {
      const images = primary.document.images;
      const bodyFloatingIdx = [];
      images.forEach((row, i) => { if (row.part === 'body' && row.placement === 'floating') bodyFloatingIdx.push(i); });
      // GH #447/#448 kor4: `'image'` -- the stored anchor list below is the WHOLE document's
      // (image + shape anchors together), so the family filter is required, not optional, on
      // any mixed document (the common case) -- see image-shape-zorder-xml.cjs's own header.
      const { next: nextImages, rec, zRec } = reconcileFloatingRows(images, bodyFloatingIdx, placementAlignDocumentXml, placementAlignDocumentXml === null ? placementAlignReason : null, 'image');
      // GH #446 U2: groupShapeImages rows gain groupIndex / groupPath (the member path in read_shapes' `groups`) from the SAME stored document.xml -- additive, named gap per row
      // structured image addressing: the STRUCTURED image id (the stored wp:docPr@id + the part label) per row + the state anchor -- the SAME stored package, a named per-row gap when a row cannot be joined, never a guessed id
      const idRec = attachImageIds(nextImages, imageIdStored); idRec.rows.forEach((row, i) => { nextImages[i] = Object.freeze(row); });
      const nextGroupImages = Array.isArray(primary.document.groupShapeImages) ? Object.freeze(attachGroupPaths(primary.document.groupShapeImages, placementAlignDocumentXml === null ? null : storedGroups(placementAlignDocumentXml)).map(r => Object.freeze(r))) : primary.document.groupShapeImages;
      primary = Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, images: Object.freeze(nextImages), groupShapeImages: nextGroupImages, linkedImages,
        imagePlacementAlignRead: Object.freeze({ source: 'stored-package', scope: 'body-floating', reconciled: rec.reconciled, reason: rec.reason, count: rec.count }),
        imageZOrderRead: Object.freeze({ source: 'stored-package', scope: 'body-floating', reconciled: zRec.reconciled, reason: zRec.reason, count: zRec.count }),
        imageIdRead: Object.freeze({ source: 'stored-package', scope: 'every-part', reconciled: idRec.reconciled, reason: idRec.reason, count: idRec.count, anchor: idRec.anchor }) }) });
    } else {
      primary = Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, linkedImages }) });
    }
  }
  // GH #441 U2: read_shapes' own `textbox` -- additive like read_images' linkedImages: a failed stored read or an unreconciled join NEVER fails the live shape list, it
  // leaves every row's `textbox` as ONE named gap (document.shapeTextBoxes is the string).
  if (v.operation === 'read_shapes') {
    let shapeTextBoxes; let shapeLineProps = null; let shapeGroups = 'UNOBSERVABLE:group-stored-read-unavailable:no-broker-package-source';
    let documentXml = null; // GH #442 U3: hoisted so the renderOverflow block below (outside this try) can re-derive each box's own cx/cy without re-fetching the package
    if (!corePropertiesSource) {
      shapeTextBoxes = 'UNOBSERVABLE:textbox-stored-read-unavailable:no-broker-package-source';
    } else {
      try {
        const pkg = await corePropertiesSource.readPackage(v.fileId);
        if (!pkg || pkg.ok !== true || !pkg.bytes) {
          shapeTextBoxes = `UNOBSERVABLE:textbox-stored-read-unavailable:${(pkg && pkg.detail) || 'package read failed'}`; shapeGroups = `UNOBSERVABLE:group-stored-read-unavailable:${(pkg && pkg.detail) || 'package read failed'}`;
        } else {
          documentXml = extractZipEntry(pkg.bytes, 'word/document.xml');
          if (documentXml === null) { shapeTextBoxes = 'UNOBSERVABLE:textbox-stored-read-unavailable:word/document.xml missing or unreadable in the stored package'; shapeGroups = 'UNOBSERVABLE:group-stored-read-unavailable:word/document.xml missing or unreadable in the stored package'; }
          else {
            const sg = storedGroups(documentXml); shapeGroups = Array.isArray(sg.groups) ? sg.groups : sg.gap;
            const joined = attachTextBoxes(primary.document && primary.document.shapes, storedTextBoxes(documentXml));
            shapeTextBoxes = joined.reconciled ? joined.textboxes : `UNOBSERVABLE:textbox-stored-join-unreconciled:${joined.reason}`;
            if (joined.reconciled) shapeLineProps = joined.lines;
          }
        }
      } catch (err) {
        shapeTextBoxes = `UNOBSERVABLE:textbox-stored-read-unavailable:zip read threw: ${err.message}`; shapeGroups = `UNOBSERVABLE:group-stored-read-unavailable:zip read threw: ${err.message}`;
      }
    }
    // GH #443 U2: the stored line props (dash / flips) ride the SAME join; a gap is the textbox gap with its own prefix
    if (shapeLineProps === null) shapeLineProps = typeof shapeTextBoxes === 'string' ? shapeTextBoxes.replace('UNOBSERVABLE:textbox-', 'UNOBSERVABLE:line-') : 'UNOBSERVABLE:line-stored-unread';
    // GH #442 U3: renderOverflow (opt-in) -- ONE render + ONE bbox extraction for the whole document,
    // re-used for every box, never per-box (the render is the expensive, LIVE-measured-slow step).
    // A render/bbox failure degrades EVERY box's own `overflow` to the SAME named gap -- it never
    // fails the rest of read_shapes (the SAME "additive, never fails the live list" discipline the
    // textbox join above already follows), and it never touches `shapeLineProps`/`shapeGroups`.
    if (v.args && v.args.renderOverflow === true && Array.isArray(shapeTextBoxes) && documentXml !== null) {
      let renderGapReason = null; let pages = null;
      if (!renderCtx) {
        renderGapReason = 'overflow-render-unavailable:no-render-source-configured';
      } else {
        let rendered;
        try { rendered = await renderToBytesFn(renderCtx, v.fileId); } catch (err) { rendered = { ok: false, code: 'RENDER_THREW', reason: String(err.message || err).slice(0, 200) }; }
        if (!rendered.ok) {
          renderGapReason = `overflow-render-failed:${rendered.code || 'UNKNOWN'}:${rendered.reason || ''}`;
        } else {
          const bb = extractWordBoxesFn(rendered.pdfBytes);
          if (!bb.ok) renderGapReason = `overflow-bbox-extraction-failed:${bb.reason}`; else pages = bb.pages;
        }
      }
      const rawBoxes = storedTextBoxes(documentXml).boxes; // SAME positions as shapeTextBoxes -- the SAME documentXml, the SAME storedTextBoxes() the join above already used
      shapeTextBoxes = shapeTextBoxes.map((tb, i) => {
        if (!tb) return tb; // this row is not a text box -- unchanged
        if (pages === null) return { ...tb, overflow: { observable: false, reason: renderGapReason || 'overflow-render-unavailable' } };
        const raw = rawBoxes[i];
        return { ...tb, overflow: overflowFromRenderFn(pages, { paragraphs: tb.paragraphs, cxEmu: raw ? raw.cx : null, cyEmu: raw ? raw.cy : null }) };
      });
    }
    primary = Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, shapeTextBoxes, shapeLineProps, shapeGroups }) });
  }
  // GH #454 U2: read_charts' own `format` -- additive like read_shapes' textbox: a failed stored read or an unreconciled join NEVER fails the live chart list, it leaves every row's `format` as ONE named gap.
  if (v.operation === 'read_charts') {
    let chartFormat;
    if (!corePropertiesSource) {
      chartFormat = 'UNOBSERVABLE:chart-format-stored-read-unavailable:no-broker-package-source';
    } else {
      try {
        const pkg = await corePropertiesSource.readPackage(v.fileId);
        if (!pkg || pkg.ok !== true || !pkg.bytes) chartFormat = `UNOBSERVABLE:chart-format-stored-read-unavailable:${(pkg && pkg.detail) || 'package read failed'}`;
        else {
          const joined = attachChartFormat(primary.document && primary.document.charts, storedChartFormats(pkg.bytes));
          chartFormat = joined.reconciled ? joined.formats : `UNOBSERVABLE:chart-format-stored-join-unreconciled:${joined.reason}`;
        }
      } catch (err) {
        chartFormat = `UNOBSERVABLE:chart-format-stored-read-unavailable:zip read threw: ${err.message}`;
      }
    }
    primary = Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, chartFormat }) });
  }
  // GH #423 U2: read_text's fields[] gain `crossReference` { type, target, switches, result, resultState, resolution } on every REF / PAGEREF / NOTEREF field. The instruction is the live
  // read (type / target / switches never need the package); the CACHED RESULT and the target resolution come from the STORED word/document.xml, additive and fail-closed like read_formatting's
  // noProofRead: no package source / a failed read / a live document that differs from the stored one (cross-reference-xml.cjs's own count + instruction reconcile) leaves every result
  // null with the named reason in `crossReferenceRead`, never a guess.
  // GH #480 U2 A (parent #467, tracker #370, "a mert alapon" -- U1 LIVE finding
  // internal tracker: reject_all_changes/accept_all_changes already restore a table cell / list item
  // correctly in the STORED file, read_text's own per-block reconstruction just never attempted
  // either -- the v1 boundary table-list-revision-view-xml.cjs fills), ADDITIVE on the SAME
  // word/document.xml read as the crossReference attach above -- ONE `readPackage` call for
  // read_text, same shared-pkg pattern as the read_tables branch below (attachRowCellProperties
  // + attachTableStyleEffect off one `pkg`), not two (a second, independent stored-read here
  // was this unit's own first-cut mistake, caught by the EXISTING
  // docx-gh423-u2-cross-reference-read.test.cjs "another operation never fetches the package"
  // regression test -- it counts `readPackage` calls per read_text, and two attaches each doing
  // their own fetch doubled it). Fail-closed like crossReference: no package source / a failed
  // read / a live table-or-list that differs from the stored one leaves `originalRows`/
  // `markupRows`/`originalItems`/`markupItems` absent (textOf's own orNull), the block falls
  // through trackChangesViewsOf's unchanged RAW-fallback branch, named in `originalViewsRead`.
  if (v.operation === 'read_text') {
    primary = await (async () => {
      const attach = (xml, why) => {
        const rec = attachCrossReferences(primary.blocks, xml, why);
        const tlRec = attachTableListRevisionViews(rec.blocks, xml, why);
        return Object.freeze({ ...primary, blocks: tlRec.blocks, document: Object.freeze({ ...primary.document,
          crossReferenceRead: Object.freeze({ source: 'stored-package', scope: 'document-body', reconciled: rec.reconciled, reason: rec.reason, count: rec.count }),
          originalViewsRead: Object.freeze({ source: 'stored-package', scope: 'top-level-tables-and-lists', tablesReconciled: tlRec.tablesReconciled, tablesReason: tlRec.tablesReason, listsReconciled: tlRec.listsReconciled, listsReason: tlRec.listsReason, tableCount: tlRec.tableCount, listCount: tlRec.listCount }) }) });
      };
      const stored = await storedDocumentXmlOf(corePropertiesSource, v.fileId);
      if (stored.reason !== undefined) return attach(null, `stored-read-unavailable: ${stored.reason}`);
      return attach(stored.documentXml, null);
    })();
  }
  // GH #417 U2: read_tables gains per-row `header` (w:tblHeader) / `cantSplit` and per-cell `verticalAlign` / `textDirection`. The live read gives the table GRID, the STORED word/document.xml the four
  // properties (table-row-cell-props-xml.cjs), additive and fail-closed like read_formatting's noProofRead: no package source / a failed read / a live grid that differs from the stored one leaves every
  // property the NAMED `UNOBSERVABLE:stored-package-unreconciled` (never a guessed false / null), the reason in `rowCellPropertiesRead`.
  if (v.operation === 'read_tables' && primary.document && Array.isArray(primary.document.tables)) {
    primary = await (async () => {
      const attach = (xml, stylesXml, why) => {
        const rec = attachRowCellProperties(primary.document.tables, xml, why);
        // GH #417 U3b: the style-resolved `effective` from the SAME stored package read (document.xml + styles.xml), applied on top of the U2 tables
        const eff = attachTableStyleEffect(rec.tables, xml, stylesXml, why);
        return Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, tables: eff.tables,
          rowCellPropertiesRead: Object.freeze({ source: 'stored-package', scope: 'top-level-tables', reconciled: rec.reconciled, reason: rec.reason, tableCount: rec.tableCount }),
          tableStyleEffectRead: Object.freeze({ source: 'stored-package', scope: 'top-level-tables', parts: ['word/document.xml', 'word/styles.xml'], reconciled: eff.reconciled, reason: eff.reason, tableCount: eff.tableCount, limits: TABLE_STYLE_EFFECT_LIMITS }) }) });
      };
      const stored = await storedDocumentXmlOf(corePropertiesSource, v.fileId);
      if (stored.reason !== undefined) return attach(null, null, `stored-read-unavailable: ${stored.reason}`);
      let stylesXml = null;
      try { stylesXml = extractZipEntry(stored.pkg.bytes, 'word/styles.xml'); } catch (err) { stylesXml = null; }
      return attach(stored.documentXml, stylesXml, null);
    })();
  }
  // GH #483 U4: read_formatting's `noProof` field is UNOBSERVABLE through the live engine (U1/U2a
  // LIVE: no public getter, and no internal field at any depth either) -- the SAME stored-package
  // override as read_core_properties/read_note_numbering above, but additive (never a refusal of
  // the WHOLE read: noProof is one field among many this operation reports, unlike the two
  // operations above whose entire purpose IS the stored-only data). A stored-read failure or a
  // live/stored mismatch (reconcileRunNoProof's own strict positional check) leaves every run's
  // noProof exactly as the live read produced it (normally UNOBSERVABLE) -- `noProofRead` names
  // why, so a caller never mistakes "could not reconcile" for "confirmed false".
  if (v.operation === 'read_formatting') {
    primary = await (async () => {
      const unavailable = reason => Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, noProofRead: Object.freeze({ source: 'stored-package', scope: 'direct-run-rpr-only', reconciled: false, reason: `stored-read-unavailable: ${reason}`, evidence: null }) }) });
      // GH #483 follow-up: a throw from the broker package read used to escape to readOnce's outer
      // catch and fail the whole read_formatting call; it now degrades only noProofRead to a named
      // stored-read-unavailable gap, keeping the additive, never-refuse contract of the other reason branches.
      const stored = await storedDocumentXmlOf(corePropertiesSource, v.fileId);
      if (stored.reason !== undefined) return unavailable(stored.reason);
      const rec = reconcileRunNoProof(stored.documentXml, primary.blocks);
      // `evidence` is additive, Object.freeze-safe even when `rec.evidence` is null (the
      // overwhelmingly common, reconciled case).
      return Object.freeze({ ...primary, blocks: rec.blocks, document: Object.freeze({ ...primary.document, noProofRead: Object.freeze({ source: 'stored-package', scope: 'direct-run-rpr-only', reconciled: rec.reconciled, reason: rec.reason, evidence: rec.evidence }) }) });
    })();
  }
  // GH #484 U7: read_comments' own `anchor` field (commentsOfDocument's hard-coded
  // COMMENT_ANCHOR_GAP) is UNOBSERVABLE through the live engine (comment-anchor-xml.cjs's own
  // header -- DS 9.3.5 has no public getter for the commented range) -- the SAME stored-package
  // pattern as read_formatting's noProofRead above, additive PER COMMENT (a comment's other
  // fields -- author/text/quote/... -- are reported regardless of whether its own anchor
  // resolves; never a refusal of the whole read). A stored-read failure degrades EVERY
  // comment's anchor to a named `UNOBSERVABLE:stored-read-unavailable:<reason>` gap;
  // `resolveLiveCommentAnchors` (comment-anchor-xml.cjs) only ever runs once that stored read
  // already succeeded -- see its own header comment for why that order matters (a malformed/
  // absent documentXml degrades silently to CONTAINER_GAP per row, which would misreport a
  // genuine package-read failure as a per-comment anchor gap if called without this check).
  //
  // GH #484 U7d: `list`'s own `.id` is the LIVE-ENGINE comment id (doc.GetAllComments(), never
  // the stored package's own w:id -- comment-anchor-xml.cjs's own `mapToStoredCommentIds`
  // header comment), so this also reads `word/comments.xml` (the stored id<->text/author
  // index `resolveLiveCommentAnchors` maps each row through BEFORE the anchor lookup). A
  // missing/unreadable comments.xml is NOT a whole-read failure here (unlike the two
  // document.xml checks above) -- `resolveLiveCommentAnchors` degrades it to its own named,
  // per-row gap, the same additive-never-refuses promise this whole branch already makes.
  if (v.operation === 'read_comments') {
    primary = await (async () => {
      const list = primary.document && primary.document.comments;
      if (!Array.isArray(list) || list.length === 0) return primary;
      const unavailable = reason => Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, comments: Object.freeze(list.map(c => Object.freeze({ ...c, anchor: `UNOBSERVABLE:stored-read-unavailable:${reason}` }))) }) });
      // Unlike read_formatting's noProofRead branch above, this call IS wrapped: a comment's
      // anchor is one field among many (the SAME additive-never-refuses promise this whole
      // branch makes for a reconcile failure), so a broker exception here must degrade to the
      // SAME named gap every other failure mode already gets, never fail the WHOLE read_comments
      // call the way an uncaught throw here would (propagating to readOnce's own outer catch).
      const stored = await storedDocumentXmlOf(corePropertiesSource, v.fileId);
      if (stored.reason !== undefined) return unavailable(stored.reason);
      let commentsXml;
      try { commentsXml = extractZipEntry(stored.pkg.bytes, 'word/comments.xml'); } catch (err) { commentsXml = null; }
      const resolved = resolveLiveCommentAnchors(stored.documentXml, commentsXml, list, primary.blocks);
      return Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, comments: resolved }) });
    })();
  }
  // GH #480 U2 B (parent #467, tracker #370): `read_tracked_changes`'s
  // `document.storedTableCellRevisions` -- the SAME stored `<w:ins>`/`<w:del>` walk A used
  // (table-list-revision-view-xml.cjs's own `storedTablesWithRevisionsIn`, `cellRevisions`
  // shape: [tableOrdinal][row][col] = {kind,id,author,date,text}[]), attached here so
  // `trackedChangesListOf` (inventory.cjs) can look up the STORED `w:id` behind a table-cell
  // change its own `object.inTable`/`cell` already names (GH #470 v14: the LIVE identifier is
  // document-UNSTABLE across a reload; this one is read from the saved file, never a live
  // re-derivation). Additive, fail-closed: no package / a failed read leaves the field
  // undefined -- `storedTableCellChangeKey` (inventory.cjs) already treats that as "cannot
  // derive", never a guess; table RECONCILIATION against the live grid is intentionally NOT
  // required here (unlike the A-part views attach) -- a wrong table/cell position would simply
  // fail storedTableCellChangeKey's own author/date/id match, never a silently wrong key.
  // GH #480 U3: `document.storedListItemRevisions` (the list-item sibling, [listOrdinal][item]
  // = revisions[]) attached the same way, same fail-closed discipline, for
  // `storedListItemChangeKey`'s lookup behind `object.inList`/`listItem`.
  if (v.operation === 'read_tracked_changes') {
    primary = await (async () => {
      // this branch degrades to the live result on ANY failure of the stored read (as before R2), a non-Error throw included
      let stored;
      try { stored = await storedDocumentXmlOf(corePropertiesSource, v.fileId); } catch { return primary; }
      if (stored.reason !== undefined) return primary;
      const { documentXml } = stored;
      let storedTables;
      try { storedTables = storedTablesWithRevisionsIn(documentXml); } catch { return primary; }
      const storedTableCellRevisions = storedTables.map(t => t.rows.map(r => r.cells.map(c => (c.hasNested ? [] : c.revisions))));
      // GH #480 U3: the list-item sibling of storedTableCellRevisions above -- the SAME stored
      // walk (storedListsWithRevisionsIn, [listOrdinal][item] = revisions[]), for
      // storedListItemChangeKey (inventory.cjs) to look up the STORED w:id behind a list-item
      // change its own `object.inList`/`listItem` now names. A failed list walk leaves the
      // field undefined (never a guess, and never discards the table attach above, which
      // already succeeded independently).
      let storedListItemRevisions;
      try { storedListItemRevisions = storedListsWithRevisionsIn(documentXml).map(l => l.items.map(it => it.revisions)); } catch { storedListItemRevisions = undefined; }
      return Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, storedTableCellRevisions, ...(storedListItemRevisions ? { storedListItemRevisions } : {}) }) });
    })();
  }
  // GH #440 U2 kor4 (decision B, zero, the D point -- "merd az ALAKZATON is"):
  // read_shapes' hAlign/vAlign, reconciled the SAME way as read_images above, against the
  // stored word/document.xml wp:align. docx-shapes-read.cjs covers the BODY only (no `part`
  // field, unlike images) -- every floating (drawingType === 'anchor') row is in scope.
  if (v.operation === 'read_shapes' && Array.isArray(primary.document && primary.document.shapes)) {
    primary = await (async () => {
      const shapes = primary.document.shapes;
      const floatingIdx = [];
      shapes.forEach((row, i) => { if (row.drawingType === 'anchor') floatingIdx.push(i); });
      const attach = (xml, why) => {
        // GH #447/#448 kor4: `'shape'` -- same family filter as the read_images block above,
        // required on any mixed document (see image-shape-zorder-xml.cjs's own header).
        const { next: nextShapes, rec, zRec } = reconcileFloatingRows(shapes, floatingIdx, xml, why, 'shape');
        return Object.freeze({ ...primary, document: Object.freeze({ ...primary.document, shapes: Object.freeze(nextShapes),
          shapePlacementAlignRead: Object.freeze({ source: 'stored-package', scope: 'body-floating', reconciled: rec.reconciled, reason: rec.reason, count: rec.count }),
          shapeZOrderRead: Object.freeze({ source: 'stored-package', scope: 'body-floating', reconciled: zRec.reconciled, reason: zRec.reason, count: zRec.count }) }) });
      };
      const stored = await storedDocumentXmlOf(corePropertiesSource, v.fileId);
      if (stored.reason !== undefined) return attach(null, `stored-read-unavailable: ${stored.reason}`);
      return attach(stored.documentXml, null);
    })();
  }
  return { primary };
}

module.exports = { FORMAT, enrichDocxRead };
