'use strict';

/**
 * GH #484 U2 (Follow-up of #372): per-comment anchor POSITION, read from the SAVED package only
 * (`word/document.xml` + the family parts: header/footer/footnote/endnote) -- `read_comments`'s
 * own `anchor` field is a NAMED gap (`UNOBSERVABLE:no-public-anchor-getter`, read-tools.cjs:1117)
 * because DS 9.3.5 has no public getter for the commented range (docs/GH269-DOCX-COMMENTS-READ-
 * WRITE-RESEARCH.md section 2, reconfirmed by GH #372's own LIVE probe: `ApiComment.GetPosition()`
 * is an x/y PAGE coordinate, never a document-structural one). The real anchor is the
 * `<w:commentRangeStart/End w:id>` pair, which this module reads directly -- the SAME shape
 * `noproof-xml.cjs`/`note-numbering-xml.cjs` already use (a pure parser over raw XML, never a
 * live-engine call).
 *
 * THIS MODULE DOES NOT RESOLVE A read_text/inventory BLOCK INDEX -- it extracts only what the
 * stored XML can prove on its own: the anchor paragraph's own text, which occurrence of that EXACT text it is among every paragraph in
 * the document (document order, 0-based), the character offset of the anchor's own start within
 * that paragraph's own text, and the structural container the paragraph sits in (`body` |
 * `table-cell` | `list-item`; a NAMED gap if no enclosing paragraph is found at all). Joining this
 * to the product's OWN `read_text`/inventory blocks (its own, already-measured text identification,
 * never a re-implementation of its block-collapsing logic) is `resolveAnchorBlockPosition`, below --
 * a SEPARATE, pure function, so the two implementations of "which block is this" can never drift
 * apart silently.
 *
 * SEMANTIC BOUNDARY (name this in every answer that uses it, the same convention
 * `read_note_numbering` already carries): the anchor comes from the STORED (saved) state. An
 * unsaved, in-session edit is invisible to it -- this module never opens or reads a live document.
 */

const { unescapeXmlString: unescapeXml } = require('../../shared/xml-entities.cjs');
const norm = value => String(value ?? '').replace(/\s+/g, ' ').trim();
const textOf = xml => [...String(xml || '').matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g)].map(m => unescapeXml(m[1])).join('');

/** every `<w:p ...>...</w:p>` span in `xml`, in document order, with its own [start,end) byte
 * range, extracted text (unescaped `<w:t>` concatenation, matching `read_text`'s own convention),
 * and structural container -- `list-item` if the paragraph's own `<w:pPr>` carries a DIRECT
 * `<w:numPr>` (the ECMA-376 way a paragraph becomes a list item -- there is no wrapping list
 * element), else `table-cell` if the paragraph's own start position falls inside an open
 * `<w:tc>...</w:tc>` span (tracked by a simple open/close depth walk -- `<w:tc>` is never
 * self-closing), else `body`.
 *
 * KNOWN LIMIT (this module reads `documentXml` ALONE, never `word/styles.xml`): a paragraph whose
 * numbering comes from its PARAGRAPH STYLE's own `<w:pPr><w:numPr>` (a `<w:pStyle w:val="...">`
 * reference to a style defined with numbering, rather than a direct `<w:numPr>` on the paragraph
 * itself) is classified `body` here, even though the live engine genuinely renders it as a list
 * item -- confirmed live, GH #484 U5: a style-numbered paragraph's own `container` read `body`
 * while `resolveAnchorBlockPosition` (below) still resolved it correctly against a `kind:'list'`
 * block (the JOIN is unaffected; only THIS field undercounts). Resolving a style-inherited numPr
 * would need the paragraph's OWN style chain (its `basedOn` ancestry) cross-referenced against
 * `styles.xml`, which this function does not have -- a caller that needs to know "is this
 * genuinely a list item, including style-inherited numbering" must not rely on `container` alone. */
function storedParagraphSpans(xml) {
  const doc = String(xml || '');
  const tcEvents = [];
  for (const m of doc.matchAll(/<w:tc\b[^>]*>/g)) tcEvents.push({ pos: m.index, delta: 1 });
  for (const m of doc.matchAll(/<\/w:tc>/g)) tcEvents.push({ pos: m.index, delta: -1 });
  tcEvents.sort((a, b) => a.pos - b.pos);
  const tcDepthAt = pos => {
    let depth = 0;
    for (const e of tcEvents) { if (e.pos > pos) break; depth += e.delta; }
    return depth;
  };
  const spans = [];
  for (const m of doc.matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)) {
    const start = m.index;
    const end = start + m[0].length;
    const pPr = (m[0].match(/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/) || [''])[0];
    const isListItem = /<w:numPr\b/.test(pPr);
    const container = isListItem ? 'list-item' : (tcDepthAt(start) > 0 ? 'table-cell' : 'body');
    spans.push({ start, end, text: norm(textOf(m[0])), container });
  }
  return spans;
}

/** the comment ids with a `<w:commentRangeStart>` in `xml` -> that marker's own start byte
 * position (the FIRST match only, matching `docx-comments-probe.live.cjs`'s own `anchorOf`
 * precedent -- `w:id` is unique per comment within one part, so this never ambiguates). */
function commentRangeStarts(xml) {
  const doc = String(xml || '');
  const out = new Map();
  for (const m of doc.matchAll(/<w:commentRangeStart\b[^>]*\bw:id="([^"]*)"/g)) if (!out.has(m[1])) out.set(m[1], m.index);
  return out;
}

/** the SIBLING of `commentRangeStarts` for `<w:commentRangeEnd>` -- same FIRST-match-only
 * convention, same reason (`w:id` unique per comment within one part). */
function commentRangeEnds(xml) {
  const doc = String(xml || '');
  const out = new Map();
  for (const m of doc.matchAll(/<w:commentRangeEnd\b[^>]*\bw:id="([^"]*)"/g)) if (!out.has(m[1])) out.set(m[1], m.index);
  return out;
}

/** the anchor TEXT of comment `id` -- the quoted text between its own `<w:commentRangeStart/End>`
 * pair (the SAME extraction `docx-comments-probe.live.cjs`'s own `anchorOf` already proved live);
 * `null` if either marker, or a well-ordered pair, is missing. */
function anchorTextOf(xml, id) {
  const doc = String(xml || '');
  const s = doc.search(new RegExp(`<w:commentRangeStart\\b[^>]*w:id="${id}"`));
  const e = doc.search(new RegExp(`<w:commentRangeEnd\\b[^>]*w:id="${id}"`));
  return s >= 0 && e > s ? textOf(doc.slice(s, e)) : null;
}

const CONTAINER_GAP = 'UNOBSERVABLE:no-enclosing-paragraph';
/** GH #484 U7: the comment's OWN `<w:commentRangeEnd>` is either missing, or falls outside the
 * SAME paragraph span its `<w:commentRangeStart>` was found in (a cross-paragraph anchor, or a
 * malformed end-before-start pair) -- `charOffsetEndInParagraph` is `null` in this case, never a
 * guessed value derived from `anchorText`'s own length alone (that length is measured from the
 * RAW, un-renormalized text between the two markers, so it stays correct for the single-paragraph
 * case, but silently wrong across a paragraph boundary the module never walked). */
const ANCHOR_SPAN_GAP = 'UNOBSERVABLE:anchor-end-marker-outside-start-paragraph';

/**
 * Every comment-anchor position `storedCommentAnchors` can prove from `documentXml` alone, for
 * every `id` present in `commentIds` (the caller's own, already-read comment id list -- this
 * module never re-derives WHICH comments exist, only WHERE one with a known id is anchored).
 * `part` (default `'body'`) is a caller-supplied label (`'body' | 'header:<n>' | 'footer:<n>' |
 * 'footnote' | 'endnote'`) -- this module reads ONE XML part at a time and never infers which
 * part it was given, the SAME convention `read_images`'s own `part` field already uses.
 *
 * Per id: `{ id, part, anchorText, paragraphText, ordinalAmongSameText, charOffsetInParagraph,
 * charOffsetEndInParagraph, container }`. `container` is `CONTAINER_GAP` (never a guess) when no
 * `<w:p>` span contains the marker's own start position -- `ordinalAmongSameText`/
 * `charOffsetInParagraph`/`charOffsetEndInParagraph`/`paragraphText` are `null` in that case too,
 * named by the SAME gap, not independently guessed. `charOffsetEndInParagraph` is independently
 * `null` (`container` still a real value) when the end marker cannot be proven to sit in that
 * SAME paragraph -- see `ANCHOR_SPAN_GAP`'s own header comment. `container` itself names only
 * DIRECT `<w:numPr>`/`<w:tc>` nesting -- see `storedParagraphSpans`'s own "KNOWN LIMIT" header
 * comment for the style-inherited-numbering case it does not detect.
 */
function storedCommentAnchors(documentXml, commentIds, part) {
  const doc = String(documentXml || '');
  const spans = storedParagraphSpans(doc);
  const starts = commentRangeStarts(doc);
  const ends = commentRangeEnds(doc);
  // the TOTAL count of this exact text across every paragraph span, document-wide -- the
  // cross-check `resolveAnchorBlockPosition` needs (an ordinal alone cannot tell "enough
  // candidates happen to exist" apart from "this is genuinely the same set on both sides").
  const totalCountOfText = text => spans.reduce((n, sp) => n + (sp.text === text ? 1 : 0), 0);
  const ordinalAt = (spanIdx, text) => {
    // the ordinal among EVERY paragraph of this exact text, document order, up to and including
    // this span -- computed once per distinct span index so repeated lookups for the SAME anchor
    // (two comments in the same paragraph) still agree.
    let count = 0;
    for (let i = 0; i <= spanIdx; i += 1) if (spans[i].text === text) count += 1;
    return count - 1;
  };
  return (Array.isArray(commentIds) ? commentIds : []).map(id => {
    const s = starts.has(id) ? starts.get(id) : -1;
    const anchorText = anchorTextOf(doc, id);
    if (s < 0) return { id, part: part || 'body', anchorText, paragraphText: null, ordinalAmongSameText: null, totalOccurrencesOfText: null, charOffsetInParagraph: null, charOffsetEndInParagraph: null, container: CONTAINER_GAP };
    const spanIdx = spans.findIndex(sp => sp.start <= s && s < sp.end);
    if (spanIdx === -1) return { id, part: part || 'body', anchorText, paragraphText: null, ordinalAmongSameText: null, totalOccurrencesOfText: null, charOffsetInParagraph: null, charOffsetEndInParagraph: null, container: CONTAINER_GAP };
    const span = spans[spanIdx];
    const charOffsetInParagraph = textOf(doc.slice(span.start, s)).length;
    const e = ends.has(id) ? ends.get(id) : -1;
    const charOffsetEndInParagraph = (e > s && span.start <= e && e < span.end) ? textOf(doc.slice(span.start, e)).length : null;
    return {
      id, part: part || 'body', anchorText, paragraphText: span.text,
      ordinalAmongSameText: ordinalAt(spanIdx, span.text), totalOccurrencesOfText: totalCountOfText(span.text),
      charOffsetInParagraph, charOffsetEndInParagraph, container: span.container,
    };
  });
}

const ANCHOR_AMBIGUOUS = 'UNOBSERVABLE:anchor-position-ambiguous';

/** a list item / table cell entry's own text, under EITHER shape `read_text`'s own projection can
 * hand this function: a PLAIN STRING (read-tools.cjs's `read_text` -- `items: b.items.map(i =>
 * i.text)`, `rows: b.rows.map(r => r.map(c => c.text))`, both ALREADY flattened to the text
 * itself) or an OBJECT carrying its own `.text` (every OTHER caller this module has, e.g. a raw
 * inventory block before `read_text`'s own projection runs). v1 of this join assumed the object
 * shape unconditionally -- `cell.text`/`item.text` on a plain string is always `undefined`, so
 * EVERY table-cell/list-item candidate silently carried an empty text and never matched, no
 * matter how unique the anchor's own text was -- a LIVE-measured finding, fixed here. `null`/
 * `undefined` itself (not a string, not an object) stays `null`, never coerced to `''` here (the
 * caller's own `norm()` does
 * that uniformly for every candidate, matching how it already treats a missing `.text`). */
const textOfEntry = entry => (typeof entry === 'string' ? entry : (entry && typeof entry === 'object' ? entry.text : null));

/**
 * Joins ONE `storedCommentAnchors` row to the product's OWN already-measured `read_text`/
 * inventory `blocks` (the exact shape `read-tools.cjs`'s `read_text` projection already builds
 * from -- `{kind:'heading'|'paragraph', text}` / `{kind:'list', items:[string]}` /
 * `{kind:'table', rows:[[string]]}` -- ALREADY flattened list items/table cells to their own bare
 * text, not `{text}` objects, see `textOfEntry`'s own header comment above for why that matters --
 * in document order) -- by TEXT, never by re-deriving the
 * block-collapsing logic a second time (two independent implementations of
 * "which block is this" can drift apart silently). Builds ONE flat, document-ordered candidate
 * list (a body paragraph/heading is one candidate; EVERY list item and EVERY table cell is its
 * OWN candidate, in their own natural order) and matches `anchor.paragraphText` against it at
 * `anchor.ordinalAmongSameText` -- but ONLY if the candidate list's OWN count of that exact text
 * agrees with the stored-XML side's count (the cross-check that catches a structural mismatch,
 * e.g. a paragraph the HTML projection collapsed or skipped, rather than silently picking the
 * wrong one). Returns `{ anchorBlockIndex, anchorSubPosition, resolution }`, where `resolution`
 * is `'resolved'` or `ANCHOR_AMBIGUOUS` -- named, never a guessed index, whenever the candidate
 * list's own count of `anchor.paragraphText` does not EXACTLY equal `anchor.totalOccurrencesOfText`
 * (the stored-XML side's own count of the same text): a mismatch means the two sides disagree on
 * how many paragraphs share this text at all, so picking "the one at this ordinal" would be a
 * guess dressed as a measurement, not a resolution.
 */
function resolveAnchorBlockPosition(anchor, blocks) {
  if (!anchor || anchor.container === CONTAINER_GAP || typeof anchor.paragraphText !== 'string') {
    return { anchorBlockIndex: null, anchorSubPosition: null, resolution: ANCHOR_AMBIGUOUS };
  }
  const candidates = [];
  (Array.isArray(blocks) ? blocks : []).forEach((b, blockIndex) => {
    if (b && (b.kind === 'heading' || b.kind === 'paragraph')) candidates.push({ text: norm(b.text), blockIndex, subPosition: null });
    else if (b && b.kind === 'list') (b.items || []).forEach((item, itemIndex) => candidates.push({ text: norm(textOfEntry(item)), blockIndex, subPosition: { item: itemIndex } }));
    else if (b && b.kind === 'table') (b.rows || []).forEach((row, row_) => (row || []).forEach((cell, col) => candidates.push({ text: norm(textOfEntry(cell)), blockIndex, subPosition: { row: row_, col } })));
  });
  const matches = candidates.filter(c => c.text === anchor.paragraphText);
  if (matches.length === 0 || anchor.ordinalAmongSameText == null || anchor.ordinalAmongSameText >= matches.length || matches.length !== anchor.totalOccurrencesOfText) {
    return { anchorBlockIndex: null, anchorSubPosition: null, resolution: ANCHOR_AMBIGUOUS };
  }
  const hit = matches[anchor.ordinalAmongSameText];
  return { anchorBlockIndex: hit.blockIndex, anchorSubPosition: hit.subPosition, resolution: 'resolved' };
}

/**
 * GH #484 U7: `read_comments`'s own per-comment `anchor` field (read-tools.cjs's
 * `commentsOfDocument` -- a hard-coded `COMMENT_ANCHOR_GAP` string before this unit). Wires
 * `storedCommentAnchors` + `resolveAnchorBlockPosition` (both above, U2, UNCHANGED) into ONE
 * per-comment decision, additive to `comments` (every OTHER field of a row is passed through
 * unchanged) and NEVER a guess: each row's `anchor` becomes either the resolved object
 * `{ source: 'stored-package', blockIndex, subPosition, charStart, charEnd, text }` or one of the
 * named gap strings below, chosen by which measurement first failed to prove a position --
 * `CONTAINER_GAP` (no enclosing paragraph for the comment's own start marker), `ANCHOR_SPAN_GAP`
 * (the end marker is not provably inside that SAME paragraph), or `ANCHOR_AMBIGUOUS` (the stored
 * side and the product's own already-measured `blocks` disagree on how many paragraphs share the
 * anchor's text, `resolveAnchorBlockPosition`'s own cross-check). `comments`/`documentXml` are
 * read-only; this never calls back into `blocks` to mutate it (the SAME one-way join
 * `resolveAnchorBlockPosition` already makes).
 *
 * This function assumes the caller already confirmed the stored package itself is readable (its
 * own `stored-read-unavailable:<reason>` gap, read-tools.cjs's wiring, same family as
 * `reconcileRunNoProof`'s own `readFailed`/`unavailable` branch) -- a malformed/absent
 * `documentXml` here degrades EVERY row to `CONTAINER_GAP` (an empty `storedParagraphSpans`,
 * never a thrown error), which would misreport a genuine package-read failure as a per-comment
 * anchor gap; the caller's own stored-read check must run FIRST.
 */
function resolveCommentAnchors(documentXml, comments, blocks) {
  const list = Array.isArray(comments) ? comments : [];
  const anchors = storedCommentAnchors(documentXml, list.map(c => c.id), 'body');
  const byId = new Map(anchors.map(a => [a.id, a]));
  return Object.freeze(list.map(c => {
    const anchor = byId.get(c.id);
    let anchorField;
    if (!anchor || anchor.container === CONTAINER_GAP) {
      anchorField = CONTAINER_GAP;
    } else if (typeof anchor.charOffsetEndInParagraph !== 'number') {
      anchorField = ANCHOR_SPAN_GAP;
    } else {
      const { anchorBlockIndex, anchorSubPosition, resolution } = resolveAnchorBlockPosition(anchor, blocks);
      anchorField = resolution === 'resolved'
        ? Object.freeze({ source: 'stored-package', blockIndex: anchorBlockIndex, subPosition: anchorSubPosition, charStart: anchor.charOffsetInParagraph, charEnd: anchor.charOffsetEndInParagraph, text: anchor.paragraphText })
        : ANCHOR_AMBIGUOUS;
    }
    return Object.freeze({ ...c, anchor: anchorField });
  }));
}

const NO_STORED_COMMENTS_PART_GAP = 'UNOBSERVABLE:no-stored-comments-part';
const NO_STORED_MATCH_GAP = 'UNOBSERVABLE:no-stored-comment-for-row';
const AMBIGUOUS_STORED_MATCH_GAP = 'UNOBSERVABLE:ambiguous-stored-comment-match';

/** every `<w:comment w:id w:author>` entry in `word/comments.xml`, as `{ id, author, text }` --
 * `author` is `null` when the entry carries no `w:author` attribute (never coerced to `''`, so a
 * caller matching against a comment row's own `author` tells "no attribute" apart from "empty
 * name"). `text` is the SAME `<w:t>` concatenation + whitespace-normalize every other text
 * comparison in this module uses (`textOf` + `norm`), so a stored comment's text is compared on
 * the SAME terms as a live-engine row's own `.text`. */
function storedCommentsIndex(commentsXml) {
  const doc = String(commentsXml || '');
  const out = [];
  for (const m of doc.matchAll(/<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g)) {
    const idMatch = m[1].match(/\bw:id="([^"]*)"/);
    if (!idMatch) continue;
    const authorMatch = m[1].match(/\bw:author="([^"]*)"/);
    out.push({ id: idMatch[1], author: authorMatch ? unescapeXml(authorMatch[1]) : null, text: norm(textOf(m[2])) });
  }
  return out;
}

/**
 * GH #484 U7d: the live-engine's own comment id (`doc.GetAllComments()`, what `read_comments`
 * actually has) is SESSION-LOCAL, generated at load time, and is NEVER the same namespace as the
 * STORED package's own `w:id` the `<w:commentRangeStart/End>` markers carry -- the SAME mismatch
 * GH #306b already proved for `docPr.id`. A caller holding live-engine ids therefore cannot hand
 * them to `storedCommentAnchors`/`resolveCommentAnchors` directly: `starts.has(id)` is always
 * false, and EVERY row silently degrades to `CONTAINER_GAP` -- which misreports "the id never
 * matched anything" as "no enclosing paragraph", the LIVE finding this unit fixes (GH #484 U7
 * LIVE run on prod DS /7: all 9 rows CONTAINER_GAP, none of them actually unanchored).
 *
 * Maps each row (needs `.text`, and `.author` when available) to the ONE stored comment in
 * `commentsXml` sharing that exact text and author -- never falling back to the row's own
 * (live-engine) id for the lookup. Per row: `{ storedId, mapGap }`, `storedId` non-null only when
 * the match is exactly one; `mapGap` is one of:
 *   `NO_STORED_COMMENTS_PART_GAP`  -- `commentsXml` itself is null/unreadable (the whole part is
 *     missing from the package, not a defect of any one row)
 *   `NO_STORED_MATCH_GAP`          -- no stored comment shares this row's own text+author
 *   `AMBIGUOUS_STORED_MATCH_GAP`   -- MORE THAN ONE stored comment shares it (e.g. two identical
 *     comments by the same author) -- picking one would be a guess dressed as a match
 */
function mapToStoredCommentIds(commentsXml, rows) {
  const list = Array.isArray(rows) ? rows : [];
  if (commentsXml === null || typeof commentsXml === 'undefined') {
    return list.map(() => ({ storedId: null, mapGap: NO_STORED_COMMENTS_PART_GAP }));
  }
  const stored = storedCommentsIndex(commentsXml);
  return list.map(row => {
    const text = norm(row && row.text);
    const author = row && typeof row.author !== 'undefined' ? row.author : null;
    const matches = stored.filter(s => s.text === text && s.author === author);
    if (matches.length === 0) return { storedId: null, mapGap: NO_STORED_MATCH_GAP };
    if (matches.length > 1) return { storedId: null, mapGap: AMBIGUOUS_STORED_MATCH_GAP };
    return { storedId: matches[0].id, mapGap: null };
  });
}

/**
 * GH #484 U7d: the integration point a caller holding LIVE-ENGINE comment ids actually needs --
 * `mapToStoredCommentIds` first, THEN `resolveCommentAnchors` (UNCHANGED above; its own id
 * contract stays the stored one). Every row's OWN (live-engine) `id` is restored on the way out
 * (never the stored id a caller never asked for); a row whose id could not be mapped gets its OWN
 * named `mapGap` as `anchor`, in place of whatever `resolveCommentAnchors` would otherwise have
 * produced from a lookup key that was never going to match (always `CONTAINER_GAP` -- see
 * `mapToStoredCommentIds`'s own header comment for why that would misreport the defect).
 */
function resolveLiveCommentAnchors(documentXml, commentsXml, comments, blocks) {
  const list = Array.isArray(comments) ? comments : [];
  const idMap = mapToStoredCommentIds(commentsXml, list);
  // an unmappable row still needs a lookup key `storedCommentAnchors` cannot confuse with a real
  // stored id -- the per-index sentinel guarantees that (never collides with an actual w:id), and
  // its CONTAINER_GAP result is discarded below in favor of the row's OWN, more specific mapGap.
  const remapped = list.map((c, i) => ({ ...c, id: idMap[i].storedId != null ? idMap[i].storedId : `__unmapped_${i}__` }));
  const resolved = resolveCommentAnchors(documentXml, remapped, blocks);
  return Object.freeze(resolved.map((row, i) => Object.freeze({ ...row, id: list[i].id, anchor: idMap[i].mapGap || row.anchor })));
}

module.exports = {
  storedCommentAnchors, resolveAnchorBlockPosition, resolveCommentAnchors, resolveLiveCommentAnchors,
  mapToStoredCommentIds, storedCommentsIndex, storedParagraphSpans, anchorTextOf, textOfEntry,
  CONTAINER_GAP, ANCHOR_SPAN_GAP, ANCHOR_AMBIGUOUS, NO_STORED_COMMENTS_PART_GAP, NO_STORED_MATCH_GAP, AMBIGUOUS_STORED_MATCH_GAP,
};
