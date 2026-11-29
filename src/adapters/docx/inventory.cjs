'use strict';

const crypto = require('node:crypto');

/**
 * DOCX live inventory normalization (M2 `normalizeInventory`) and stable semantic locators.
 *
 * EXTRACT_SEMANTICS from the source (read-only):
 *   coedit-docx-inventory.cjs:inventoryFromHtml   block model: heading / paragraph / list / table
 *   docx-targeting.cjs:decorateStableLocators:33  fingerprint, headingPath, context {before, after}
 *
 * INPUT is the driver's LIVE payload: `{ html, paragraphs: [{ text, props, format, runs }] }`. `html` is the
 * editor's own projection (pluginMethod_GetFileHTML); `paragraphs` are run properties read by the
 * driver's READ-ONLY property query. No package input: the LIVE projection is the primary and only
 * targeting authority here (M4 brief point 8, "no package-first targeting").
 *
 * What is deliberately NOT carried over:
 *   - package heading promotion (source promotePackageHeadingSemantics): a `kind` that flips with
 *     whether the package was read would make the rewrite retry identity read-dependent. `kind`
 *     comes from the LIVE HTML tag only. Package heading semantics, if a family needs them, arrive
 *     through the M2 enrichment hook as additive, non-authoritative evidence.
 *   - any physical index as identity: `index` is kept as a HINT for evidence, never for targeting.
 */

function norm(value) {
  return String(value ?? '').replace(/\s+/g, ' ').trim();
}

// GH #317: `norm` with one difference -- a TAB survives (a real <w:tab/> in a header/footer paragraph is
// content the caller wrote, not layout whitespace). Every other whitespace run still becomes one space.
function normKeepTabs(value) {
  return String(value ?? '').replace(/[^\S\t]+/g, ' ').replace(/^ +/, '').replace(/ +$/, '');
}

function decodeHtml(s) {
  return String(s || '')
    .replace(/&nbsp;/gi, ' ').replace(/&amp;/gi, '&').replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>').replace(/&quot;/gi, '"').replace(/&#39;/gi, "'");
}

function stripTags(s) {
  return decodeHtml(String(s || '').replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]*>/g, ''));
}

function attr(tag, name) {
  const m = String(tag).match(new RegExp(`\\b${name}\\s*=\\s*["']([^"']*)["']`, 'i'));
  return m ? decodeHtml(m[1]) : null;
}

/**
 * Wave 3: the editor projection renders a FOOTNOTE as a reference anchor inside its paragraph
 * (`<a style="mso-footnote-id:ftnN" href="#_ftnN" ...>[N]</a>`) and its body in a trailing
 * `<div style="mso-element:footnote-list">` whose `<p class="MsoFootnoteText">` would otherwise
 * parse as extra paragraphs (measured live 2026-09-24, rich probe 3). Both are representation, not
 * document text: the anchor is removed from the paragraph and the list from the block stream. The
 * notes themselves are read through the driver's document read. Endnotes are not projected at all
 * (same probe: no marker, no list), so there is nothing to strip for them.
 */
function stripFootnoteProjection(html) {
  let s = String(html || '').replace(/<a\b[^>]*mso-footnote-id[^>]*>[\s\S]*?<\/a>/gi, '');
  for (;;) {
    const start = s.search(/<div\b[^>]*mso-element:\s*footnote-list[^>]*>/i);
    if (start < 0) return s;
    const re = /<\/?div\b[^>]*>/gi;
    re.lastIndex = start;
    let depth = 0;
    let end = -1;
    let m;
    while ((m = re.exec(s))) {
      depth += m[0][1] === '/' ? -1 : 1;
      if (depth === 0) { end = re.lastIndex; break; }
    }
    if (end < 0) return s.slice(0, start); // an unbalanced list runs to the end: nothing after it is body text
    s = s.slice(0, start) + s.slice(end);
  }
}

// The index just past the </table> that closes the <table> opened at `start` -- depth-aware, so a NESTED table's own </table> does not end the
// outer one (gnl3a LIVE: the lazy match ended the holding table there, and its remaining rows read as paragraphs OUTSIDE the tables). -1 if unbalanced.
function tableEnd(html, start) {
  const re = /<(\/?)table\b[^>]*>/gi;
  re.lastIndex = start;
  let depth = 0;
  let m;
  while ((m = re.exec(html))) { depth += m[1] ? -1 : 1; if (depth === 0) return re.lastIndex; }
  return -1;
}

// `inner` with every nested <table>...</table> replaced by a placeholder, so the row/cell matching sees only THIS table's own rows; `restore`
// puts the nested HTML back (a holding cell's text keeps the nested table's text, as the driver's cell text does).
function maskNestedTables(inner) {
  const saved = [];
  let out = '';
  let from = 0;
  const re = /<table\b[^>]*>/gi;
  let m;
  while ((m = re.exec(inner))) {
    const end = tableEnd(inner, m.index);
    if (end < 0) break;
    out += `${inner.slice(from, m.index)}\u0000${saved.length}\u0000`;
    saved.push(inner.slice(m.index, end));
    from = end;
    re.lastIndex = end;
  }
  return { masked: out + inner.slice(from), restore: x => x.replace(/\u0000(\d+)\u0000/g, (_, k) => saved[Number(k)]) };
}

function parseBlocks(html) {
  const blocks = [];
  const source = String(html || '');
  const blockRe = /<(h[1-6]|p|ul|ol|table)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
  let m;
  while ((m = blockRe.exec(source))) {
    const tag = m[1].toLowerCase();
    let inner = m[3] || '';
    let restore = x => x;
    if (tag === 'table') {
      const end = tableEnd(source, m.index);
      if (end > 0) {
        const whole = source.slice(m.index, end);
        ({ masked: inner, restore } = maskNestedTables(whole.slice(whole.indexOf('>') + 1, whole.lastIndexOf('</'))));
        blockRe.lastIndex = end;
      }
    }
    if (/^h[1-6]$/.test(tag)) {
      blocks.push({ kind: 'heading', level: Number(tag.slice(1)), text: stripTags(inner) });
    } else if (tag === 'p') {
      blocks.push({ kind: 'paragraph', text: stripTags(inner), style: attr(m[2], 'style') });
    } else if (tag === 'ul' || tag === 'ol') {
      const items = [];
      const liRe = /<li\b[^>]*>([\s\S]*?)<\/li>/gi;
      let li;
      while ((li = liRe.exec(inner))) items.push({ text: stripTags(li[1]) });
      blocks.push({ kind: 'list', ordered: tag === 'ol', items });
    } else {
      const rows = [];
      const rowRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
      let r;
      while ((r = rowRe.exec(inner))) {
        const cells = [];
        const cellRe = /<(td|th)\b[^>]*>([\s\S]*?)<\/\1>/gi;
        let c;
        // Wave 4a: the cell's grid spans as projected (a merged cell renders colspan, table probe 1; rowspan read the same way)
        // M5 (row 14): a row's grid gap (w:gridAfter) is projected as an extra, EMPTY cell marked
        // `mso-cell-special:placeholder` that the driver read does not have (gridAfter probe, run
        // ...fcd2df); flagged here, reconciled only by the column family -- absent on every other cell
        while ((c = cellRe.exec(r[1]))) {
          const cell = { text: stripTags(restore(c[2])), span: Number(attr(c[0], 'colspan') || 1), rowspan: Number(attr(c[0], 'rowspan') || 1) };
          if (/mso-cell-special\s*:\s*placeholder/i.test(attr(c[0], 'style') || '')) cell.placeholder = true;
          cells.push(cell);
        }
        rows.push(cells);
      }
      blocks.push({ kind: 'table', rows });
    }
  }
  return blocks;
}

function blockText(block) {
  if (!block) return '';
  if (block.kind === 'list') return norm((block.items || []).map(x => x.text).join(' '));
  if (block.kind === 'table') return norm((block.rows || []).flat().map(x => x.text).join(' '));
  return norm(block.text);
}

// GH #422 v9 (the card's own LIVE DIAG2 measurement on a real DS): a TOC entry's own rendered text is
// "<heading text><tab><page number>\r\n" -- this extracts just the heading-text portion, the ONLY
// part stable across a page-number-only refresh (and across the two different text sources
// `table-of-contents.cjs`'s verifyPrimitive and the `block.toc` marker below compare: the live
// GetContent() walk vs the HTML-parsed block text). Strips the trailing CRLF, then everything
// from the LAST tab onward (never the first -- a heading could itself contain a tab). An entry
// that reduces to the empty string (the TOC's own trailing blank line, confirmed on a real DS)
// returns `null`, never an empty-string "match" -- an entry that carries NO tab at all (should
// not occur on a real document, but never assumed) returns its own text unchanged.
function tocEntryHeadingText(entry) {
  const s = String(entry ?? '').replace(/[\r\n]+$/, '');
  if (s === '') return null;
  const lastTab = s.lastIndexOf('\t');
  return lastTab >= 0 ? s.slice(0, lastTab) : s;
}

function snippet(value, max = 80) {
  const s = norm(value);
  return s.length <= max ? s : s.slice(0, max);
}

function shortHash(value) {
  return crypto.createHash('sha256').update(String(value)).digest('hex').slice(0, 16);
}

/** Stable semantic locator per block (source docx-targeting.cjs:33-59, same field meaning). */
function decorate(blocks) {
  const stack = [];
  for (let i = 0; i < blocks.length; i += 1) {
    const block = blocks[i];
    if (block.kind === 'heading') {
      while (stack.length && stack[stack.length - 1].level >= block.level) stack.pop();
      stack.push({ level: block.level, text: norm(block.text) });
    }
    const headingPath = stack.map(x => ({ ...x }));
    const key = headingPath.map(h => `${h.level}:${h.text}`).join(' > ');
    block.index = i; // a HINT for evidence only -- never used to target
    block.locator = Object.freeze({
      version: 1,
      kind: block.kind,
      fingerprint: shortHash(`${block.kind}|${key}|${blockText(block)}`),
      headingPath,
      text: block.kind === 'table' ? null : norm(block.text),
      context: Object.freeze({
        before: i > 0 ? snippet(blockText(blocks[i - 1])) : '',
        after: i + 1 < blocks.length ? snippet(blockText(blocks[i + 1])) : '',
      }),
    });
  }
  return blocks;
}

/**
 * Positional attach (building on the LIVE read probe's own measurement):
 * the flattened sequence of HTML-projection units that correspond, ONE PER ENTRY, to the raw
 * `payload.paragraphs` array the driver's top-level walk builds -- read from the driver's own
 * source, not assumed:
 *   docx-driver.cjs:610-613 -- `for (let i = 0; i < n; i += 1) { const el = doc.GetElement(i); if
 *   (!el || ... || el.GetClassType() !== 'paragraph') continue; const text = ...; if
 *   (!text.trim()) continue; ...`. TWO filters, nothing else: (a) only a TOP-LEVEL element whose
 *   own `GetClassType()` is 'paragraph' is visited at all -- a top-level 'table' element is
 *   skipped outright, and this walk never recurses into a table's own cells (the cell-local read
 *   is a SEPARATE, nested shape, docx-driver.cjs:1273-1294, `content.GetElement(i)` inside a
 *   `row.GetCell(c).GetContent()` call) -- so a table-cell paragraph NEVER appears in
 *   `payload.paragraphs`; (b) a paragraph whose own text is empty/whitespace-only (`!text.trim()`)
 *   is skipped too, REGARDLESS of whether it is a heading or a list item (both are still
 *   `GetClassType() === 'paragraph'` at the engine level -- OOXML has no separate heading/list-
 *   item element type).
 * On the HTML-projection side, `parseBlocks()` (above) does NOT apply either filter: it pushes a
 * `{kind:'paragraph', text:''}` block for an EMPTY `<p></p>` unconditionally (no text check), and
 * groups every `<li>` of one `<ul>/<ol>` into ONE `{kind:'list', items:[...]}` block -- so a list
 * ITEM (which, per the above, genuinely is its own top-level `payload.paragraphs` entry) is never
 * its own top-level HTML BLOCK; `textUnits()` (above) already flattens list items out of their
 * parent `list` block for exactly this reason (per-item text-unit addressing), reused verbatim
 * here rather than re-invented.
 * So the PROVABLE one-to-one candidate set is: every paragraph/heading block, AND every list
 * item inside a `list` block, EXCLUDING a `table` block entirely, FURTHER excluding any entry
 * whose own `norm(text)` is empty (mirroring the engine's own `!text.trim()` skip) -- in document
 * order, this is the ONLY HTML-side sequence whose LENGTH can ever legitimately equal
 * `payload.paragraphs.length`. A length match is therefore the CHEAP, NECESSARY pre-condition
 * `attachProperties()` below checks before trusting ANY position -- never introduced when NOT
 * provable (a length MISMATCH, e.g. any list with 2+ items, or table never changes this count),
 * and even when it matches, `attachTo()` below still re-confirms each PAIR's own text (and, under
 * track mode, a pending deletion's own text) before trusting the position -- the length check
 * alone is a necessary, not a sufficient, condition.
 */
function positionalUnits(blocks) {
  const units = [];
  for (const b of blocks) {
    if (b.kind === 'paragraph' || b.kind === 'heading') { if (norm(b.text) !== '') units.push({ node: b, text: b.text }); }
    else if (b.kind === 'list') for (const item of b.items || []) { if (norm(item.text) !== '') units.push({ node: item, text: item.text }); }
    // table: excluded entirely -- see this function's own header comment.
  }
  return units;
}

/**
 * Positional attach (write gate) (the design decision: resolve the conflict the first version found with
 * the write-side duplicate-text invariant below, by proving the position document-wide, with two
 * tightenings): the
 * attach mode is decided ONCE, for the WHOLE document, never per pair -- a single out-of-position
 * pair anywhere falls the ENTIRE document back to the original text-match rule, named, so an
 * offset/slip can never silently attach a neighbouring twin to the wrong occurrence. Returns
 * `{ mode: 'positional' | 'text-match', reason }` -- `reason` is `null` only when `mode` is
 * `'positional'` (success needs no excuse); otherwise it is `'length-mismatch'` (see
 * `positionalUnits()`'s own header comment for why a mismatch here can never be coincidental once
 * BOTH its own filters are applied) or `'positional-text-mismatch@<j>'`, naming the FIRST
 * `positionalUnits()` index whose own pair failed BOTH the direct and the track-deletion-adjusted
 * check below.
 */
function decideAttachMode(units, list, trackChanges) {
  if (units.length !== list.length) return { mode: 'text-match', reason: 'length-mismatch' };
  const trackChangesUsable = trackChanges && typeof trackChanges === 'object' && trackChanges.trackModeOn === true && Array.isArray(trackChanges.allChanges);
  for (let j = 0; j < units.length; j += 1) {
    const raw = list[j];
    const htmlText = units[j].text;
    if (norm(raw.text) === norm(htmlText)) continue;
    let matched = false;
    // The SAME reviewedElement-to-engineInternalId equality `locateChangeBlockByReviewedElement()`
    // above already established and LIVE-measured, for a different purpose -- reused here, not
    // reinvented, to tie a pending TextRem deletion to THIS raw paragraph before trusting that
    // removing its own value accounts for the whole mismatch.
    if (trackChangesUsable && typeof raw.engineInternalId === 'string' && raw.engineInternalId.indexOf('UNOBSERVABLE:') !== 0) {
      const dels = trackChanges.allChanges.filter(c => c && c.type === 'TextRem' && c.value && c.reviewedElement === raw.engineInternalId);
      if (dels.length) {
        let reduced = raw.text;
        for (const c of dels) if (reduced.indexOf(c.value) >= 0) reduced = reduced.replace(c.value, '');
        if (norm(reduced) === norm(htmlText)) matched = true;
      }
    }
    if (!matched) return { mode: 'text-match', reason: `positional-text-mismatch@${j}` };
  }
  return { mode: 'positional', reason: null };
}

/**
 * Run properties are attached to a paragraph/heading block only when the driver's property read
 * named EXACTLY one live paragraph with that text; otherwise `props` is null (unknown), never
 * guessed -- UNLESS `decideAttachMode()` above proved a document-wide POSITIONAL correspondence,
 * in which case EVERY node attaches by its own `positionalUnits()` index instead -- correctly
 * resolving the exact two hazards the LIVE read probe measured (a track-mode pending
 * deletion; a twin-text pair) by POSITION rather than leaving them null, since position is no
 * longer ambiguous once proven document-wide. When `decideAttachMode()` falls back to
 * `'text-match'` (a length mismatch, or any single pair that does not resolve), this function is
 * BYTE-IDENTICAL to its pre-U2 form: `hits.length === 1` decides every node, exactly as before --
 * no regression where text-match already worked, and a duplicate raw text with NO provable
 * position still refuses exactly as
 * `test/acceptance/gh229-format-text-write-release.test.cjs`'s own invariant requires.
 */
function attachProperties(blocks, paragraphs, trackChanges, sdtParagraphs) {
  const list = Array.isArray(paragraphs) ? paragraphs : [];
  const sdtList = Array.isArray(sdtParagraphs) ? sdtParagraphs : [];
  const units = positionalUnits(blocks);
  const { mode: attachMode, reason: attachModeReason } = decideAttachMode(units, list, trackChanges);
  const positionalIndexOf = new Map();
  if (attachMode === 'positional') units.forEach((u, j) => positionalIndexOf.set(u.node, j));
  /** The ONE live paragraph this node resolves to: by its own proven POSITION (document-wide
   * positional mode), or by TEXT uniqueness (the original, untouched rule) -- or null. */
  const resolveFor = node => {
    if (attachMode === 'positional') { const j = positionalIndexOf.get(node); return j === undefined ? null : (list[j] || null); }
    const hits = list.filter(p => norm(p.text) === norm(node.text));
    // GH #491 U2: a paragraph that ALSO exists inside a block content control is not unique by text any more (the top-level read never lists the control's own paragraphs) -- null, fail-closed,
    // exactly like a twin-text pair; with no sdt paragraphs this line is the original rule.
    if (hits.length === 1 && sdtList.length > 0 && sdtList.some(p => norm(p.text) === norm(node.text))) return null;
    return hits.length === 1 ? hits[0] : null;
  };
  /** GH #491 U2: the ONE paragraph inside a BLOCK content control whose text is this node's (null when none or several, and when the top-level read ALSO knows the text) */
  const sdtResolveFor = node => {
    if (sdtList.length === 0) return null;
    if (list.some(p => norm(p.text) === norm(node.text))) return null;
    const hits = sdtList.filter(p => norm(p.text) === norm(node.text));
    return hits.length === 1 ? hits[0] : null;
  };
  // Wave 2: list items carry the numbering read (level, identity) of the ONE live paragraph with
  // their text; otherwise `numbering` is null (unknown), never guessed.
  // GH #422 next version: the driver's own numberingUnreadable (docx-driver.cjs's rd() diag,
  // which gate of
  // __eoBridgeRead's own fail-closed chain refused the read, or 'VALUE_SHAPE_INVALID' when the
  // bridge succeeded but the value itself did not pass validNumbering()) -- NEVER present on a
  // confirmed non-unique-match (that is a DIFFERENT, pre-existing unknown-reason case, named
  // separately by families/list.cjs's own listState()).
  const numberingUnreadableOf = text => {
    const hits = list.filter(p => norm(p.text) === norm(text));
    return hits.length === 1 && !hits[0].numbering && typeof hits[0].numberingUnreadable === 'string' ? hits[0].numberingUnreadable : null;
  };
  const numberingOf = text => {
    const hits = list.filter(p => norm(p.text) === norm(text));
    if (hits.length !== 1 || !hits[0].numbering) return null;
    const n = hits[0].numbering;
    // M5 gate 7: the per-level format read (EO_INTERNAL_DEPENDENCY READ); anything but 9 integers-or-null -> null (unread)
    const lf = Array.isArray(n.levelFormats) && n.levelFormats.length === 9 && n.levelFormats.every(v => v === null || Number.isInteger(v)) ? Object.freeze(n.levelFormats.slice()) : null;
    // W-07: the PUBLIC ToJSON()-derived level format -- each known key re-validated here too (the
    // same discipline as levelFormats above), never trusting the driver's shape unchecked; an
    // unexpected type on any key drops just that key, not the whole object. `start` is an
    // INTEGER-OR-ABSENT key (never coerced to 0/1 when missing -- the driver's own comment on why).
    const fmt = n.format && typeof n.format === 'object' ? Object.freeze({
      ...(typeof n.format.numFmt === 'string' ? { numFmt: n.format.numFmt } : {}),
      ...(typeof n.format.lvlText === 'string' ? { lvlText: n.format.lvlText } : {}),
      ...(typeof n.format.suff === 'string' ? { suff: n.format.suff } : {}),
      ...(typeof n.format.lvlJc === 'string' ? { lvlJc: n.format.lvlJc } : {}),
      ...(Number.isInteger(n.format.start) ? { start: n.format.start } : {}),
      // GH #319: the bullet glyph's own colour/font (the SAME rPr.color/rFonts.ascii the driver's
      // own ToJSON parse reads) -- re-validated here too, same discipline as every other key above.
      ...(typeof n.format.color === 'string' ? { color: n.format.color } : {}),
      ...(typeof n.format.font === 'string' ? { font: n.format.font } : {}),
    }) : null;
    return Object.freeze({ ...n, levelFormats: lf, format: fmt });
  };
  for (const block of blocks) {
    if (block.kind === 'list') for (const item of block.items || []) { item.numbering = numberingOf(item.text); item.numberingUnreadable = numberingUnreadableOf(item.text); }
    if (block.kind === 'paragraph' || block.kind === 'heading') { block.numbering = numberingOf(block.text); block.numberingUnreadable = numberingUnreadableOf(block.text); }
  }
  // The same run/format read for a paragraph block and (W2.1) for a list item: a paragraph that a
  // later list step turned into a list item keeps its formatting evidence.
  const attachTo = node => {
    // Positional attach: resolveFor() picks the resolution rule for the WHOLE document (positional or
    // text-match) -- never per node. See decideAttachMode()'s own header comment.
    const h = resolveFor(node);
    node.props = h && h.props ? Object.freeze({ ...h.props }) : null;
    // The whole-paragraph formatting state (formatting family), read the same read-only way.
    node.format = h && h.format ? Object.freeze({ ...h.format }) : null;
    // W1.1: the run list is formatting EVIDENCE for ranges inside this paragraph -- never a target
    // authority. It is attached only when it provably covers the live paragraph: exactly one live
    // paragraph with this text, no non-run child, and the runs' text is exactly its text. Otherwise
    // `runs` is null and every range claim on this node is unobservable (fail-closed).
    const covered = !!h && Array.isArray(h.runs) && h.nonRunChildren === 0 && h.runsCoverText === true
      && h.runs.map(r => String(r.text)).join('') === String(h.text);
    // Wave 3: the paragraph's hyperlinks and note references (unknown = null, never an empty list).
    node.hyperlinks = h && Array.isArray(h.hyperlinks) ? Object.freeze(h.hyperlinks.map(x => Object.freeze({ ...x }))) : (h && typeof h.hyperlinks === 'string' && h.hyperlinks.startsWith('UNOBSERVABLE:') ? h.hyperlinks : null);   // a NAMED unreadable field stays named; absent stays null
    node.noteRefs = h && h.noteRefs && typeof h.noteRefs === 'object' ? Object.freeze({ ...h.noteRefs }) : (h && typeof h.noteRefs === 'string' && h.noteRefs.startsWith('UNOBSERVABLE:') ? h.noteRefs : null);   // a NAMED unreadable count stays named; absent stays null
    // GH #486 U2a: same attach discipline as hyperlinks above -- a SEPARATE array (never merged into
    // hyperlinks itself) for HYPERLINK-type fields (w:fldSimple/w:fldChar), which the driver's own
    // 'hyperlink'-classed-child loop cannot see at all. { text, kind: 'simple'|'complex', instructionCode }.
    node.hyperlinkFields = h && Array.isArray(h.hyperlinkFields) ? Object.freeze(h.hyperlinkFields.map(x => Object.freeze({ ...x }))) : (h && typeof h.hyperlinkFields === 'string' && h.hyperlinkFields.startsWith('UNOBSERVABLE:') ? h.hyperlinkFields : null);   // a NAMED unreadable field stays named; absent stays null
    // GH #422 S1: same attach discipline as hyperlinks/noteRefs above -- inline is a sorted type-tag
    // array (empty array means "checked, none found", never confused with absent/unread, which is
    // the named 'UNREAD' string); fields is a {kind,instr,result}[] field summary, empty when the
    // paragraph provably has none. Both null (unknown) when there is no unique live match.
    node.inline = h && Array.isArray(h.inline) ? Object.freeze(h.inline.slice()) : null;
    // GH #491 U2: no top-level match -> a paragraph INSIDE a block content control (read by the driver's sdtParagraphs: its own ToJSON-based inline types + the control's tag / alias / lock). Only the
    // inline state and the control come from there; every other per-paragraph field stays null (unread), as before.
    node.sdtControl = null;
    if (!h) {
      const sp = sdtResolveFor(node);
      if (sp) {
        node.inline = Array.isArray(sp.inline) ? Object.freeze(sp.inline.slice()) : null;
        node.inlineUnreadable = typeof sp.inlineUnreadable === 'string' ? sp.inlineUnreadable : null;
        node.props = sp.props ? Object.freeze({ ...sp.props }) : null;
        node.sdtControl = Object.freeze({ tag: sp.tag, alias: sp.alias, lock: sp.lock, hostIndex: sp.hostIndex });
      }
    }
    // GH #422 v16 (review's own LIVE finding): a side-channel diagnostic for the ['UNREAD'] case
    // above -- WHICH stage of inlineTypesOf failed and why (TOJSON/PARSE/NOT_OBJECT/WALK:<detail>),
    // never present otherwise. Same "named stays named, absent stays null" discipline as hyperlinks/
    // noteRefs/sectionIndex above; it never substitutes for `inline` itself.
    if (node.sdtControl === null) node.inlineUnreadable = h && typeof h.inlineUnreadable === 'string' ? h.inlineUnreadable : null;
    node.fields = h && Array.isArray(h.fields) ? Object.freeze(h.fields.map(x => Object.freeze({ ...x }))) : null;
    // GH #422 next version (the card's own LARGE-run LIVE finding): the SAME side-channel
    // diagnostic inlineUnreadable already carries above, for fieldSummaryOf's own independent
    // ToJSON()/parse/walk of the SAME element -- which stage failed and why (TOJSON/PARSE/
    // NOT_OBJECT/WALK:<detail>), present ONLY when fields itself could not be confirmed (null
    // above), never when fields is a confirmed, genuinely-empty array.
    node.fieldsUnreadable = h && typeof h.fieldsUnreadable === 'string' ? h.fieldsUnreadable : null;
    // GH #498 U2: the SAME `nonRunChildren` count the `covered` check above already folds in
    // (docx-driver.cjs's own per-child GetClassType() scan) -- exposed on its own here, named stays
    // named, absent stays null, so a family can refuse on a KNOWN non-zero count (a hyperlink/
    // content-control/field the run-copy mechanism cannot safely clone) without requiring the
    // stricter `covered` match (full run coverage of the paragraph's own text) that other reads need.
    node.nonRunChildren = h && typeof h.nonRunChildren === 'number' ? h.nonRunChildren : null;
    node.liveText = covered ? String(h.text) : null;
    // GH #313 R2: this paragraph's own section index (value-based chain-walk, docx-driver.cjs's
    // sectionIndexOf -- same text-match attach as every other per-paragraph field here). A bare
    // integer or an UNOBSERVABLE: string; absent (no unique live match) stays null.
    node.sectionIndex = h && (Number.isInteger(h.sectionIndex) || (typeof h.sectionIndex === 'string' && h.sectionIndex.startsWith('UNOBSERVABLE:'))) ? h.sectionIndex : null;
    // GH #469: the paragraph's own engine-native internal id (docx-driver.cjs's
    // engineInternalId, ApiParagraph.GetInternalId()) -- same text-match attach, and the SAME
    // "a NAMED unreadable field stays named; absent stays null" rule sectionIndex above already
    // follows (an UNOBSERVABLE:<reason> string is KEPT, never silently nulled, so a caller can
    // see why). read_tracked_changes (read-tools.cjs) trusts this as the paragraph component of
    // its derived stable identifier ONLY when the value is a string that does NOT start with
    // 'UNOBSERVABLE:'.
    node.engineInternalId = h && typeof h.engineInternalId === 'string' ? h.engineInternalId : null;
    node.runs = covered
      ? Object.freeze(h.runs.map(r => Object.freeze({ text: String(r.text), start: r.start, end: r.end, format: Object.freeze({ ...(r.format || {}) }) })))
      : null;
  };
  for (const block of blocks) {
    if (block.kind === 'paragraph' || block.kind === 'heading') attachTo(block);
    if (block.kind === 'list') for (const item of block.items || []) attachTo(item);
  }
  return { blocks, attachMode, attachModeReason };
}

/** Images in the live projection (source docx-round-trip-safety.cjs: src / alt / title). */
function parseImages(html) {
  const images = [];
  const re = /<img\b[^>]*>/gi;
  let m;
  while ((m = re.exec(String(html || '')))) images.push({ src: attr(m[0], 'src'), alt: attr(m[0], 'alt'), title: attr(m[0], 'title') });
  return images;
}

/**
 * M8 build gate (owner decision A): per internal dependency, whether THIS session's build is verified for it (the
 * driver's runtime report). Absent or malformed -> null, and every consumer treats null as NOT verified (fail-closed).
 * NARROWED by the W-B1920-C1 bridge cutover: listLevelFormat/tableGrid no longer exist here -- those
 * two reads come from the Word bridge now, fail-closed at the SOURCE (null numbering / null gridCalc on any bridge
 * failure), not through this build-gate mechanism. M11.5d.4: the numbering removal (B18) left the internal path -- the gate now
 * reports whether THIS runtime is the one the B18 Bridge WRITE is proven on (numberingRemoveBridge).
 */
// GH #470 v10 fix (a LIVE finding): this whitelist silently dropped every
// driver internalGate key added after hyperlinkRemoveBridge -- sectionVariant, listScopeBridge,
// documentProtectionBridge and revisionAcceptBridge were all present on the driver's own
// internalGateOf() result (docx-driver.cjs) but never copied through here, so a family reading
// primary.internalGate.revisionAcceptBridge (track-changes-accept.cjs) saw `undefined` on EVERY
// runtime, never the real value -- the family's own runtime check could never pass, on /8 or
// anywhere else. Widened to the driver's full key set, by name, so the next capability added
// there does not have to remember to widen this copy too.
function internalGateOf(runtime) {
  const g = runtime && runtime.internalGate;
  if (!g || typeof g !== 'object') return null;
  return Object.freeze({ runtime: typeof g.runtime === 'string' ? g.runtime : null, numberingRemoveBridge: g.numberingRemoveBridge === true,
    sectionVariant: g.sectionVariant === true, // GH #227/M11.5e.4: the section-variant-state Bridge READ is proven on this runtime (word /3)
    styleNextLinkBridge: g.styleNextLinkBridge === true, // GH #292 S4: the next / link Bridge WRITE is proven on this runtime (word /4)
    listScopeBridge: g.listScopeBridge === true, // GH #293 L7: the list members READ / list detach WRITE is proven on this runtime (word /5)
    hyperlinkRemoveBridge: g.hyperlinkRemoveBridge === true, // GH #378 U2b-2: the hyperlink-remove Bridge WRITE is proven on this runtime (word /6)
    // GH #486 U2a/U2b (review finding, confirmed by the card owner against this exact HEAD): the
    // THIRD recurrence of the GH #470 v10 bug class -- these two keys existed on the driver's own
    // internalGateOf() but were never copied here, so hyperlink-remove.cjs's own
    // primary.internalGate.hyperlinkRemoveFieldBridge/hyperlinkRemoveNoteSafeBridge reads always
    // saw `undefined`: the field-removal and note-safe-unwrap branches never activated, on ANY
    // runtime, since the day they were written. See the completeness test below (every-key.test)
    // for the fix meant to stop a FOURTH recurrence.
    hyperlinkRemoveNoteSafeBridge: g.hyperlinkRemoveNoteSafeBridge === true, // GH #486 U2b: the note-safe unwrap Bridge WRITE is proven on this runtime (word /9)
    hyperlinkRemoveFieldBridge: g.hyperlinkRemoveFieldBridge === true, // GH #486 U2a: the field-removal Bridge WRITE is proven on this runtime (word /9)
    documentProtectionBridge: g.documentProtectionBridge === true, // GH #428: the document-protection-read Bridge is proven on this runtime (word /7)
    revisionAcceptBridge: g.revisionAcceptBridge === true, // GH #470: the single-revision accept/reject Bridge WRITE is proven on this runtime (word /8)
    // GH #485 U3 Unit C / G0 (review finding): added here because the family
    // (image.cjs's classifyGroupChild) reads primary.internalGate.groupChildImageResizeBridge/
    // groupChildImageReplaceBridge -- WITHOUT this copy it would see `undefined` on every runtime
    // (the SAME GH #470 v10 class of bug: a driver internalGate key silently dropped by this
    // whitelist).
    groupChildImageResizeBridge: g.groupChildImageResizeBridge === true,
    groupChildImageReplaceBridge: g.groupChildImageReplaceBridge === true,
    // GH #479 U11.2c-B: the tracked hyperlink-removal Bridge WRITE is proven on this runtime (word /10) -- hyperlink-remove.cjs reads it; WITHOUT this copy it would see `undefined` on every runtime
    // (the same driver-key-dropped-by-this-whitelist class as the keys above).
    hyperlinkRemoveTrackedBridge: g.hyperlinkRemoveTrackedBridge === true,
    // GH #479 U11.2c-A: the tracked hyperlink-ADD Bridge WRITE is proven on this runtime (word /10) -- rich.cjs reads it (same whitelist class as the keys above).
    hyperlinkAddTrackedBridge: g.hyperlinkAddTrackedBridge === true,
    // GH #481 U2/U2c: the footnote/endnote numbering Bridge WRITE is proven on this runtime --
    // note-numbering-write.cjs's own classify()/resolve() read this FIRST (writeGateOk(), the
    // GH #485 G0 review-corrected gate-order fix), before any target-matching or dispatch, so
    // dropping this copy would make every write on every runtime a FAIL_CLOSED, named, no matter
    // what the driver itself proved (same whitelist-drop class as the keys above).
    notesNumberingWriteBridge: g.notesNumberingWriteBridge === true,
    // GH #481 U2b: the companion READ -- note-numbering-write.cjs's own verifyPrimitive/
    // verifyPreservation read primary.document.sections[i].noteNumbering (populated only when this
    // gate is true), so dropping this copy would silently make L1/L3 unobservable on every runtime.
    notesNumberingReadBridge: g.notesNumberingReadBridge === true,
    // GH488 U2: the image docPr alt/title Bridge WRITE is proven on this runtime --
    // image-alt-text-write.cjs's own classify()/resolve() read this FIRST (writeGateOk(), the
    // SAME gate-order fix note-numbering-write.cjs's own classify() already uses), before any
    // target-matching or dispatch, so dropping this copy would make every write on every runtime
    // a FAIL_CLOSED, named, no matter what the driver itself proved (the SAME GH #470/#486
    // whitelist-drop class this file's own comments above already name three times).
    imageAltTitleWriteBridge: g.imageAltTitleWriteBridge === true,
    // GH #450 U2 (a): the table row exact-height Bridge WRITE is proven on this runtime -- the
    // SAME whitelist-drop class named above; dropping this copy would make every exact-height
    // write a FAIL_CLOSED, named, on every runtime regardless of what the driver proved.
    tableExactHeightWriteBridge: g.tableExactHeightWriteBridge === true,
    // GH #450 U2 (b): the table grid-sync Bridge WRITE is proven on this runtime -- table-dimensions.cjs's
    // own classify()/resolve() read this FIRST (the SAME gate-order fix the exact-height key above
    // already uses), so dropping this copy would make every columnWidths write a FAIL_CLOSED, named,
    // on every runtime regardless of what the driver proved (the SAME whitelist-drop class named above).
    tableGridSyncBridge: g.tableGridSyncBridge === true,
    // GH #453 U2: the chart series marker symbol/size Bridge WRITE is proven on this runtime --
    // chart-format.cjs's own classify() reads this FIRST (the SAME gate-order fix the exact-height
    // key above already uses), so dropping this copy would make every symbol/size write a
    // FAIL_CLOSED, named, on every runtime regardless of what the driver proved (the SAME
    // whitelist-drop class named above -- caught here PROACTIVELY this time, not by a LIVE run).
    chartSeriesMarkerSymbolSizeWriteBridge: g.chartSeriesMarkerSymbolSizeWriteBridge === true,
    // GH #443 U2: the shape line headEnd/tailEnd Bridge WRITE is proven on this runtime --
    // shape-edit.cjs's own classify()/resolve() read this FIRST (the SAME gate-order fix the
    // exact-height/marker keys above already use), so dropping this copy would make every
    // headEnd/tailEnd write a FAIL_CLOSED, named, on every runtime regardless of what the driver
    // proved (the SAME whitelist-drop class named above -- added here PROACTIVELY, with the new
    // capability, not after a LIVE finding).
    lineEndsWriteBridge: g.lineEndsWriteBridge === true,
    // GH #453 "B": the line chart group marker switch Bridge WRITE is proven on this runtime --
    // chart-format.cjs's own classify() reads this FIRST for a markers.show request (the SAME
    // gate-order fix the marker-symbol/size key above already uses), so dropping this copy would
    // make every markers.show write a FAIL_CLOSED, named, on every runtime regardless of what the
    // driver proved (the SAME whitelist-drop class named above -- added here PROACTIVELY, with
    // the new capability, not after a LIVE finding).
    lineChartShowMarkerWriteBridge: g.lineChartShowMarkerWriteBridge === true,
    // GH #453 C U2: the chart value-axis scale / clustered-column gap+overlap Bridge WRITEs are proven on this runtime -- chart-format.cjs's own classify()/resolve() read these FIRST (the SAME gate-order fix the group marker key above uses); dropping this copy would
    // make every axes.val.<scale> / bar request a FAIL_CLOSED, named, on every runtime regardless of what the driver proved (the SAME whitelist-drop class named above -- added PROACTIVELY, with the new capability).
    chartAxisScaleWriteBridge: g.chartAxisScaleWriteBridge === true,
    chartBarGapWriteBridge: g.chartBarGapWriteBridge === true,
    // GH #466 U1-G8: the table row cantSplit Bridge WRITE is proven on this runtime -- table-dimensions.cjs's own classify()/resolve() read this FIRST for a rowFlags request (the SAME gate-order
    // fix the exact-height key above uses), so dropping this copy would make every rowFlags write a FAIL_CLOSED, named, on every runtime regardless of what the driver proved (the SAME whitelist-drop class named above).
    tableRowCantSplitWriteBridge: g.tableRowCantSplitWriteBridge === true,
    // GH #466 U1-G12: the section columns clearStale Bridge WRITE is proven on this runtime -- page-setup.cjs's own resolve() reads this to decide whether the equal-columns command calls it (the SAME whitelist-drop class named above: dropping this copy
    // would silently keep every runtime on the stale-children warning path regardless of what the driver proved).
    sectionColumnsClearStaleWriteBridge: g.sectionColumnsClearStaleWriteBridge === true,
    // GH #424 WRITE: the section pageNumbering Bridge WRITE is proven on this runtime -- page-setup.cjs's own resolve() reads this FIRST for a pageNumbering request (the SAME gate-order fix the
    // other Bridge-backed keys above use), so dropping this copy would make every pageNumbering write a FAIL_CLOSED, named, on every runtime regardless of what the driver proved (the SAME
    // whitelist-drop class named above -- added here PROACTIVELY, with the new capability, not after a LIVE finding).
    pageNumberingWriteBridge: g.pageNumberingWriteBridge === true,
    // GH #422 U7: the paragraph field-spans Bridge READ is proven on this runtime -- text.cjs's own classify() reads this for a placeholder rewrite of a field paragraph (the SAME whitelist-drop class named above: dropping this copy
    // would make every placeholder rewrite a FAIL_CLOSED, named, on every runtime regardless of what the driver proved -- added PROACTIVELY, with the new capability).
    fieldSpansReadBridge: g.fieldSpansReadBridge === true,
    // GH #441 U-AF2: the text box autofit Bridge WRITE is proven on this
    // runtime -- shape-edit.cjs's own classify()/resolve() read this FIRST (the SAME gate-order
    // fix the lineEnds/marker/exact-height keys above already use), so dropping this copy would
    // make every autofit write a FAIL_CLOSED, named, on every runtime regardless of what the
    // driver proved (the SAME whitelist-drop class named above -- added here PROACTIVELY, with
    // the new capability, not after a LIVE finding).
    textboxAutofitWriteBridge: g.textboxAutofitWriteBridge === true,
    // GH #453 D U2: the chart data Bridge WRITE is proven on this runtime -- chart-data.cjs's own classify()/resolve() read this FIRST (the SAME gate-order fix the keys above use); dropping this copy would make every set_chart_data a FAIL_CLOSED, named, on every runtime regardless of what the driver proved.
    chartDataWriteBridge: g.chartDataWriteBridge === true,
    // GH #507 U19: the next/link CLEAR Bridge WRITE is proven on this runtime -- style-definition.cjs's own classify()/resolve() read this FIRST for a null (clear) next/link request (the SAME
    // gate-order fix every other Bridge-backed key above uses), so dropping this copy would make every clear FAIL_CLOSED, named, on every runtime regardless of what the driver proved (the SAME
    // whitelist-drop class named above -- added here PROACTIVELY, with the new capability, not after a LIVE finding).
    styleNextLinkClearBridge: g.styleNextLinkClearBridge === true });
}

/** B21 the title-page / even-odd flags: true | false | 'UNAVAILABLE:<why>' (unread, not requested, runtime not verified,
 * reader missing/threw) -- three states, never a null a caller could take for a real one. */
const isUnavailable = v => typeof v === 'string' && v.startsWith('UNAVAILABLE:');
const variantFlag = v => (typeof v === 'boolean' || isUnavailable(v) ? v : 'UNAVAILABLE:unread');
// W04-4 (MEASURED): the table-level tblPr fields the driver already extracted (per field,
// never a default) -- `null` = successfully read as absent (e.g. no border set on that edge),
// the driver's own 'UNOBSERVABLE:<reason>' string = the read itself failed, passed through AS-IS
// so a FAIL_CLOSED reason downstream can name it (same discipline as page-setup's `measured`).
const BORDER_EDGES = Object.freeze(['top', 'bottom', 'left', 'right', 'insideH', 'insideV']);
const MARGIN_EDGES = Object.freeze(['top', 'right', 'bottom', 'left']);
const unobservableOr = (v, fallback) => (typeof v === 'string' ? v : fallback);
function borderVal(v) {
  if (v && typeof v === 'object') return Object.freeze({ value: v.value, sz: v.sz, space: v.space, color: v.color && typeof v.color === 'object' ? Object.freeze({ auto: v.color.auto, r: v.color.r, g: v.color.g, b: v.color.b }) : null });
  return unobservableOr(v, null);
}
function marginVal(v) {
  if (v && typeof v === 'object') return Object.freeze({ type: v.type, w: v.w });
  return unobservableOr(v, null);
}
function widthVal(v) {
  if (v && typeof v === 'object') return Object.freeze({ type: v.type, w: v.w });
  return unobservableOr(v, null);
}
function shadingVal(v) {
  if (v && typeof v === 'object') return Object.freeze({ val: v.val, fill: v.fill, color: v.color });
  return unobservableOr(v, null);
}
/** GH #268b: one driver image row -> the inventory row: placement inline | floating (the ToJSON drawingType inline | anchor), the size in EMU, absent properties null, a failed ToJSON read named on every JSON-derived field.
 * GH #306b: `part` ('body' | 'header:<sectionIndex>:<variant>' | 'footer:<sectionIndex>:<variant>') passed through as-is -- a named string, or a named 'UNOBSERVABLE:<reason>' (the driver's own
 * enumeration-count-mismatch gate), never re-derived here. `index` is UNCHANGED from before this field existed (still doc.GetAllImages() order) -- image.cjs's set_image_size/set_image_wrap address
 * an image by this same index directly against doc.GetAllImages(), so this row never reorders. */
/** GH #306 part 4: an image row's floating placement (docx-images-read.cjs) -- the SAME fields shapeRowOf below carries; a failed ToJSON (`j`) names every one of them. */
const IMAGE_PLACEMENT_STRINGS = Object.freeze(['hRel', 'hAlign', 'vRel', 'vAlign']);
// GH #426 U2 (LIVE, prod /7): the four wrap distances, EMU, read the SAME flat ToJSON shape as
// hOffset/vOffset above -- NOT a dedicated getter (none exists; LIVE-measured no-such-method).
// The engine's own value may be off by up to 1 EMU from the stored wp:anchor attribute (a
// ToJSON serialization rounding artefact).
const IMAGE_DIST_NUMBERS = Object.freeze(['hOffset', 'vOffset', 'distT', 'distB', 'distL', 'distR']);
function imagePlacementOf(r, j) {
  if (j) return { behindDoc: j, hRel: j, hAlign: j, hOffset: j, vRel: j, vAlign: j, vOffset: j, distT: j, distB: j, distL: j, distR: j };
  const out = { behindDoc: typeof r.behindDoc === 'boolean' ? r.behindDoc : null };
  for (const k of IMAGE_PLACEMENT_STRINGS) out[k] = typeof r[k] === 'string' ? r[k] : null;
  for (const k of IMAGE_DIST_NUMBERS) out[k] = typeof r[k] === 'number' && Number.isFinite(r[k]) ? r[k] : null;
  return out;
}
function imageRowOf(r) {
  const j = typeof r.json === 'string' ? r.json : null;
  const placement = j || (r.drawingType === 'inline' ? 'inline' : (r.drawingType === 'anchor' ? 'floating' : (r.drawingType === null || r.drawingType === undefined ? 'UNOBSERVABLE:drawing-type-absent' : `UNKNOWN:${r.drawingType}`)));
  return Object.freeze({
    index: r.index, part: typeof r.part === 'string' ? r.part : null,
    alt: j || (r.descr === undefined ? null : r.descr), title: j || (r.title === undefined ? null : r.title),
    placement, wrap: j || (r.wrapType === undefined ? null : r.wrapType), widthEmu: j || (r.cx === undefined ? null : r.cx), heightEmu: j || (r.cy === undefined ? null : r.cy),
    ...imagePlacementOf(r, j),
    paragraph: typeof r.paragraph === 'string' ? r.paragraph : null,
    // GH #317 follow-up: the paragraph's index inside its own part (docx-images-read.cjs part-walk) -- an integer, the walk's own named gap, or null.
    paragraphIndex: Number.isInteger(r.paragraphIndex) || (typeof r.paragraphIndex === 'string' && r.paragraphIndex.startsWith('UNOBSERVABLE:')) ? r.paragraphIndex : null,
  });
}
/** GH #375: one driver group-shape (or locked-canvas) CHILD image row -> the inventory row. The SAME
 * field names/renaming as imageRowOf (alt/title/placement/wrap/widthEmu/heightEmu/paragraph/
 * paragraphIndex/part) -- deliberately WITHOUT `index`: a group child never has one (docx-images-
 * read.cjs's own header explains why), and `image.cjs`'s targetRow only ever searches `images` by
 * index or by paragraph text among `images` rows, never among these -- carrying an index here would
 * invite exactly the mistargeting the missing index is meant to make structurally impossible. No
 * imagePlacementOf() projection either: the driver row never populates behindDoc/hRel/etc. for these. */
function groupShapeImageRowOf(r) {
  const j = typeof r.json === 'string' ? r.json : null;
  const placement = j || (r.drawingType === 'inline' ? 'inline' : (r.drawingType === 'anchor' ? 'floating' : (r.drawingType === null || r.drawingType === undefined ? 'UNOBSERVABLE:drawing-type-absent' : `UNKNOWN:${r.drawingType}`)));
  return Object.freeze({
    part: typeof r.part === 'string' ? r.part : null,
    alt: j || (r.descr === undefined ? null : r.descr), title: j || (r.title === undefined ? null : r.title),
    placement, wrap: j || (r.wrapType === undefined ? null : r.wrapType), widthEmu: j || (r.cx === undefined ? null : r.cx), heightEmu: j || (r.cy === undefined ? null : r.cy),
    paragraph: typeof r.paragraph === 'string' ? r.paragraph : null,
    paragraphIndex: Number.isInteger(r.paragraphIndex) || (typeof r.paragraphIndex === 'string' && r.paragraphIndex.startsWith('UNOBSERVABLE:')) ? r.paragraphIndex : null,
    // GH #485 U3 Unit B: the child's own position in its group's raw spTree -- see
    // docx-images-read.cjs's own collectGroupChildren header comment for why this is NOT an
    // "image-only" counter. This field would otherwise be silently dropped here (the SAME field-
    // whitelist bug class GH #375's own groupShapeImages field already hit once, LIVE).
    groupChildIndex: Number.isInteger(r.groupChildIndex) ? r.groupChildIndex : null,
  });
}

/** GH #309: one driver shape row -> the inventory row (docx-shapes-read.cjs): the shape's OWN text, its size in EMU, the text of its own (empty) body paragraph and of the body element right before it. Absent -> null; a failed read stays 'UNOBSERVABLE:<reason>'.
 * GH #379 U2b: `preset` (a string, the ApiGeometry preset name, or a NAMED gap) and `fill` / `stroke` (the objects docx-shapes-read.cjs's own fillOf/strokeOf already build -- a NAMED-gap
 * string is passed through unchanged, an object is passed through as-is: this layer does not re-shape them, only normalizes presence). */
function shapeRowOf(r) {
  const s = v => (typeof v === 'string' ? v : null);
  const n = v => (typeof v === 'number' && Number.isFinite(v) ? v : (typeof v === 'string' ? v : null));
  const b = v => (typeof v === 'boolean' || typeof v === 'string' ? v : null);
  const passthrough = v => (v && typeof v === 'object') || typeof v === 'string' ? v : null;
  return Object.freeze({
    index: r.index, text: s(r.text), widthEmu: n(r.cx), heightEmu: n(r.cy), paragraph: s(r.paragraph), previous: s(r.previous),
    // GH #309 part 3: the ToJSON placement projection (drawingType 'inline' | 'anchor', wrapType, behindDoc, positionH / positionV)
    drawingType: s(r.drawingType), wrapType: s(r.wrapType), behindDoc: b(r.behindDoc),
    hRel: s(r.hRel), hAlign: s(r.hAlign), hOffset: n(r.hOffset), vRel: s(r.vRel), vAlign: s(r.vAlign), vOffset: n(r.vOffset),
    preset: s(r.preset) || (typeof r.preset === 'string' ? r.preset : null), cornerAdj: n(r.cornerAdj), fill: passthrough(r.fill), stroke: passthrough(r.stroke),
    // GH #441 U2: the text box inner margins (EMU) and the vertical anchor as a WORD (top / center / bottom; the stored codes t / ctr / b are mapped), null = not stored / not readable
    lIns: n(r.lIns), tIns: n(r.tIns), rIns: n(r.rIns), bIns: n(r.bIns),
    paragraphTexts: Array.isArray(r.paragraphTexts) ? Object.freeze(r.paragraphTexts.map(t => (typeof t === 'string' ? t : null))) : (typeof r.paragraphTexts === 'string' ? r.paragraphTexts : null),
    bodyAnchor: typeof r.bodyAnchor === 'string' ? ({ t: 'top', ctr: 'center', b: 'bottom' }[r.bodyAnchor] || r.bodyAnchor) : null,
  });
}

/** GH #420: one driver content-control row -> the inventory row (docx-content-controls-read.cjs):
 * tag/alias/lock/classType/type/the typed value (checkbox/date) + the inline paragraph join,
 * each a primitive or a named 'UNOBSERVABLE:<reason>' string (the driver's own NOT-YET-CONFIRMED
 * dropdown-selected-value field passes through unchanged -- this layer does not re-derive or
 * guess it). GH #420 U2 LIVE, prod /7: GetPosInParent() measured a plain number, so
 * `blockPosition` is number-OR-string (the SAME `n()` shape the drawings row above already
 * uses for its own EMU/offset fields) -- a plain `s()` string-only coercion would silently null
 * out the measured number (caught before shipping, via the driver's own test suite). */
function contentControlRowOf(r) {
  const s = v => (typeof v === 'string' ? v : null);
  const b = v => (typeof v === 'boolean' || typeof v === 'string' ? v : null);
  const n = v => (typeof v === 'number' && Number.isFinite(v) ? v : (typeof v === 'string' ? v : null));
  // GH #420 U2 round 2: dropdownItems is an array of {displayText, value} (measured,
  // GetListPr().ListItems) or a named UNOBSERVABLE string -- each item element is itself
  // re-shaped, never trusted verbatim (a non-object element becomes {displayText:null,value:null},
  // never a guessed string).
  const items = v => {
    if (typeof v === 'string') return v;
    if (!Array.isArray(v)) return null;
    return v.map(it => ({ displayText: it && typeof it === 'object' ? s(it.displayText) : null, value: it && typeof it === 'object' ? s(it.value) : null }));
  };
  return Object.freeze({
    tag: s(r.tag), alias: s(r.alias), lock: s(r.lock), classType: s(r.classType), type: s(r.type),
    checkboxChecked: b(r.checkboxChecked),
    dropdownItems: items(r.dropdownItems),
    dropdownSelectedValue: s(r.dropdownSelectedValue),
    dateIso: s(r.dateIso),
    // GH #420 U2 round 16: the control's OWN text (richText inline controls only; null for
    // every other type/classType, same as the other typed-value fields above).
    text: s(r.text),
    paragraph: s(r.paragraph),
    blockPosition: n(r.blockPosition),
  });
}

/** GH #323: one driver chart row -> the inventory row (docx-charts-read.cjs): the chart type, its size in EMU, its own (empty) body paragraph and the body element right before it, and the
 * series / categories inflated from the driver's JSON strings. A string that does not parse, or a failed read, is named ('UNOBSERVABLE:<reason>'), never a guessed value.
 * GH #379 U2b: `title` (plain string, null, or a NAMED gap -- docx-charts-read.cjs's own GetTitle()/rich-text cross-check already decided this, passed through unchanged) and `legend`
 * ({present, position} or a NAMED-gap string) pass through the same way. */
function chartRowOf(r) {
  const s = v => (typeof v === 'string' ? v : null);
  const n = v => (typeof v === 'number' && Number.isFinite(v) ? v : (typeof v === 'string' ? v : null));
  const inflate = v => {
    if (typeof v !== 'string') return null;
    if (v.startsWith('UNOBSERVABLE:')) return v;
    try { return JSON.parse(v); } catch { return 'UNOBSERVABLE:chart-json-unparsable'; }
  };
  const passthrough = v => (v && typeof v === 'object') || typeof v === 'string' || v === null ? v : null;
  return Object.freeze({ index: r.index, type: s(r.type), widthEmu: n(r.cx), heightEmu: n(r.cy), paragraph: s(r.paragraph), previous: s(r.previous), series: inflate(r.seriesJson), categories: inflate(r.categoriesJson),
    title: passthrough(r.title), legend: passthrough(r.legend) });
}

function tableFormatOf(f) {
  if (typeof f === 'string') return Object.freeze({ borders: f, shading: f, cellMargins: f, indent: f, width: f, style: f });
  const src = f && typeof f === 'object' ? f : {};
  return Object.freeze({
    borders: Object.freeze(Object.fromEntries(BORDER_EDGES.map(e => [e, borderVal(src.borders && src.borders[e])]))),
    shading: shadingVal(src.shading),
    cellMargins: Object.freeze(Object.fromEntries(MARGIN_EDGES.map(e => [e, marginVal(src.cellMargins && src.cellMargins[e])]))),
    indent: typeof src.indent === 'number' && Number.isFinite(src.indent) ? src.indent : unobservableOr(src.indent, null),
    width: widthVal(src.width),
    style: src.style === undefined ? null : src.style,
  });
}

/** GH #226 3: the driver's per-note chain records, normalized: { paragraphs: string[], complete: boolean, stop: string }; anything malformed = that note NAMED incomplete (never dropped); a non-array = null (unread). */
function noteChainsOf(list) {
  if (!Array.isArray(list)) return null;
  return Object.freeze(list.map(c => (c && Array.isArray(c.paragraphs)
    ? Object.freeze({ paragraphs: Object.freeze(c.paragraphs.map(String)), complete: c.complete === true, stop: typeof c.stop === 'string' ? c.stop : 'unknown' })
    : Object.freeze({ paragraphs: Object.freeze([]), complete: false, stop: 'malformed' }))));
}

/** GH #269b: the driver's comment rows, normalized: a measured value or a NAMED 'UNOBSERVABLE:<reason>' string per field (kept as-is), a missing field = null; a non-array = null (unread, NOT an empty list); a malformed row = a row whose every field is NAMED malformed (never dropped). */
const COMMENT_MALFORMED = 'UNOBSERVABLE:malformed-row';
const unobs = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;
/** GH #376: the session identity the driver attached (config-source.cjs's sessionUserOf, Node-side, never a browser read) -- { id, name }, a NAMED 'UNOBSERVABLE:<reason>' string, or null (unread: includeComments was not requested). */
function sessionUserRowOf(v) {
  if (v === null || v === undefined) return null;
  if (unobs(v)) return v;
  if (typeof v === 'object' && typeof v.id === 'string' && typeof v.name === 'string') return Object.freeze({ id: v.id, name: v.name });
  return COMMENT_MALFORMED;
}
/** GH #429: docx-driver.cjs's own `docInfo.core` (docProps/core.xml via doc.GetCore(), opt-in on
 * includeCoreProperties) -- per field a string value, null (the engine reports nothing), or a
 * NAMED 'UNOBSERVABLE:<reason>' string kept as-is (a missing getter, a throw, or -- lastModifiedBy/
 * modified, ALWAYS -- the driver's own stamped-by-server marker, never the editor's stale cached
 * value: GH #429 U1 LIVE finding, a fresh session's GetLastModifiedBy/GetModified answered the
 * FIXTURE's own original metadata, not this write's). A non-object (unread: includeCoreProperties
 * was not requested) = null. */
const CORE_FIELDS = Object.freeze(['title', 'subject', 'keywords', 'creator', 'lastModifiedBy', 'created', 'modified']);
function coreOf(v) {
  if (v === null || v === undefined) return null;
  // docx-driver.cjs's own whole-field fallback (doc.GetCore() itself missing/falsy) -- a bare
  // NAMED string, kept as-is, never collapsed into the same null as "not requested".
  if (unobs(v)) return v;
  if (typeof v !== 'object') return 'UNOBSERVABLE:malformed-core';
  const out = {};
  for (const f of CORE_FIELDS) {
    const x = v[f];
    out[f] = typeof x === 'string' ? x : (x === null || x === undefined ? null : 'UNOBSERVABLE:malformed-field');
  }
  return Object.freeze(out);
}
/** GH #418: docx-driver.cjs's own `docInfo.trackChanges` ({ trackModeOn, pendingRevisionCount,
 * textChanges: { TextAdd, TextRem } } or an 'UNOBSERVABLE:<reason>' string), normalized the SAME
 * way every other document-level field here is -- a malformed shape becomes the string itself
 * (never silently reshaped into a passing zero or false), so the write-side gate (paragraph-
 * lookup.cjs's `trackChangesRefusal`) can tell "confirmed clean" apart from "could not confirm". */
function trackChangesOf(v) {
  // genuinely not attempted (an older driver response, or a test double that predates this
  // field) -- stays undefined, NEVER manufactured into an 'UNOBSERVABLE:...' claim: the
  // write-side gate (paragraph-lookup.cjs's `trackChangesRefusal`) treats undefined as "not
  // asked", and a real try/catch failure (the driver's own 'UNOBSERVABLE:trackChanges: ...'
  // string, produced only when a live read actually ran and threw) as "asked, could not confirm".
  if (v === undefined) return undefined;
  if (unobs(v)) return v;
  if (!v || typeof v !== 'object' || typeof v.trackModeOn !== 'boolean' || !Number.isInteger(v.pendingRevisionCount) || v.pendingRevisionCount < 0) {
    return 'UNOBSERVABLE:trackChanges: malformed shape';
  }
  const tc = v.textChanges && typeof v.textChanges === 'object' ? v.textChanges : {};
  const safePrimitiveOf = x => (x === null || typeof x === 'string' || typeof x === 'number' || typeof x === 'boolean' ? x : null);
  // GH #418 fix: `reviewedElement` is now carried through, additively -- a row
  // without one (an older driver response, or a test double that predates this field) gets
  // `null`, the SAME "not asked" meaning `trackChangesContextOf()`/`revisionInfoOf()` already
  // treat as "fall back to the pre-fix, document-wide text match" (see those functions' own
  // header comments). An existing caller that never supplies `reviewedElement` sees no change at
  // all: `rowsOf()`'s own OTHER fields are untouched.
  const rowsOf = list => (Array.isArray(list) ? Object.freeze(list.filter(e => e && typeof e === 'object').map(e => Object.freeze({ author: String(e.author || ''), text: String(e.text || ''), reviewedElement: safePrimitiveOf(e.reviewedElement) }))) : Object.freeze([]));
  // GH #469 (Track Changes 2/10): docx-driver.cjs's own `allChanges` -- EVERY review-report
  // entry, every Type, with the two additional fields a LIVE run confirmed the sanitized
  // GetReviewReport().ToJSON() entry exposes (Date, ReviewedElement) plus `authorSeq` (this
  // entry's own position within its author's report[author] array -- the ONLY ordering axis
  // measured stable across reopen/edit).
  // A malformed row's own `type`/`date`/`reviewedElement`/`authorSeq` are each re-validated
  // separately here (never trusting the driver's shape unchecked, the same discipline every
  // other field on this function already follows) -- a row whose `authorSeq` is not a
  // non-negative integer is dropped entirely (read_tracked_changes's sequence-number derivation
  // cannot use it), never kept with a guessed position.
  const allChanges = Array.isArray(v.allChanges) ? Object.freeze(v.allChanges
    .filter(e => e && typeof e === 'object' && Number.isInteger(e.authorSeq) && e.authorSeq >= 0)
    .map(e => Object.freeze({
      author: String(e.author || ''),
      type: typeof e.type === 'string' ? e.type : 'UNOBSERVABLE:non-string-type',
      value: String(e.value || ''),
      date: safePrimitiveOf(e.date),
      reviewedElement: safePrimitiveOf(e.reviewedElement),
      authorSeq: e.authorSeq,
    }))) : Object.freeze([]);
  return Object.freeze({
    trackModeOn: v.trackModeOn,
    pendingRevisionCount: v.pendingRevisionCount,
    textChanges: Object.freeze({ TextAdd: rowsOf(tc.TextAdd), TextRem: rowsOf(tc.TextRem) }),
    allChanges,
  });
}

/**
 * GH #418: read_text's own revision-aware text + the per-block `revisions` list. `inv.document.
 * trackChanges.textChanges` ({ TextAdd, TextRem }, each [{author, text}]) comes from docx-
 * driver.cjs's own GetReviewReport() read, normalized by `trackChangesOf` above.
 *
 * A tracked-DELETED run is excluded from the visible text ONLY when the match is UNAMBIGUOUS:
 * its text equals EXACTLY ONE TextRem entry's Value, globally, AND that exact text occurs on
 * EXACTLY ONE run, globally (across every block this call sees -- not just this one). Any other
 * shape a deletion could take (the same Value twice, the same run-text reused elsewhere, a
 * deletion spanning more than one run so no SINGLE run equals the full Value) is a NAMED
 * ambiguity: the block's text is left UNCHANGED (never half-corrected) and `revisionTextAmbiguous:
 * true` is set, so a caller does not silently receive deleted text as if it were current content.
 *
 * A TRACKED-INSERTED run is never excluded (inserted text IS current content) -- it is only
 * ATTRIBUTED into `revisions[]`, under the SAME unambiguous-match rule; an ambiguous insert is
 * simply omitted from `revisions[]` (never guessed), and never sets `revisionTextAmbiguous`
 * (nothing about the TEXT itself is in doubt for an insertion).
 *
 * `trackChangesContextOf(document)` precomputes the two "exactly once, globally" counts ONE time
 * per read_text call (never per-block), shared by every block's own `revisionInfoOf`.
 *
 * KNOWN CONSERVATIVE OVER-FLAGGING (the card's own review, non-blocking, named rather than fixed): the
 * substring pre-filter (`rawText.indexOf(e.text) >= 0`) can flag a block `revisionTextAmbiguous`
 * even when the "deletion" it saw is only incidentally a SUBSTRING of an unrelated, longer run's
 * text (never its own standalone run) -- the run-level check then finds no run matching the
 * Value exactly and marks it ambiguous. This never loses data (the text is left unchanged either
 * way) and never mis-attributes a revision -- it only means a block can be flagged ambiguous
 * slightly more often than a human would call genuinely uncertain. A tighter filter would need to
 * reconstruct run boundaries before the candidate check, which this v1 does not attempt.
 *
 * WHEN THE DOCUMENT-LEVEL READ ITSELF FAILED (`inv.document === null`, docx-driver.cjs's own
 * `richOutcome()` fallback on a genuinely failed property read): `trackChangesContextOf` returns
 * empty TextAdd/TextRem lists (nothing to match against), so every block's text comes back
 * UNCHANGED -- including any tracked-deleted content, with NO `revisionTextAmbiguous` flag set,
 * since no candidate deletion was ever found to flag. The document-level `trackChanges: null` in
 * read_text's own result IS the signal that this happened (null means "never confirmed", not
 * "confirmed clean") -- but a caller reading `blocks[].text` without checking the top-level
 * `trackChanges` field first could mistake unflagged, uncleaned text for a confirmed-clean read.
 * The write-side gate does not have this exposure (`revision-state-unobservable` refuses outright
 * on the same `document === null` shape, GH #418 v2) -- this is a read-only, documented gap.
 *
 * MOVED HERE from src/server/read-tools.cjs (GH #470): this and the four functions below it were
 * read-only projection helpers living in the server layer, reused unchanged -- read-tools.cjs
 * re-exports the SAME names, imported back from here, so every existing caller/test is
 * unaffected. The move was required, not cosmetic: GH #470's write-side family needs
 * `trackedChangesListOf` too (to resolve a #469 identifier before dispatch), and the DOCX adapter
 * boundary gate (test/static/docx-adapter-boundary.test.cjs) forbids any file under
 * src/adapters/docx from importing outside that tree -- these functions belong in the adapter's
 * own inventory module, same as `trackChangesOf`/`protectionOf` above, not in the server layer.
 */
function trackChangesContextOf(document, blocks) {
  const tc = document && document.trackChanges && typeof document.trackChanges === 'object' ? document.trackChanges : null;
  const textAdd = tc && Array.isArray(tc.textChanges && tc.textChanges.TextAdd) ? tc.textChanges.TextAdd : [];
  const textRem = tc && Array.isArray(tc.textChanges && tc.textChanges.TextRem) ? tc.textChanges.TextRem : [];
  const countOf = list => { const m = new Map(); for (const e of list) { if (e && typeof e.text === 'string') m.set(e.text, (m.get(e.text) || 0) + 1); } return m; };
  const runTextCount = new Map();
  for (const b of blocks) if (Array.isArray(b.runs)) for (const r of b.runs) runTextCount.set(r.text, (runTextCount.get(r.text) || 0) + 1);
  // GH #418 fix (review tightening): how many blocks, document-wide, carry each CONFIRMED
  // engineInternalId -- exactly one means that id uniquely identifies its OWNING block, anywhere
  // in this read, not just when the CURRENT block being checked happens to be the one carrying
  // it. revisionInfoOf's own reviewedElement-binding below only trusts this as "owner known" on
  // that exact-one case; zero or 2+ blocks sharing the id falls back to the pre-fix, document-
  // wide text match for that entry -- the SAME "never guess" discipline every other ambiguity
  // check in this file already follows, applied to OWNERSHIP itself, not just to run matching.
  const confirmedBlockId = v => (typeof v === 'string' && v.indexOf('UNOBSERVABLE:') !== 0 ? v : null);
  const engineIdCount = new Map();
  for (const b of blocks) { const id = confirmedBlockId(b.engineInternalId); if (id !== null) engineIdCount.set(id, (engineIdCount.get(id) || 0) + 1); }
  return { textAdd, textRem, remValueCount: countOf(textRem), addValueCount: countOf(textAdd), runTextCount, engineIdCount };
}

/**
 * GH #469 (Track Changes 2/10, parent #467): list every pending change with its type, author,
 * date, affected text/object, and a STABLE IDENTIFIER the accept/reject units (#470-#473) will
 * target. A DEDICATED operation (read_tracked_changes), not a read_text extension -- named
 * decision: read_text's own contract (byte-identical output when nothing is pending, GH #468) is
 * about TEXT VIEWS, and the units this unit feeds need a minimal, identifier-keyed list, not
 * mixed into read_text's block/text payload. Matches the existing one-op-per-concern convention
 * (read_tables, read_page_setup, read_numbering, ... are all their own operations too).
 *
 * MEASURED INPUT (a prior LIVE run's own derived-identifier conclusion, against this same engine):
 * the Builder API's sanitized GetReviewReport().ToJSON() entries expose Date, ReviewedElement,
 * Type, Value -- no stable id field. The per-author array ORDER is reopen-stable and edit-stable
 * (measured); a DERIVED identifier (Type + Value + Date + ReviewedElement + the containing
 * paragraph's own engine-native internal id + a within-paragraph sequence number) is therefore
 * stable across reopen and edits, per the measured data, and the own-fields combination already
 * separates a "two identical changes" (same type/value/date/author in two different paragraphs)
 * collision case.
 *
 * GH #418 fix (a LIVE finding): a TextAdd/TextRem entry's own
 * LOCATION is now resolved by `reviewedElement` FIRST (`locateChangeBlockByReviewedElement`,
 * below -- the SAME ownership check `revisionInfoOf`'s own `ownerOf` already trusts for
 * read_text), falling back to the document-wide value match ONLY when reviewedElement itself
 * cannot resolve to exactly one block. This SUPERSEDES the ordering the two bullets below
 * ("SCOPE FOR THIS LANDING" / GH #479 U2 v4) describe, which tried the value match FIRST and
 * only consulted reviewedElement when the value match came back `ambiguous-or-absent` -- a
 * CONFIDENT but WRONG value match (an unrelated block whose own run happens to carry the SAME
 * text as the real target's deleted/inserted value -- measured LIVE) is neither
 * ambiguous nor absent, so it never reached that fallback at all. The bullets are kept, not
 * rewritten, because they still correctly describe what the value-match FALLBACK path does once
 * it is reached; only the ORDER changed.
 *
 * GH #418 fix, CORRECTED after a LIVE regression (a LIVE finding): the first cut of the reorder
 * above (`reviewedElement` first, PERIOD) always dropped the identifier to `null` on a
 * reviewedElement-resolved row, even when the document-wide value match ALSO resolved to the
 * SAME block -- in measured live data `reviewedElement` almost always resolves, so this made
 * `identifier` null on nearly every TextAdd/TextRem row, and the accept/reject units (#470/#471)
 * have no OTHER input to target a change by. The two checks are now run TOGETHER, never one
 * blindly preferred: `locateChangeBlock`'s value match always runs too (not gated on
 * `reviewedElement` failing), and
 *   - when it AGREES with `reviewedElement` (the SAME block) the row gets the full, pre-reorder
 *     resolution -- object + a non-null identifier, the formula unchanged;
 *   - when it DISAGREES (a different block) or cannot resolve at all, `reviewedElement` still
 *     wins the LOCATION (that is the fix: ownership over a confident-but-wrong value match), but
 *     the identifier stays `null` -- the scheme was only ever measured stable for the value-
 *     matched resolution, and a disagreement is itself informative (`object` carries the
 *     reviewedElement's own block; a value-match that resolved to a DIFFERENT block is named,
 *     with that block's own index, so a caller can tell the two apart).
 *
 * SCOPE FOR THIS LANDING, NAMED (the same "never guess, name the boundary" discipline GH #468's
 * own table/list exclusion already follows):
 *   - TextAdd/TextRem entries (type: insertion/deletion) get FULL resolution -- object + a
 *     non-null identifier -- when (a) their Value text matches exactly one run, document-wide
 *     (the SAME ambiguity rule trackChangesContextOf/revisionInfoOf already enforce for
 *     read_text, reused here verbatim rather than re-derived), (b) that run's own paragraph
 *     carries a genuine (non-UNOBSERVABLE, non-null) engineInternalId, AND (c) `reviewedElement`
 *     either cannot resolve at all OR resolves to that SAME block. When `reviewedElement`
 *     resolves to a DIFFERENT block than the value match (or the value match fails while
 *     `reviewedElement` still resolves), the row gets `object` (the `reviewedElement`'s own
 *     block) but no identifier -- the identifier scheme was measured stable only for the
 *     agreeing, run-text-matched case.
 *   - Every OTHER entry -- any other Type (formatting/paragraph-property/table-property/move/...,
 *     whose own Value/location shape this unit has NOT yet measured) or an unresolved TextAdd/
 *     TextRem -- is still LISTED (type/author/date/reviewedElement, `type: 'other'` + `rawType`
 *     preserved for the ones not yet mapped); `identifier` stays `null` for every such row (this
 *     unit's identifier scheme is scoped to insertion/deletion only, above) -- NEVER a guessed
 *     identifier. This is an explicit boundary for THIS unit, not a claim those types cannot ever
 *     get one.
 *   - r4 (GH #479 U1, a LIVE finding -- a formatting-only TextPr
 *     entry's own `reviewedElement` equalled the engine's internal id of the top-level paragraph
 *     it sits in, not a run-text match: a formatting change carries no run text of its own to
 *     locate by): an unmapped-type entry's LOCATION (only -- never its identifier) is resolved by
 *     `locateChangeBlockByReviewedElement`, matching `reviewedElement` against every top-level
 *     block's own `engineInternalId`, the SAME field a resolved TextAdd/TextRem row already
 *     carries. Zero matches (a table cell, a header -- no top-level block carries that id) or more
 *     than one match both fail closed, named (`revision-location-unresolved` /
 *     `revision-location-ambiguous`), never guessed; a missing `reviewedElement` itself stays
 *     `type-not-yet-supported` (nothing to match against). A resolved row's `object` carries
 *     `blockIndex` + `engineInternalId`, `identifier` stays `null`,
 *     `unresolvedReason: 'change-identifier-not-supported-for-type'` -- named so a caller reading
 *     only `unresolvedReason` (rather than `object`) is not misled into thinking the row is fully
 *     unresolved when its location, specifically, now is.
 *   - A table cell or list item carries no run breakdown (the SAME v1 boundary read_text's own
 *     `textOf` branches document) -- a TextAdd/TextRem entry whose Value text is found ONLY
 *     inside a table/list block's own text is named `value-in-table-or-list-not-revision-
 *     processed`, distinct from a genuinely ambiguous or absent match.
 *   - GH #479 U2 v4 (a LIVE finding -- a pending DELETION's own Value was ABSENT from every
 *     block's run-text match while the document's global track mode is ON, even though the SAME
 *     change resolves via run-text matching once track mode is off: the deleted run's own text is
 *     excluded from the live run read while it is pending, under track mode): when `locateChangeBlock`
 *     fails with `ambiguous-or-absent-value-match` specifically (never `empty-value` or
 *     `value-in-table-or-list-not-revision-processed`, which name a different cause), this unit
 *     falls back to the SAME `locateChangeBlockByReviewedElement` r4 already uses for unmapped
 *     types -- a TextAdd/TextRem row carries its own `reviewedElement` too (read into `row`
 *     unconditionally, above). If THAT also fails to resolve, the row stays refused exactly as
 *     before (`ambiguous-or-absent-value-match`), never guessed. If it resolves, the row's LOCATION
 *     (only) is set, the SAME `identifier: null` / named-boundary shape r4's own fallback uses --
 *     this unit's `derivedChangeIdentifier` scheme (below) was measured stable only for the
 *     PRIMARY, run-text-matched resolution, so extending it to a reviewedElement-resolved
 *     insertion/deletion is explicitly NOT done here (`unresolvedReason:
 *     'change-identifier-not-supported-for-reviewed-element-fallback'`, distinct from r4's own
 *     `-for-type` reason so a caller can tell the two fallback paths apart).
 *
 * `GetInternalId()`'s PUBLIC-API status is UNCONFIRMED (docx-driver.cjs's own comment on
 * `engineInternalId`) -- this unit never trusts it blindly: an UNOBSERVABLE-prefixed or null
 * engineInternalId refuses the identifier for that entry, the same fail-closed discipline every
 * other UNOBSERVABLE field in this module already gets.
 */
const CHANGE_TYPE_OF = Object.freeze({ TextAdd: 'insertion', TextRem: 'deletion' });

/** Locates the UNIQUE block index whose own run text exactly equals `value` -- the SAME
 * ambiguity rule trackChangesContextOf/revisionInfoOf already compute (`addValueCount`/
 * `remValueCount`/`runTextCount`), reused rather than re-derived so the two units can never
 * silently disagree about what counts as "unambiguous". Returns `{ ok: true, blockIndex }` or
 * `{ ok: false, reason }` -- never a guessed index. `kind` is `'insertion'` or `'deletion'`
 * (anything else is refused by the caller before this is reached).
 */
function locateChangeBlock(value, kind, blocks, ctx) {
  if (!value) return { ok: false, reason: 'empty-value' };
  const valueCount = kind === 'insertion' ? ctx.addValueCount : ctx.remValueCount;
  if ((valueCount.get(value) || 0) !== 1 || (ctx.runTextCount.get(value) || 0) !== 1) {
    // distinguish "lives only in a table/list" (a NAMED v1 boundary) from a genuine ambiguity or
    // absence -- table/list blocks never contribute to ctx.runTextCount (trackChangesContextOf
    // only walks `b.runs`), so this check is independent of the paragraph-only count above.
    const inTableOrList = blocks.some(b => (b.kind === 'table' && b.rows.some(r => r.some(c => typeof c.text === 'string' && c.text.indexOf(value) >= 0)))
      || (b.kind === 'list' && Array.isArray(b.items) && b.items.some(it => typeof it.text === 'string' && it.text.indexOf(value) >= 0)));
    return { ok: false, reason: inTableOrList ? 'value-in-table-or-list-not-revision-processed' : 'ambiguous-or-absent-value-match' };
  }
  const blockIndex = blocks.findIndex(b => Array.isArray(b.runs) && b.runs.some(r => r.text === value));
  if (blockIndex < 0) return { ok: false, reason: 'ambiguous-or-absent-value-match' };
  return { ok: true, blockIndex };
}

/** r4 (GH #479 U1, a LIVE finding): locates an unmapped-type ('other') change's own
 * top-level block by `reviewedElement` instead of a run-text match -- a formatting-only entry
 * carries no run text of its own, but LIVE measurement showed its `reviewedElement` equals the
 * engine's own internal id (`engineInternalId`, same field `locateChangeBlock`'s resolved rows
 * already carry) of the paragraph it sits in. Never guessed: a missing `reviewedElement`, an
 * AMBIGUOUS match (more than one block carries it), or (see below) an unprovable position all
 * refuse, named.
 *
 * GH #479 U2 v6 (a LIVE finding + GO on the card's own comment thread): the PRIMARY match above
 * compares `reviewedElement` against `blocks[].engineInternalId` -- which inventory.cjs's own
 * attachTo() attaches by a TEXT match between the HTML projection and the per-paragraph array,
 * and can leave `null` even when the raw engine genuinely has that id for a block (measured: a
 * track-mode pending-deletion paragraph). When the primary match finds NOTHING (never when it
 * is ambiguous -- that stays refused exactly as before), this falls back to the SAME
 * `reviewedElement`, by POSITION, against `topLevelIds` (docx-driver.cjs's own positional
 * id+classType capture of EVERY top-level element, `document.topLevelIds`) -- optional, `null`/
 * absent on any caller that does not have it (a sliced read, or any pre-existing caller that
 * does not pass it). A position is trusted ONLY under ALL three conditions below; missing any
 * one of them is `reviewed-element-position-unprovable`, never a guess:
 *   (a) `topLevelIds.length === blocks.length` -- the two arrays are only POSITIONALLY
 *       comparable at all when they carry the SAME count (no filtering/merging divergence)
 *   (b) EXACTLY one `topLevelIds` entry carries this `reviewedElement`
 *   (c) that entry's own `classType` is `'paragraph'`, AND the block at the SAME index is
 *       paragraph-shaped (`kind` paragraph/heading/list_item) -- never a table/list block
 */
function locateChangeBlockByReviewedElement(reviewedElement, blocks, topLevelIds, tableCellIds, drawingContentIds, sdtContentIds) {
  if (reviewedElement === null || reviewedElement === undefined || reviewedElement === '') return { ok: false, reason: 'type-not-yet-supported' };
  const want = String(reviewedElement);
  const matchedBlockIndexes = [];
  // GH #480 U3 (parent #467, tracker #370): a LIST ITEM is its own top-level
  // paragraph at the engine level (OOXML has no wrapper element for a list -- only numPr on the
  // `<w:p>`; see attachProperties()'s own header comment, "a list item ... genuinely is its own
  // top-level payload.paragraphs entry"), so its `reviewedElement` can equal an ITEM's own
  // engineInternalId, never the parent `list` block's (attachTo() is called per ITEM for a list
  // block, never on the block itself -- `blocks[i].engineInternalId` for `kind:'list'` is always
  // undefined). Checked HERE, in the SAME primary scan, against the field attachProperties()
  // already populates (positional attach when document-wide proven, text-match otherwise -- no
  // new driver capture needed or added, unlike tableCellIds/drawingContentIds/sdtContentIds
  // below, which name a document-level id list the driver provides FOR ANOTHER axis entirely).
  const matchedListItems = [];
  for (let i = 0; i < blocks.length; i++) {
    const id = blocks[i].engineInternalId;
    if (typeof id === 'string' && id.indexOf('UNOBSERVABLE:') !== 0 && id === want) matchedBlockIndexes.push(i);
    if (blocks[i].kind === 'list' && Array.isArray(blocks[i].items)) {
      blocks[i].items.forEach((it, item) => {
        const itemId = it && it.engineInternalId;
        if (typeof itemId === 'string' && itemId.indexOf('UNOBSERVABLE:') !== 0 && itemId === want) matchedListItems.push({ blockIndex: i, item });
      });
    }
  }
  const totalMatches = matchedBlockIndexes.length + matchedListItems.length;
  if (totalMatches === 1) {
    return matchedBlockIndexes.length === 1
      ? { ok: true, blockIndex: matchedBlockIndexes[0] }
      : { ok: true, blockIndex: matchedListItems[0].blockIndex, inList: true, item: matchedListItems[0].item };
  }
  if (totalMatches > 1) return { ok: false, reason: 'revision-location-ambiguous', matchedBlockIndexes, ...(matchedListItems.length ? { matchedListItems } : {}) };
  if (!Array.isArray(topLevelIds) || topLevelIds.length !== blocks.length) return { ok: false, reason: 'revision-location-unresolved' };
  const positional = topLevelIds.filter(t => t && typeof t.id === 'string' && t.id.indexOf('UNOBSERVABLE:') !== 0 && t.id === want);
  if (positional.length === 1 && positional[0].classType === 'paragraph') {
    const idx = positional[0].index;
    const block = Number.isInteger(idx) ? blocks[idx] : undefined;
    if (block && ['paragraph', 'heading', 'list_item'].includes(block.kind)) return { ok: true, blockIndex: idx };
  }
  // GH #479 U10: a TABLE-level change (the table's own id) is placed on that table's block -- (d) the same count / kind guards as above, with the table class and block kind.
  // Opt-in: only when the document's cell ids were captured at all (`tableCellIds` is an array) -- the earlier classType guard above stays exactly as it was for every caller without them.
  if (Array.isArray(tableCellIds) && positional.length === 1 && positional[0].classType === 'table') {
    const idx = positional[0].index;
    const block = Number.isInteger(idx) ? blocks[idx] : undefined;
    if (block && block.kind === 'table') return { ok: true, blockIndex: idx, inTable: true };
  }
  // GH #479 U10: a change inside a table CELL names the cell paragraph. Placed on the table's block when EXACTLY one captured cell paragraph carries the id and
  // the table ordinal maps to a table block -- the same one-match rule, never a guess. The ids are per top-level table (a nested table is not captured).
  if (positional.length === 0 && Array.isArray(tableCellIds)) {
    const cells = tableCellIds.filter(t => t && typeof t.id === 'string' && t.id.indexOf('UNOBSERVABLE:') !== 0 && t.id === want);
    if (cells.length === 1) {
      const tableBlocks = blocks.map((b, i) => (b.kind === 'table' ? i : -1)).filter(i => i >= 0);
      // the table ordinal is only a block mapping when the engine's top-level tables and the inventory's table blocks are the SAME set (one block per table)
      const sameTables = topLevelIds.filter(t => t && t.classType === 'table').length === tableBlocks.length;
      const idx = sameTables ? tableBlocks[cells[0].tableIndex] : undefined;
      if (idx !== undefined) return { ok: true, blockIndex: idx, inTable: true, cell: { row: cells[0].row, col: cells[0].col } };
    }
  }
  // GH #479 U10 v12: a change inside a DRAWING's text names the shape's own paragraph. Placed on the HOST paragraph's block when EXACTLY one captured drawing
  // paragraph carries the id and the host index names a paragraph-shaped block -- the same one-match rule, opt-in on the field having been read.
  if (positional.length === 0 && Array.isArray(drawingContentIds)) {
    const hits = drawingContentIds.filter(t => t && typeof t.id === 'string' && t.id.indexOf('UNOBSERVABLE:') !== 0 && t.id === want);
    if (hits.length === 1) {
      const block = blocks[hits[0].hostIndex];
      if (block && ['paragraph', 'heading', 'list_item'].includes(block.kind)) return { ok: true, blockIndex: hits[0].hostIndex, inDrawing: true };
    }
  }
  // GH #479 U10.11: a change inside a BLOCK content control (a TOC is one) names a paragraph of the control's content. Placed on the control's own block when EXACTLY one
  // captured paragraph carries the id and the control's top-level index names a block -- the same one-match rule.
  if (positional.length === 0 && Array.isArray(sdtContentIds)) {
    const hits = sdtContentIds.filter(t => t && typeof t.id === 'string' && t.id.indexOf('UNOBSERVABLE:') !== 0 && t.id === want);
    if (hits.length === 1 && blocks[hits[0].hostIndex] !== undefined) return { ok: true, blockIndex: hits[0].hostIndex, inSdt: true };
  }
  return { ok: false, reason: 'reviewed-element-position-unprovable' };
}

/** The derived stable identifier: a sha256 of every field the measured-input conclusion above names (Type,
 * Value, Date, ReviewedElement, the paragraph's engineInternalId, the within-paragraph sequence
 * number), PLUS `author` as an extra, strictly-safer margin beyond the minimal measured formula
 * -- adding a field that is itself trivially stable can only reduce collision risk, never raise
 * it, and the identifier is opaque by design (never parsed back into its parts by a caller).
 * Truncated to 16 hex chars, the SAME length this module's own `shortHash` (locator.fingerprint)
 * uses, for consistency across this codebase's derived-id conventions. */
function derivedChangeIdentifier({ type, value, date, reviewedElement, author, engineInternalId, sequence }) {
  const input = [type, value, String(date), String(reviewedElement), author, engineInternalId, String(sequence)].join('|');
  return crypto.createHash('sha256').update(input).digest('hex').slice(0, 16);
}

/**
 * GH #480 U2 B (parent #467, tracker #370, "a mert alapon" -- U1 LIVE finding
 * internal tracker, Q3: the live `read_tracked_changes` identifier is document-documented UNSTABLE across
 * a save/reload (GH #470 v14), but the STORED `w:id` on a table-cell `<w:ins>`/`<w:del>` is
 * stable, unique, and survives a no-op re-save -- measured LIVE, same comment). A change the
 * REVIEWEDELEMENT-ownership branch above already placed in a table cell (`byReviewedElement.
 * inTable === true`, `cell: {row,col}`) carries no identifier through the LIVE path at all
 * (`change-identifier-not-supported-for-reviewed-element-fallback`) -- this looks up that SAME
 * cell's own stored revisions (attached to `document.storedTableCellRevisions`, table-list-
 * revision-view-xml.cjs's own `cellRevisions` shape, by `blockIndex`'s table ordinal) for the
 * ONE entry whose `kind`/`author`/date-to-the-second agrees with this row, and derives a key
 * from the STORED `w:id` + `author` + that second-precision date + the cell's own anchor text
 * (its live FINAL text -- unique within the cell, and together with `w:id` a strictly-safer
 * margin beyond it, the SAME "can only reduce collision risk" reasoning `derivedChangeIdentifier`
 * already states). VALIDITY SCOPE, named here because the key's own meaning depends on it: the
 * `w:id` is stable WITHIN the stored package; it is NOT measured stable across a re-save that
 * itself renumbers revision ids (not probed by this unit -- the U1 card's own Q3 found the LIVE
 * identifier's instability, not the stored w:id's; a future round should measure this
 * separately before this key is trusted across a write). Returns null -- never a guess -- when
 * `storedTableCellRevisions` is absent, the table ordinal cannot be derived, zero or more than
 * one stored entry matches, or the matching entry carries no `w:id`.
 */
const STORED_REVISION_KIND_OF = Object.freeze({ insertion: 'ins', deletion: 'del' });
/**
 * GH #480 U2 B kor2 (LIVE finding): the LIVE `e.date` (GetReviewReport's
 * own Date field) is an EPOCH-MILLISECOND NUMBER (measured: `1795375055000`), not an ISO string --
 * the kor1 docx-gh469-tracked-changes-list.test.cjs fixture's ISO-string date is a HAND-BUILT
 * shape, never itself measured LIVE (U1's own card never asked this question). The stored
 * `w:date` attribute is an ISO string (`"2026-11-22T19:19:13Z"`, ECMA-376's own format). The two
 * sides therefore NEVER meet on a shared textual form -- this derives a single, shared second-
 * precision EPOCH NUMBER from either shape: a number is floor(ms/1000); a string is Date.parse()ed
 * and floor(ms/1000)ed; neither -> null (fail-closed: null is NEVER treated as a match against
 * another null below -- two un-parseable dates are not "the same date", they are both unknown).
 */
function secondPrecisionDate(d) {
  if (typeof d === 'number' && Number.isFinite(d)) return Math.floor(d / 1000);
  if (typeof d === 'string') { const t = Date.parse(d); return Number.isNaN(t) ? null : Math.floor(t / 1000); }
  return null;
}
function storedTableCellChangeKey({ type, author, date, blocks, blockIndex, cell, document }) {
  const storedKind = STORED_REVISION_KIND_OF[type];
  const storedCellRevisions = document && document.storedTableCellRevisions;
  if (!storedKind || !Array.isArray(storedCellRevisions) || !cell || !Number.isInteger(cell.row) || !Number.isInteger(cell.col)) return null;
  const tableBlocks = blocks.map((b, i) => (b.kind === 'table' ? i : -1)).filter(i => i >= 0);
  const tableOrdinal = tableBlocks.indexOf(blockIndex);
  if (tableOrdinal < 0) return null;
  const tableRevisions = storedCellRevisions[tableOrdinal];
  const cellRevisions = Array.isArray(tableRevisions) && Array.isArray(tableRevisions[cell.row]) ? tableRevisions[cell.row][cell.col] : null;
  if (!Array.isArray(cellRevisions)) return null;
  const wantSecond = secondPrecisionDate(date);
  if (wantSecond === null) return null;
  const candidates = cellRevisions.filter(r => r && r.kind === storedKind && r.author === author && typeof r.id === 'string' && r.id !== '' && secondPrecisionDate(r.date) === wantSecond);
  if (candidates.length !== 1) return null;
  const anchorText = candidates[0].text;
  const input = `table-cell|${candidates[0].id}|${author}|${wantSecond}|${anchorText}`;
  return crypto.createHash('sha256').update(input).digest('hex').slice(0, 16);
}

/**
 * GH #480 U3 (parent #467, tracker #370), the list-item sibling of
 * storedTableCellChangeKey above -- SAME recipe (stored `w:id` + author + second-precision date +
 * the item's own anchor text), SAME validity scope (the stored `w:id`'s stability across a
 * re-save that itself renumbers revision ids is NOT measured here either, same as the cell
 * version), keyed by the list's own ordinal among `kind:'list'` blocks and the item's own index
 * within it, against `document.storedListItemRevisions` ([listOrdinal][item] = revisions[],
 * table-list-revision-view-xml.cjs's own `storedListsWithRevisionsIn` walk, attached by
 * read-tools.cjs the same way `storedTableCellRevisions` is for the cell case). Returns null --
 * never a guess -- on the same absent/no-match/ambiguous/no-id conditions the cell version
 * refuses on.
 */
function storedListItemChangeKey({ type, author, date, blocks, blockIndex, item, document }) {
  const storedKind = STORED_REVISION_KIND_OF[type];
  const storedListItemRevisions = document && document.storedListItemRevisions;
  if (!storedKind || !Array.isArray(storedListItemRevisions) || !Number.isInteger(item)) return null;
  const listBlocks = blocks.map((b, i) => (b.kind === 'list' ? i : -1)).filter(i => i >= 0);
  const listOrdinal = listBlocks.indexOf(blockIndex);
  if (listOrdinal < 0) return null;
  const listRevisions = storedListItemRevisions[listOrdinal];
  const itemRevisions = Array.isArray(listRevisions) ? listRevisions[item] : null;
  if (!Array.isArray(itemRevisions)) return null;
  const wantSecond = secondPrecisionDate(date);
  if (wantSecond === null) return null;
  const candidates = itemRevisions.filter(r => r && r.kind === storedKind && r.author === author && typeof r.id === 'string' && r.id !== '' && secondPrecisionDate(r.date) === wantSecond);
  if (candidates.length !== 1) return null;
  const itemAnchorText = candidates[0].text;
  const itemInput = `list-item|${candidates[0].id}|${author}|${wantSecond}|${itemAnchorText}`;
  return crypto.createHash('sha256').update(itemInput).digest('hex').slice(0, 16);
}

/**
 * The full GH #469 list: every `document.trackChanges.allChanges` entry (docx-driver.cjs's own
 * normalization, via `trackChangesOf` above), resolved where the scope above allows, otherwise
 * named. `pendingRevisionCount`/`allChangesCount` are both carried through so a caller can see
 * whether any row was dropped by this module's own malformed-row filter (never silently hidden).
 */
function trackedChangesListOf(document, blocks) {
  const tc = document && document.trackChanges;
  if (tc === undefined) return null;
  if (!tc || typeof tc !== 'object' || !Number.isInteger(tc.pendingRevisionCount)) return null;
  const allChanges = Array.isArray(tc.allChanges) ? tc.allChanges : [];
  const ctx = trackChangesContextOf(document, blocks);
  // the within-paragraph sequence counter: scoped to (author, blockIndex) -- the ONLY ordering
  // axis measured stable (per-author array order; see docx-driver.cjs's own comment on
  // `authorSeq`). Entries are walked in `authorSeq` order within each author so the counter
  // itself is deterministic from the SAME measured-stable input, never from this array's own
  // (cross-author, unmeasured) flat position.
  const seqCounters = new Map();
  const nextSeq = (author, blockIndex) => {
    const key = `${author}\u0000${blockIndex}`;
    const n = seqCounters.get(key) || 0;
    seqCounters.set(key, n + 1);
    return n;
  };
  const sorted = allChanges.slice().sort((a, b) => (a.author === b.author ? a.authorSeq - b.authorSeq : (a.author < b.author ? -1 : 1)));
  const changes = sorted.map(e => {
    const kind = CHANGE_TYPE_OF[e.type];
    const row = { type: kind || 'other', ...(kind ? {} : { rawType: e.type }), author: e.author, date: e.date, reviewedElement: e.reviewedElement, value: e.value };
    // GH #418 fix (a LIVE finding): computed ONCE, used by BOTH
    // branches below -- the SAME `reviewedElement`-to-`engineInternalId` ownership check
    // `revisionInfoOf`'s own `ownerOf` already trusts for read_text, reused here rather than
    // re-derived. For a TextAdd/TextRem entry this is now tried FIRST (see that branch's own
    // comment for why); for an unmapped type it remains the ONLY location check, unchanged.
    const byReviewedElement = locateChangeBlockByReviewedElement(e.reviewedElement, blocks, document && document.topLevelIds, document && document.tableCellIds, document && document.drawingContentIds, document && document.sdtContentIds);
    if (!kind) {
      if (!byReviewedElement.ok) {
        return { ...row, object: null, identifier: null, unresolvedReason: byReviewedElement.reason, ...(byReviewedElement.matchedBlockIndexes ? { matchedBlockIndexes: byReviewedElement.matchedBlockIndexes } : {}) };
      }
      const otherBlock = blocks[byReviewedElement.blockIndex];
      return { ...row, object: { blockIndex: byReviewedElement.blockIndex, engineInternalId: otherBlock.engineInternalId }, identifier: null, unresolvedReason: 'change-identifier-not-supported-for-type' };
    }
    // GH #418 fix (a LIVE finding), CORRECTED (a LIVE regression): `reviewedElement`
    // still decides OWNERSHIP first, but `locateChangeBlock`'s own value match now ALWAYS runs
    // too (never gated on reviewedElement failing) so the two can be COMPARED -- the first cut of
    // this fix returned `identifier: null` on every reviewedElement-resolved row unconditionally,
    // which broke the accept/reject units (#470/#471) once reviewedElement started resolving on
    // nearly every row in real documents (measured LIVE). Only a genuine DISAGREEMENT (or the
    // value match failing outright) still costs the identifier -- see this function's own header
    // comment for the three-way split.
    const loc = locateChangeBlock(e.value, kind, blocks, ctx);
    const bothAgree = byReviewedElement.ok && loc.ok && loc.blockIndex === byReviewedElement.blockIndex;
    if (bothAgree || (!byReviewedElement.ok && loc.ok)) {
      // either the two checks confirm the SAME block, or reviewedElement itself could not
      // resolve at all and the value match is the only signal -- the pre-fix, full-resolution
      // path, formula unchanged.
      const engineInternalId = blocks[loc.blockIndex].engineInternalId;
      if (typeof engineInternalId !== 'string' || engineInternalId.indexOf('UNOBSERVABLE:') === 0) {
        return { ...row, object: { blockIndex: loc.blockIndex }, identifier: null, unresolvedReason: 'paragraph-internal-id-unavailable' };
      }
      const sequence = nextSeq(e.author, loc.blockIndex);
      const identifier = derivedChangeIdentifier({ type: kind, value: e.value, date: e.date, reviewedElement: e.reviewedElement, author: e.author, engineInternalId, sequence });
      return { ...row, object: { blockIndex: loc.blockIndex, engineInternalId }, identifier };
    }
    if (byReviewedElement.ok) {
      // reviewedElement resolved, but the value match either landed on a DIFFERENT block (the
      // twin-paragraph hazard this card's own LIVE finding reproduced) or could not resolve at
      // all -- ownership still wins the LOCATION, the identifier stays out of scope either way.
      // The string itself keeps its own historical "-fallback" name on the "value match also
      // failed" branch even though this path is PRIMARY, not a fallback -- renaming it would be
      // a silent breaking change for any caller comparing the exact string, which this fix does
      // not ask for. The disagreement branch gets its OWN, distinct name plus the value match's
      // own blockIndex, so a caller can tell "ownership only" apart from "ownership overruled a
      // genuine value match".
      const ownedBlock = blocks[byReviewedElement.blockIndex];
      // GH #480 U2 B: byReviewedElement's own `inTable`/`cell` (locateChangeBlockByReviewedElement,
      // GH #479 U10) was computed but never carried past this point before -- attached to `object`
      // now so a caller can SEE the cell position even when no identifier resolves (below).
      const tableCell = byReviewedElement.inTable === true && byReviewedElement.cell ? { row: byReviewedElement.cell.row, col: byReviewedElement.cell.col } : null;
      // GH #480 U3: the SAME treatment for a change `locateChangeBlockByReviewedElement` placed
      // inside a LIST item (its own header comment: the item's own engineInternalId, no new
      // driver capture) -- `tableCell`/`listItem` are mutually exclusive (one block is never both
      // kinds), so the two never race for the same stableKey field below.
      const listItem = byReviewedElement.inList === true && Number.isInteger(byReviewedElement.item) ? byReviewedElement.item : null;
      const stableKey = tableCell
        ? storedTableCellChangeKey({ type: kind, author: e.author, date: e.date, blocks, blockIndex: byReviewedElement.blockIndex, cell: tableCell, document })
        : listItem !== null
          ? storedListItemChangeKey({ type: kind, author: e.author, date: e.date, blocks, blockIndex: byReviewedElement.blockIndex, item: listItem, document })
          : null;
      return {
        ...row,
        object: { blockIndex: byReviewedElement.blockIndex, engineInternalId: ownedBlock.engineInternalId, ...(tableCell ? { inTable: true, cell: tableCell } : {}), ...(listItem !== null ? { inList: true, listItem } : {}) },
        identifier: null,
        unresolvedReason: loc.ok ? 'value-match-contradicts-reviewed-element' : 'change-identifier-not-supported-for-reviewed-element-fallback',
        ...(loc.ok ? { valueMatchBlockIndex: loc.blockIndex } : {}),
        // GH #480 U2 B / U3: additive, never replacing `identifier` (whose OWN meaning/validity-window
        // docx-driver.cjs's read_tracked_changes STATUS evidence already documents) -- a caller
        // that only reads `identifier` sees no change; one that reads `stableKey` gets the
        // table-cell- or list-item-scoped alternative, named null when it could not be derived
        // (never a guess).
        ...((tableCell || listItem !== null) ? { stableKey, stableKeyScope: stableKey ? `stored-w-id:author:date-to-second:${tableCell ? 'cell' : 'item'}-anchor-text` : null } : {}),
      };
    }
    // neither check resolved -- byReviewedElement's own reason is surfaced ALONGSIDE loc's,
    // unconditionally (not gated on a specific loc.reason the way the pre-reorder fallback was),
    // since reviewedElement was always tried first and a reader needs to know why BOTH paths
    // refused, not just the value-match one.
    return { ...row, object: null, identifier: null, unresolvedReason: loc.reason, fallbackReason: byReviewedElement.reason, topLevelIdsLength: Array.isArray(document && document.topLevelIds) ? document.topLevelIds.length : null, blocksLength: blocks.length };
  });
  // a NAMED, never-silent safety net: the identifier's own inputs are grounded in measured-stable
  // data (see the function header), so a collision between two RESOLVED rows should not occur --
  // if one ever does (an unmeasured engine edge case), both rows are refused rather than letting
  // either masquerade as unique.
  const idCount = new Map();
  for (const c of changes) if (c.identifier) idCount.set(c.identifier, (idCount.get(c.identifier) || 0) + 1);
  const deduped = changes.map(c => (c.identifier && idCount.get(c.identifier) > 1 ? { ...c, object: c.object, identifier: null, unresolvedReason: 'identifier-collision' } : c));
  // GH #479 U10.11: a change the body locator could not place is looked up in the header / footer parts by its reviewedElement id -- exactly ONE captured paragraph must carry it.
  // The row's `object` stays null (every consumer of `object.blockIndex` is unchanged); the position rides in a separate `partLocation`.
  // GH #479 U10.10: and in the footnotes / endnotes (`noteContentIds`, the id of every paragraph of every note by kind and list index) -- `noteLocation`. A change whose id is carried by
  // a part paragraph AND a note paragraph (or by more than one of either) is not placed: exactly ONE captured paragraph in exactly one place may carry it.
  const partIds = document && document.partContentIds;
  const noteIds = document && document.noteContentIds;
  const idHits = (list, id) => (Array.isArray(list) ? list.filter(t => typeof t.id === 'string' && t.id.indexOf('UNOBSERVABLE:') !== 0 && t.id === id) : []);
  const placed = !Array.isArray(partIds) && !Array.isArray(noteIds) ? deduped : deduped.map(c => {
    if (c.object || c.reviewedElement === null || c.reviewedElement === undefined || c.reviewedElement === '') return c;
    const id = String(c.reviewedElement);
    const ph = idHits(partIds, id); const nh = idHits(noteIds, id);
    if (ph.length === 1 && nh.length === 0) return { ...c, partLocation: Object.freeze({ part: ph[0].part, section: ph[0].section, variant: ph[0].variant }) };
    if (nh.length === 1 && ph.length === 0) return { ...c, noteLocation: Object.freeze({ kind: nh[0].kind, index: nh[0].index }) };
    return c;
  });
  return { changes: placed, pendingRevisionCount: tc.pendingRevisionCount, allChangesCount: allChanges.length };
}

/** GH #428 B3: docx-driver.cjs's own `docInfo.protection` ({ present, edit, enforcement, rawEdit }
 * or an 'UNOBSERVABLE:<reason>' string), normalized the SAME way `trackChangesOf` above is -- a
 * malformed shape becomes the string itself (never silently reshaped into a passing present:false),
 * so the write-side gate (paragraph-lookup.cjs's `protectionRefusal`) can tell "confirmed
 * unprotected" apart from "could not confirm". */
function protectionOf(v) {
  // genuinely not attempted (an older driver response, or a test double that predates this
  // field) -- stays undefined, NEVER manufactured into an 'UNOBSERVABLE:...' claim, the SAME
  // "not asked" vs "asked, could not confirm" distinction trackChangesOf makes.
  if (v === undefined) return undefined;
  if (unobs(v)) return v;
  const EDIT_VALUES = ['comments', 'forms', 'readOnly', 'trackedChanges', 'unknown', null];
  if (!v || typeof v !== 'object' || typeof v.present !== 'boolean' || EDIT_VALUES.indexOf(v.edit) < 0
    || !(v.enforcement === null || typeof v.enforcement === 'boolean') || !(v.rawEdit === null || typeof v.rawEdit === 'number')) {
    return 'UNOBSERVABLE:protection: malformed shape';
  }
  return Object.freeze({ present: v.present, edit: v.edit, enforcement: v.enforcement, rawEdit: v.rawEdit });
}
/** GH #422 S1: the driver's docInfo.toc (either { present: true, index, gallery, entryTexts } from
 * a content control's own ToJSON()+GetContent() walk, or null -- genuinely unconfirmed, never a
 * guess). Unlike trackChangesOf above, a malformed non-null shape here is NOT reshaped into an
 * 'UNOBSERVABLE:...' string: the driver itself only ever returns null or the one valid shape (no
 * live try/catch failure path produces a named string for this field), so a malformed shape would
 * mean a test double or a future driver change broke the contract -- surfaced as null
 * (unconfirmed), same as "not found". `entryTexts` (GH #422 v6, the card's own U4 LIVE review): the
 * TOC's own rendered paragraph texts, `null` (never []) when the driver's own `GetContent()` walk
 * could not read them -- unconfirmed, never "confirmed empty". */
function tocOf(v) {
  if (v === undefined) return undefined;
  if (!v || typeof v !== 'object' || v.present !== true || !Number.isInteger(v.index)) return null;
  return Object.freeze({
    present: true, index: v.index, gallery: typeof v.gallery === 'string' ? v.gallery : null,
    entryTexts: Array.isArray(v.entryTexts) ? Object.freeze(v.entryTexts.map(String)) : null,
  });
}
function commentsOf(list) {
  if (!Array.isArray(list)) return null;
  const str = v => (typeof v === 'string' ? v : (v === undefined || v === null ? null : String(v)));
  const reply = r => (r && typeof r === 'object'
    ? Object.freeze({ text: str(r.text), author: str(r.author), userId: str(r.userId) })
    : Object.freeze({ text: COMMENT_MALFORMED, author: COMMENT_MALFORMED, userId: COMMENT_MALFORMED }));
  return Object.freeze(list.map(c => (c && typeof c === 'object'
    ? Object.freeze({
      id: str(c.id), text: str(c.text), author: str(c.author), userId: str(c.userId),
      timeUtc: unobs(c.timeUtc) ? c.timeUtc : (Number.isFinite(c.timeUtc) ? c.timeUtc : null),
      quote: str(c.quote), solved: unobs(c.solved) ? c.solved : (typeof c.solved === 'boolean' ? c.solved : null),
      replies: Array.isArray(c.replies) ? Object.freeze(c.replies.map(reply)) : (unobs(c.replies) ? c.replies : null),
    })
    : Object.freeze({ id: COMMENT_MALFORMED, text: COMMENT_MALFORMED, author: COMMENT_MALFORMED, userId: COMMENT_MALFORMED, timeUtc: COMMENT_MALFORMED, quote: COMMENT_MALFORMED, solved: COMMENT_MALFORMED, replies: COMMENT_MALFORMED }))));
}

// One driver table cell as the canonical inventory carries it. `nestedTables` (the nested tables bound to the HOLDING cell, read_tables returns them) is present only when the
// driver read one: an array of { rows } (recursively the same cell shape) or the driver's named 'UNOBSERVABLE:<reason>' string -- never defaulted, never dropped.
/**
 * GH #451 U2: the driver's per-cell formatting read (cellFormat) -> a frozen, shape-checked object { borders:{top,bottom,left,right}, shading, margins:{top,right,bottom,left} }.
 * Per field: null = a successfully read ABSENT value, an object = the measured value, a 'UNOBSERVABLE:...' string = a sub-read that failed. A whole-cell 'UNOBSERVABLE:...' string
 * is kept as-is; an absent field (the driver did not read it) is null. Anything else (a wrong type) is a NAMED UNOBSERVABLE, never trusted or defaulted.
 */
const isUnobs = v => typeof v === 'string' && v.indexOf('UNOBSERVABLE:') === 0;
function cellFormatOf(raw) {
  if (raw === undefined || raw === null) return null;
  if (isUnobs(raw)) return raw;
  if (typeof raw !== 'object' || Array.isArray(raw) || typeof raw.borders !== 'object' || raw.borders === null || typeof raw.margins !== 'object' || raw.margins === null) return 'UNOBSERVABLE:cell-format-malformed';
  const field = v => (v === null || isUnobs(v) ? v : (typeof v === 'object' && !Array.isArray(v) ? Object.freeze({ ...v, ...(v.color && typeof v.color === 'object' ? { color: Object.freeze({ ...v.color }) } : {}), ...(v.fill && typeof v.fill === 'object' ? { fill: Object.freeze({ ...v.fill }) } : {}) }) : 'UNOBSERVABLE:cell-format-malformed'));
  const edges = (obj, names) => Object.freeze(Object.fromEntries(names.map(n => [n, field(obj[n] === undefined ? null : obj[n])])));
  const shading = raw.shading === undefined ? null : field(raw.shading);
  if (shading !== null && typeof shading === 'string' && shading === 'UNOBSERVABLE:cell-format-malformed') return 'UNOBSERVABLE:cell-format-malformed';
  return Object.freeze({ borders: edges(raw.borders, ['top', 'bottom', 'left', 'right']), shading, margins: edges(raw.margins, ['top', 'right', 'bottom', 'left']) });
}

/**
 * GH #450 U2: the driver's per-table dimensions read -> a frozen, shape-checked { rows: [{ height, cells: [{ width }] }], layout, grid }. Per sub-read: a measured value, null (a
 * successfully read ABSENT value: no trHeight, no tcW, no tblLayout, no tblGrid) or a NAMED 'UNOBSERVABLE:...' string kept as-is. A whole-table 'UNOBSERVABLE:...' string is kept as-is;
 * an absent field (the driver did not read it) is null. Anything of a wrong shape is a NAMED UNOBSERVABLE, never trusted or defaulted. GH #450 U2 (b): `grid` is the per-column twips the
 * driver converted from the public table.ToJSON().tblGrid (millimetres on the wire) -- an array of finite numbers, one per logical column; anything else is a NAMED UNOBSERVABLE too.
 */
const DIM_MALFORMED = 'UNOBSERVABLE:dimensions-malformed';
const finiteNum = v => typeof v === 'number' && Number.isFinite(v);
function dimensionsOf(raw) {
  if (raw === undefined || raw === null) return null;
  if (isUnobs(raw)) return raw;
  if (typeof raw !== 'object' || Array.isArray(raw) || !Array.isArray(raw.rows)) return DIM_MALFORMED;
  const height = h => (h === null || h === undefined ? null : (isUnobs(h) ? h : (typeof h === 'object' && ['exact', 'atLeast', 'auto'].includes(h.rule) && finiteNum(h.twips) ? Object.freeze({ rule: h.rule, twips: h.twips }) : 'UNOBSERVABLE:row-height-malformed')));
  const width = w => (w === null || w === undefined ? null : (isUnobs(w) ? w : (typeof w === 'object' && typeof w.type === 'string' && finiteNum(w.w) ? Object.freeze({ type: w.type, w: w.w }) : 'UNOBSERVABLE:cell-width-malformed')));
  const rows = raw.rows.map(r => Object.freeze({ height: height(r && r.height), cells: Object.freeze(((r && Array.isArray(r.cells)) ? r.cells : []).map(c => Object.freeze({ width: width(c && c.width) }))) }));
  const layout = raw.layout === null || raw.layout === undefined ? null : (isUnobs(raw.layout) ? raw.layout : (raw.layout === 'fixed' || raw.layout === 'autofit' ? raw.layout : 'UNOBSERVABLE:layout-malformed'));
  const grid = raw.grid === null || raw.grid === undefined ? null : (isUnobs(raw.grid) ? raw.grid : (Array.isArray(raw.grid) && raw.grid.every(finiteNum) ? Object.freeze(raw.grid.slice()) : 'UNOBSERVABLE:grid-malformed'));
  return Object.freeze({ rows: Object.freeze(rows), layout, grid });
}

function cellOfDriver(c) {
  const nestedOf = n => (Array.isArray(n) ? Object.freeze(n.map(nt => Object.freeze({ rows: Object.freeze(((nt && nt.rows) || []).map(row => Object.freeze(row.map(cellOfDriver)))) }))) : (typeof n === 'string' ? n : undefined));
  const nested = nestedOf(c.nestedTables);
  return Object.freeze({
    text: norm(c.text), paragraphs: c.paragraphs, simple: c.simple === true, format: Object.freeze({ ...(c.format || {}) }),
    // Wave 4d: per paragraph (text + format); null = unread
    paraFormats: Array.isArray(c.paraFormats) ? Object.freeze(c.paraFormats.map(p => Object.freeze({ text: norm(p.text), format: Object.freeze({ ...(p.format || {}) }),
      // GH #417 U4: the per-RUN character format of the paragraph (driver paragraphRuns, inflated) -- the run text is kept RAW (character positions), a named UNOBSERVABLE string passes through
      ...(p.runs === undefined ? {} : { runs: Array.isArray(p.runs) ? Object.freeze(p.runs.map(r => Object.freeze({ text: String(r && r.text !== undefined ? r.text : ''), format: Object.freeze({ ...((r && r.format) || {}) }) }))) : p.runs }) }))) : null,
    // GH #289: the non-plain content types of the cell's paragraphs (a field, an image ...); null = unread
    inline: Array.isArray(c.inline) ? Object.freeze(c.inline.map(String)) : null,
    // GH #451 U2: the per-cell formatting (borders / shading / margins), see cellFormatOf; null = unread
    cellFormat: cellFormatOf(c.cellFormat),
    ...(nested !== undefined ? { nestedTables: nested } : {}),
  });
}

/** a plain JSON value, frozen all the way down */
function deepFreeze(v) {
  if (v && typeof v === 'object') { for (const k of Object.keys(v)) deepFreeze(v[k]); Object.freeze(v); }
  return v;
}

function normalizeInventory(payload) {
  if (!payload || typeof payload.html !== 'string' || payload.html.trim() === '') return null;
  // Wave 3: the document-level read (bookmarks, notes, cursor context); null = unread.
  const d = payload.document && typeof payload.document === 'object' ? payload.document : null;
  // Positional attach: computed HERE, before attachProperties, so attachProperties can use the
  // ALREADY-READ, ALREADY-PROCESSED tracked-changes list (allChanges[].value/.reviewedElement)
  // for its own positional-attach secondary check, rather than re-deriving it from the raw
  // payload a second time. Nothing in the `document` object below (or trackChangesOf itself)
  // reads `blocks` -- moving this computation earlier changes no other field's value.
  const trackChangesForAttach = d ? trackChangesOf(d.trackChanges) : undefined;
  // GH #491 U2: the driver's paragraphs inside BLOCK content controls (complete or absent), shape-validated here; an invalid entry drops the WHOLE list (null = unread), never a partial one
  const sdtParagraphs = d && Array.isArray(d.sdtParagraphs) && d.sdtParagraphs.every(t => t && Number.isInteger(t.hostIndex) && Number.isInteger(t.index) && typeof t.text === 'string' && Array.isArray(t.inline) && t.inline.every(x => typeof x === 'string'))
    ? Object.freeze(d.sdtParagraphs.map(t => Object.freeze({ hostIndex: t.hostIndex, index: t.index, tag: typeof t.tag === 'string' ? t.tag : null, alias: typeof t.alias === 'string' ? t.alias : null, lock: typeof t.lock === 'string' ? t.lock : null, text: t.text, inline: Object.freeze(t.inline.slice()), props: t.props && typeof t.props === 'object' && !Array.isArray(t.props) ? Object.freeze({ ...t.props }) : null, inlineUnreadable: typeof t.inlineUnreadable === 'string' ? t.inlineUnreadable : null })))
    : null;
  const { blocks, attachMode, attachModeReason } = attachProperties(decorate(parseBlocks(stripFootnoteProjection(payload.html))), payload.paragraphs, trackChangesForAttach, sdtParagraphs);
  const document = d ? Object.freeze({
    bookmarks: Array.isArray(d.bookmarks) ? Object.freeze(d.bookmarks.map(b => Object.freeze({ name: String(b.name), text: typeof b.text === 'string' ? b.text : null }))) : null,
    footnotes: Array.isArray(d.footnotes) ? Object.freeze(d.footnotes.map(String)) : null,
    endnotes: Array.isArray(d.endnotes) ? Object.freeze(d.endnotes.map(String)) : null,
    // GH #377 (notes.cjs fix5): the driver's own per-live-paragraph noteRefs (docx-driver.cjs), in the
    // SAME document order as the raw per-paragraph read -- attached POSITIONALLY during that one read,
    // never RE-matched by text the way attachTo() (above) attaches noteRefs onto a block. Used by
    // notes.cjs as a fallback count source when attachTo()'s text-match is ambiguous: two or more live
    // top-level paragraphs sharing the SAME text (most commonly two empty paragraphs after an
    // image/shape/chart/table anchor) null out EVERY matching block's noteRefs there. Here an
    // empty-text paragraph is simply ABSENT (the driver's per-paragraph read skips it entirely,
    // docx-driver.cjs) -- never a counted zero. An entry's own 'UNOBSERVABLE:<reason>' string (a
    // childFailure) is carried through unchanged. null when the raw list itself was not read.
    rawNoteRefs: Array.isArray(payload.paragraphs) ? Object.freeze(payload.paragraphs.map(p => (p && p.noteRefs && typeof p.noteRefs === 'object') ? Object.freeze({ ...p.noteRefs }) : (typeof (p && p.noteRefs) === 'string' ? p.noteRefs : null))) : null,
    // GH #226 3 (additive, the first-paragraph arrays above are unchanged): per note the FULL paragraph list through the driver's GetNext() chain + whether the chain is trusted (complete) + how it stopped; null = unread.
    footnoteChains: noteChainsOf(d.footnoteChains),
    endnoteChains: noteChainsOf(d.endnoteChains),
    // GH #269b (additive, opt-in on the driver side): the main document's comments; null = unread (NOT an empty list).
    comments: commentsOf(d.comments),
    // GH #376 (additive, opt-in on the driver side, the SAME flag as comments): the session identity edit_comment/delete_comment compare an existing comment's userId against; null = unread.
    sessionUser: sessionUserRowOf(d.sessionUser),
    // GH #429 (additive, opt-in on the driver side, set_core_properties/read_core_properties only): docProps/core.xml via doc.GetCore(); null = unread.
    core: coreOf(d.core),
    // GH #481 U2b (LIVE finding, a code-read following up on the section-normalization fix below): the driver's own
    // document-level noteNumberingDocument sample (docx-driver.cjs's propertyQuery) had NO entry
    // in this object literal at all -- the SAME whitelist-drop class the per-section
    // `noteNumbering` field above just had. Unlike the per-section field, the driver's own shape
    // here is EITHER one well-formed { footnote, endnote } object (both kinds read) OR a SINGLE
    // 'UNAVAILABLE:<reason>' string covering BOTH kinds (docx-driver.cjs's own whole-field
    // fallback) -- never a per-kind split at this level, so the string case applies the SAME
    // reason to both kinds here too, rather than silently reading 'unread' off a string index.
    noteNumberingDocument: (() => {
      const v = d.noteNumberingDocument;
      if (v && typeof v === 'object' && v.footnote && typeof v.footnote === 'object' && v.endnote && typeof v.endnote === 'object') {
        return Object.freeze({ footnote: Object.freeze({ ...v.footnote }), endnote: Object.freeze({ ...v.endnote }) });
      }
      const reason = typeof v === 'string' ? v : 'UNAVAILABLE:unread';
      return Object.freeze({ footnote: reason, endnote: reason });
    })(),
    inMainBody: typeof d.inMainBody === 'boolean' ? d.inMainBody : null,
    // GH #479 U2 v6/v7 (a LIVE-measured finding -- the fallback this field feeds, read the
    // FULL thread back before building on it): docx-driver.cjs's own positional id+classType
    // capture, every top-level element by index -- used ONLY by inventory.cjs's own
    // locateChangeBlockByReviewedElement, as a fallback when the primary, text-matched
    // engineInternalId attach (attachTo(), above) finds nothing. `null` when unread (absent on
    // a sliced 'paragraphs'-part read, or any driver payload older than this field) OR when any
    // entry fails the SAME defensive shape check every other driver-sourced array in this
    // object already gets -- a malformed list is treated as UNREAD AS A WHOLE here (never a
    // partially-filtered one, which could silently shift the index-correspondence
    // locateChangeBlockByReviewedElement's own length-equality guard relies on).
    topLevelIds: Array.isArray(d.topLevelIds) && d.topLevelIds.every(t => t && Number.isInteger(t.index) && typeof t.id === 'string' && (t.classType === null || typeof t.classType === 'string'))
      ? Object.freeze(d.topLevelIds.map(t => Object.freeze({ index: t.index, id: t.id, classType: t.classType })))
      : null,
    // GH #479 U10: the ids of the paragraphs inside every top-level table's cells (docx-driver.cjs), by table ordinal / row / column; null when unread.
    tableCellIds: Array.isArray(d.tableCellIds) && d.tableCellIds.every(t => t && Number.isInteger(t.tableIndex) && Number.isInteger(t.row) && Number.isInteger(t.col) && typeof t.id === 'string')
      ? Object.freeze(d.tableCellIds.map(t => Object.freeze({ tableIndex: t.tableIndex, row: t.row, col: t.col, id: t.id })))
      : null,
    // GH #479 U10 v12: the ids of the paragraphs inside every top-level paragraph's shape text (docx-driver.cjs), by the host paragraph's top-level index; null when unread.
    drawingContentIds: Array.isArray(d.drawingContentIds) && d.drawingContentIds.every(t => t && Number.isInteger(t.hostIndex) && typeof t.id === 'string')
      ? Object.freeze(d.drawingContentIds.map(t => Object.freeze({ hostIndex: t.hostIndex, id: t.id })))
      : null,
    // GH #479 U10.11: the ids of the paragraphs of every header / footer part (by section / kind / variant) and of every BLOCK content control (by the control's top-level index); null when unread.
    partContentIds: Array.isArray(d.partContentIds) && d.partContentIds.every(t => t && (t.part === 'header' || t.part === 'footer') && Number.isInteger(t.section) && typeof t.variant === 'string' && typeof t.id === 'string')
      ? Object.freeze(d.partContentIds.map(t => Object.freeze({ part: t.part, section: t.section, variant: t.variant, id: t.id, cls: typeof t.cls === 'string' ? t.cls : null })))
      : null,
    // GH #479 U10.10: the ids of the paragraphs of every footnote / endnote (docx-driver.cjs), by kind and index in the note list; null when unread.
    noteContentIds: Array.isArray(d.noteContentIds) && d.noteContentIds.every(t => t && (t.kind === 'footnote' || t.kind === 'endnote') && Number.isInteger(t.index) && typeof t.id === 'string')
      ? Object.freeze(d.noteContentIds.map(t => Object.freeze({ kind: t.kind, index: t.index, id: t.id })))
      : null,
    sdtParagraphs,
    sdtContentIds: Array.isArray(d.sdtContentIds) && d.sdtContentIds.every(t => t && Number.isInteger(t.hostIndex) && typeof t.id === 'string')
      ? Object.freeze(d.sdtContentIds.map(t => Object.freeze({ hostIndex: t.hostIndex, id: t.id })))
      : null,
    // GH #418: document-wide tracked-changes state (trackChangesOf above).
    trackChanges: trackChangesForAttach,
    // GH #428 B3: document-wide write-protection state (protectionOf above).
    protection: protectionOf(d.protection),
    // GH #422 S1: whether the document carries an identifiable TOC content control (tocOf above);
    // null = unconfirmed (never inferred from PAGEREF text).
    toc: tocOf(d.toc),
    // Wave 4a: the driver's public table read (the cell-identity authority); null = unread.
    // the driver's NAMED reason when the table element walk failed (tables is then null); absent otherwise
    ...(typeof d.tablesUnobservable === 'string' ? { tablesUnobservable: d.tablesUnobservable } : {}),
    tables: Array.isArray(d.tables) ? Object.freeze(d.tables.map(t => Object.freeze({
      rows: Object.freeze((t.rows || []).map(row => Object.freeze(row.map(cellOfDriver)))),
      // M5 gate 8: the calculated grid column widths (EO_INTERNAL_DEPENDENCY READ); null = unread
      gridCalc: Array.isArray(t.gridCalc) && t.gridCalc.length > 0 && t.gridCalc.every(v => typeof v === 'number' && Number.isFinite(v)) ? Object.freeze(t.gridCalc.slice()) : null,
      // W04-4: the table-level tblPr fields (table-format family); 'UNOBSERVABLE:...'
      // string per sub-field if the driver's own read failed, never a default.
      format: tableFormatOf(t.format),
      // GH #450 U2: the per-table dimensions (row heights, cell widths + spans, grid, layout), see dimensionsOf; null = unread
      dimensions: dimensionsOf(t.dimensions),
    }))) : null,
    // M5 gate 6: the document's default text properties ({ fontFamily, fontSize }); null = unread
    defaultText: d.defaultText && typeof d.defaultText.fontFamily === 'string' && Number.isFinite(d.defaultText.fontSize)
      ? Object.freeze({ fontFamily: d.defaultText.fontFamily, fontSize: d.defaultText.fontSize }) : null,
    // W04-4: the table-style NAME-to-id list (table-format family's `style` field, read
    // BEFORE any dispatch) -- every GetType()==='table' style, its name and its own ToJSON().
    // styleId (a bare number, measured). 'UNOBSERVABLE:unread' when the driver's own list build
    // failed entirely (never a guessed/empty list standing in for a real failure).
    tableStyles: Array.isArray(d.tableStyles) ? Object.freeze(d.tableStyles.map(s => Object.freeze({ name: String(s.name), styleId: s.styleId }))) : (typeof d.tableStyles === 'string' ? d.tableStyles : 'UNOBSERVABLE:unread'),
    // GH #268b: the images the driver's page-side projection returned (docx-images-read.cjs): per image a row of primitives; 'UNOBSERVABLE:<reason>' per field / for the whole list when a read failed.
    // NOT the preservation multiset `images` above (the HTML projection's src / alt / title): that one stays as it is.
    images: Array.isArray(d.images) ? Object.freeze(d.images.map(imageRowOf)) : (typeof d.images === 'string' ? d.images : 'UNOBSERVABLE:unread'),
    // GH #375: group-shape (or locked-canvas) child images -- a SIBLING list, never merged into
    // `images` above (no `index`: see groupShapeImageRowOf's own comment for why that matters).
    groupShapeImages: Array.isArray(d.groupShapeImages) ? Object.freeze(d.groupShapeImages.map(groupShapeImageRowOf)) : (typeof d.groupShapeImages === 'string' ? d.groupShapeImages : 'UNOBSERVABLE:unread'),
    // GH #309: the DrawingML shapes the driver's page-side walk returned (docx-shapes-read.cjs): per shape a row of primitives. A DOCUMENT-level list like `images` (a shape paragraph has no text, so the
    // per-paragraph read skips it); canonicalBlock never reads it, so no other intent's preservation moves. 'UNOBSERVABLE:<reason>' for the whole list when the read failed.
    shapes: Array.isArray(d.shapes) ? Object.freeze(d.shapes.map(shapeRowOf)) : (typeof d.shapes === 'string' ? d.shapes : 'UNOBSERVABLE:unread'),
    // GH #323: the native charts the driver's page-side walk returned (docx-charts-read.cjs), the SAME document-level row-list shape as `shapes` above.
    charts: Array.isArray(d.charts) ? Object.freeze(d.charts.map(chartRowOf)) : (typeof d.charts === 'string' ? d.charts : 'UNOBSERVABLE:unread'),
    // GH #420: content controls (w:sdt) the driver's page-side walk returned (docx-content-controls-read.cjs), per control a row of primitives.
    contentControls: Array.isArray(d.contentControls) ? Object.freeze(d.contentControls.map(contentControlRowOf)) : (typeof d.contentControls === 'string' ? d.contentControls : 'UNOBSERVABLE:unread'),
    // Wave 5: per section, per kind (header/footer), per variant: null = no part of its own;
    // the part's paragraphs (normalized text + format). sections null = unread.
    sections: Array.isArray(d.sections) ? Object.freeze(d.sections.map((s, index) => {
      const part = p => (p && Array.isArray(p.paras) ? Object.freeze({ paragraphs: p.paragraphs, simple: p.simple === true,
        paras: Object.freeze(p.paras.map(x => Object.freeze({ text: normKeepTabs(x.text), format: Object.freeze({ ...(x.format || {}) }),
          // M5 gate 6: the effective run properties; null = unread
          runs: Array.isArray(x.runs) ? Object.freeze(x.runs.map(r => Object.freeze({ ...r, text: String(r.text || '') }))) : null,
          // GH #289: the non-plain content types of the paragraph's public ToJSON (a field, an image ...); null = unread
          inline: Array.isArray(x.inline) ? Object.freeze(x.inline.map(String)) : null }))),
        // GH #289 H-05: the part's tables (element index + cell texts) and whether it is paragraphs of runs + tables only
        tables: Object.freeze((Array.isArray(p.tables) ? p.tables : []).map(t => Object.freeze({ at: t.at, rows: Object.freeze((t.rows || []).map(r => Object.freeze(r.map(x => norm(x))))) }))),
        withTables: p.withTables === true }) : null);
      const kind = k => Object.freeze(Object.fromEntries(['default', 'even', 'title'].map(v => [v, part(s && s[k] ? s[k][v] : null)])));
      // W11: page-setup fields. A number is passed through verbatim; the driver's own
      // 'UNOBSERVABLE:<reason>' string (a missing/throwing public getter, per-field, never a
      // default) is passed through AS-IS too, so a FAIL_CLOSED reason downstream can name it --
      // never silently coerced to null the way titlePage/evenAndOdd collapse an unread flag.
      const measured = v => (typeof v === 'number' && Number.isFinite(v) ? v : (typeof v === 'string' ? v : 'UNOBSERVABLE:unread'));
      // W11-4: GetColumnsSpaces() is an ARRAY read -- pass the array through verbatim when
      // it is one (frozen, defensive copy), else the driver's own 'UNOBSERVABLE:<reason>' string.
      const measuredArr = v => (Array.isArray(v) ? Object.freeze(v.slice()) : (typeof v === 'string' ? v : 'UNOBSERVABLE:unread'));
      const pageSetup = s && typeof s === 'object' ? {
        pageWidth: measured(s.pageWidth), pageHeight: measured(s.pageHeight),
        margins: Object.freeze({ top: measured(s.margins && s.margins.top), right: measured(s.margins && s.margins.right), bottom: measured(s.margins && s.margins.bottom), left: measured(s.margins && s.margins.left) }),
        columnsCount: measured(s.columnsCount), columnsSpaces: measuredArr(s.columnsSpaces), columnsWidths: measuredArr(s.columnsWidths), startPageNumber: measured(s.startPageNumber),
        // GH #313: the section's own break type (nextPage/continuous/...) -- same `measured()`
        // passthrough (a real string verbatim, the driver's own 'UNOBSERVABLE:<reason>' AS-IS,
        // never a guessed default). closingBlockIndex was tried and REMOVED here (R1 LIVE review):
        // see docx-driver.cjs's own comment at the same spot.
        type: measured(s.type),
        // GH #464 U1c-b: the header / footer distance (twips), the same `measured()` passthrough (a number verbatim, the driver's own 'UNOBSERVABLE:<reason>' AS-IS)
        headerDistance: measured(s.headerDistance), footerDistance: measured(s.footerDistance),
      } : { headerDistance: 'UNOBSERVABLE:unread', footerDistance: 'UNOBSERVABLE:unread', pageWidth: 'UNOBSERVABLE:unread', pageHeight: 'UNOBSERVABLE:unread', margins: Object.freeze({ top: 'UNOBSERVABLE:unread', right: 'UNOBSERVABLE:unread', bottom: 'UNOBSERVABLE:unread', left: 'UNOBSERVABLE:unread' }), columnsCount: 'UNOBSERVABLE:unread', columnsSpaces: 'UNOBSERVABLE:unread', startPageNumber: 'UNOBSERVABLE:unread', type: 'UNOBSERVABLE:unread' };
      // GH #481 U2c (LIVE finding, a code-read): this object literal names an
      // EXPLICIT key list -- the driver's own `s.noteNumbering` (docx-driver.cjs's propertyQuery,
      // GH #481 U2b) was never added to it, so every normalized section silently lost the field
      // regardless of what the driver itself observed (the SAME GH #470 v10 whitelist-drop class
      // this file's own header comment on internalGateOf already names for other keys). Per-kind
      // value: the driver's own object ({numFmt,numStart,numRestart,pos}, passed through frozen)
      // or its own 'UNAVAILABLE:<reason>' string, AS-IS -- never silently coerced, the SAME
      // `measured()` passthrough rule pageSetup already uses above.
      const noteNumKind = v => (v && typeof v === 'object' ? Object.freeze({ ...v }) : (typeof v === 'string' ? v : 'UNAVAILABLE:unread'));
      const noteNumbering = Object.freeze({ footnote: noteNumKind(s && s.noteNumbering && s.noteNumbering.footnote), endnote: noteNumKind(s && s.noteNumbering && s.noteNumbering.endnote) });
      return Object.freeze({ index, header: kind('header'), footer: kind('footer'), titlePage: variantFlag(s && s.titlePage), evenAndOdd: variantFlag(s && s.evenAndOdd), noteNumbering, ...pageSetup });
    })) : null,
    // W-10 (style DEFINITIONS): keyed by NAME (never styleId -- the driver's own
    // comment explains why: ToJSON carries no styleId). A missing/throwing getter arrives as the
    // driver's 'UNOBSERVABLE:<reason>' string and is passed through AS-IS (the pageSetup `measured`
    // pattern above, same rule: never silently coerced to a guessed value).
    // GH #293 L7: per requested list-item text, the word /5 Bridge's whole affected set (docx.numbering.listMembers.read/v1), passed
    // through as read -- { unread: <reason> } off /5 or on a failed read; absent = not requested.
    ...(d.numberingMembers && typeof d.numberingMembers === 'object' ? { numberingMembers: deepFreeze(JSON.parse(JSON.stringify(d.numberingMembers))) } : {}),
    styles: d.styles && typeof d.styles === 'object' ? Object.freeze(Object.fromEntries(Object.entries(d.styles).map(([name, st]) => [name, st && typeof st === 'object' ? Object.freeze({
      name: st.name, identity: st.identity ? Object.freeze({ ...st.identity }) : null,
      text: Object.freeze({ ...(st.text || {}) }), paragraph: Object.freeze({ ...(st.paragraph || {}) }),
    }) : null]))) : null,
  }) : null;
  // GH #418 v2 (the card's own review, point 1): `document` above collapses TWO different raw shapes to
  // the SAME `null` -- `payload.document` never provided at all (a caller/test that simply did
  // not request any document-level field), and `payload.document` explicitly `null`/falsy (the
  // driver's own `richOutcome()` fallback on a genuinely FAILED property read, docx-driver.cjs).
  // The write-side gate (`trackChangesRefusal`, paragraph-lookup.cjs) needs to tell these apart --
  // "never asked" must pass (hundreds of existing fixtures never set `document` at all), "asked,
  // confirmed failed" must refuse. Restoring that distinction here, once, is cheaper and safer
  // than teaching every caller of `inv.document` to re-derive it from the raw payload.
  const documentFinal = payload.document === undefined ? undefined : document;
  // GH #422 v9 (the card's own LIVE DIAG2 finding on v8): a per-block STRUCTURAL TOC marker. v8's
  // first attempt compared a block's own (normalized) text against the entry's RAW text
  // VERBATIM -- but a real entry's own text carries a trailing page-number + CRLF
  // ("<heading><tab><page number>\r\n", confirmed on a real DS), and whether the HTML-rendered
  // TOC-entry PARAGRAPH block's own text carries that same trailing suffix in the SAME form is
  // NOT guaranteed (one side is the live GetContent() walk, the other the HTML projection) -- a
  // verbatim-equality comparison across those two sources is exactly the brittleness class this
  // card already named for the substring match it replaced. Both sides are now reduced through
  // `tocEntryHeadingText` (below) before comparing, so a page-number or trailing-CRLF mismatch
  // between the two text sources no longer matters -- `block.toc` is `true` when a NON-HEADING
  // block's own reduced text equals a reduced entry's, `false` when `entryTexts` was read and
  // this block provably is not one of them (a heading block is ALWAYS `false`, structurally,
  // never by content: its own text legitimately equals an entry's reduced form too, and v7's
  // bug was exactly mistaking that for TOC membership), `null` when `entryTexts` itself is
  // unread/absent (membership is then genuinely unknown, never guessed negative).
  const tocEntryTexts = documentFinal && documentFinal.toc && Array.isArray(documentFinal.toc.entryTexts) ? documentFinal.toc.entryTexts : null;
  for (const block of blocks) {
    const ownHeadingText = tocEntryHeadingText(block.text);
    block.toc = tocEntryTexts
      ? block.kind !== 'heading' && ownHeadingText !== null && tocEntryTexts.some(e => tocEntryHeadingText(e) === ownHeadingText)
      : null;
  }
  // Positional attach (tightening 1 of the design decision): the document-wide attach mode, named,
  // so a read-tool caller (and a future write-side classify() check) can see WHY a node's own
  // props/format/runs/engineInternalId are null (text-match ambiguity/absence with no provable
  // position) rather than inferring it from the null fields alone.
  return Object.freeze({ source: 'LIVE', blocks, images: parseImages(payload.html), propertyRead: Array.isArray(payload.paragraphs), document: documentFinal, ...(typeof payload.richUnobservable === 'string' ? { richUnobservable: payload.richUnobservable } : {}), internalGate: internalGateOf(payload.runtime), attachMode, attachModeReason });
}

/**
 * W2.1: the document's semantic TEXT UNITS in order -- paragraphs, headings and list items -- so a
 * paragraph that a later list step turned into a list item is still the same unit. `kind` is the
 * current representation; `prev` / `next` are the neighbouring units' texts (representation-free
 * context); `block` is the containing block (its locator carries the heading path).
 */
/**
 * GH #271: the tables as a body comparison sees them -- the stored content (rows, format), NOT the calculated grid.
 * `gridCalc` is a layout read through the bridge; on a LARGE document it was measured null for 30/30 tables in one
 * read and set for 30/30 in the next, with no write between them. null stays null (unread).
 */
function tablesContent(tables) {
  return Array.isArray(tables) ? tables.map(t => ({ rows: t.rows, format: t.format })) : null;
}

function textUnits(primary) {
  const units = [];
  for (const b of (primary && primary.blocks) || []) {
    if (b.kind === 'paragraph' || b.kind === 'heading') units.push({ kind: b.kind, text: b.text, node: b, block: b });
    else if (b.kind === 'list') for (const item of b.items || []) units.push({ kind: 'list_item', text: item.text, node: item, block: b });
  }
  return units.map((u, i) => ({ ...u, prev: i > 0 ? norm(units[i - 1].text) : '', next: i + 1 < units.length ? norm(units[i + 1].text) : '' }));
}

/** The ONE text unit with this text; absent or more than one -> not ok (never the first of many). */
function resolveTextUnit(primary, text) {
  const hits = textUnits(primary).filter(u => norm(u.text) === norm(text));
  return hits.length === 1 ? { ok: true, unit: hits[0] } : { ok: false, count: hits.length, reason: hits.length ? 'text-unit-ambiguous' : 'text-unit-not-found' };
}

function countExact(primary, text) {
  const wanted = norm(text);
  return ((primary && primary.blocks) || []).filter(b => blockText(b) === wanted).length;
}

/**
 * GH #479 U3 (reusing U1's own mechanism past text.cjs's own resolution, never re-derived): does
 * the ALREADY-RESOLVED block at `blockIndex` carry one of `document`'s pending revisions -- the
 * SAME {carries, reason, ...} contract text.cjs's own `diagnosePendingRevisionGate` returns from
 * this point onward (its own target-RESOLUTION step -- how a family's selector becomes a
 * blockIndex, family-specific by design -- stays in that family's own file and is NEVER
 * duplicated here; this function starts only once a blockIndex already exists). `carries: null`
 * means "could not be decided" -- the caller treats that the SAME as `true` (stays refused),
 * mirroring text.cjs's own contract exactly.
 */
function pendingRevisionCarryAt(document, blocks, blockIndex) {
  const list = trackedChangesListOf(document, blocks);
  if (!list) return { carries: null, reason: 'revision-list-unavailable' };
  // The list's own row count must account for EVERY pending revision the document-level count
  // reports (two independent engine reads of the same state) -- a mismatch means this function
  // cannot prove the target is clean from `list.changes` alone, so it must not be trusted to
  // widen the write surface: fail closed, the same as an unresolved target or a missing list.
  if (list.allChangesCount !== list.pendingRevisionCount) {
    return { carries: null, reason: 'revision-count-mismatch', listChangesCount: list.allChangesCount, pendingRevisionCount: list.pendingRevisionCount };
  }
  // every change's own LOCATION must be resolved before this can prove the target is clean BY
  // OMISSION -- an unresolved change's location is unknown (locateChangeBlock could not place
  // it), so it might be this very target; fail closed rather than assume it lives elsewhere.
  const unresolvedIndexes = list.changes.reduce((acc, c, i) => { if (!c.object) acc.push(i); return acc; }, []);
  if (unresolvedIndexes.length > 0) {
    return { carries: null, reason: 'revision-location-unresolved', unresolvedCount: unresolvedIndexes.length, unresolvedIndexes };
  }
  const matchIndex = list.changes.findIndex(c => c.object.blockIndex === blockIndex);
  if (matchIndex >= 0) {
    return { carries: true, reason: 'target-carries-revision', matchIndex, blockIndex };
  }
  return { carries: false, reason: 'target-clean' };
}

/**
 * GH #479 U3 v3 (a LIVE finding -- a format_text/insert_* selector naming a span that sits inside
 * a pending revision never resolves through the normal selector path either): does
 * `selectorText` (ALREADY the family's own resolved selector string -- never re-derived here)
 * overlap with any pending change's own value, or with
 * the text of the block that change's own location resolves to. A HEURISTIC, resolution-
 * INDEPENDENT signal for WHY a target-unresolved failure is probably pending-revision-related --
 * it never resolves a target itself (`pendingRevisionCarryAt`'s own job, once a blockIndex IS
 * known), only explains an UNRESOLVED selector's likely cause, so a caller can report
 * target-in-pending-change instead of a bare target-unresolved. Extracted from text.cjs's own
 * `selectorOverlapsPendingChange` (behaviour-preserving: text.cjs's own wrapper passes
 * `op.selector.text`, unchanged), so formatting.cjs/paragraph.cjs reuse the EXACT same logic
 * instead of a second copy -- the SAME extraction `pendingRevisionCarryAt` already did for this
 * round's own target-resolved branch.
 */
function selectorTextOverlapsPendingChange(document, blocks, selectorText) {
  const t = norm(typeof selectorText === 'string' ? selectorText : '');
  if (!t) return false;
  const list = trackedChangesListOf(document, blocks);
  if (!list) return false;
  return list.changes.some(c => {
    if (typeof c.value === 'string' && c.value !== '') {
      const v = norm(c.value);
      if (v && (v === t || v.indexOf(t) >= 0 || t.indexOf(v) >= 0)) return true;
    }
    if (c.object && typeof c.object.blockIndex === 'number') {
      const block = blocks[c.object.blockIndex];
      if (block && typeof block.text === 'string') {
        const bt = norm(block.text);
        if (bt.indexOf(t) >= 0) return true;
        if (typeof c.value === 'string' && c.value !== '') {
          const cleaned = norm(bt.split(norm(c.value)).join(' '));
          if (cleaned && cleaned === t) return true;
        }
      }
    }
    return false;
  });
}

module.exports = { normalizeInventory, stripFootnoteProjection, parseBlocks, parseImages, norm, normKeepTabs, blockText, countExact, textUnits, tablesContent, resolveTextUnit, trackChangesOf, protectionOf,
  trackChangesContextOf, locateChangeBlock, locateChangeBlockByReviewedElement, derivedChangeIdentifier, trackedChangesListOf, tocEntryHeadingText, pendingRevisionCarryAt, selectorTextOverlapsPendingChange,
  positionalUnits, decideAttachMode, decorate, attachProperties,
  // GH #486 U2a/U2b (review finding): exported so a completeness test can compare this whitelist's
  // own key set directly against docx-driver.cjs's own internalGateOf() -- the SAME convention
  // that module already exports it under.
  internalGateOf };
