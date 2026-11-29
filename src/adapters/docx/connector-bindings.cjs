'use strict';

/**
 * GH #444 U3: pure census of the STORED connector bindings (wps:cNvCnPr > a:stCxn / a:endCxn) in a word/document.xml, and the engine-save-loss entry built from a before / after pair.
 * The engine does not see the attachment and drops it on EVERY save (GH #444 U1 O4 / O6), so a write on a document holding a bound connector loses it silently; the receipt names it instead.
 * Pure (no I/O): the package reads happen in the server layer. Scope: the body part (word/document.xml) -- the part read_shapes reads.
 */

const { storedTextBoxes } = require('./textbox-stored-xml.cjs');

const KIND_DROPPED = 'connector-bindings-dropped-by-engine-save';
const KIND_UNKNOWN = 'connector-bindings-unknown';

/** word/document.xml text (or null) -> { ok: true, count, shapes: [index ...] } | { ok: false, reason }. `shapes` = the stored-shape indexes (read_shapes order) that carry at least one binding. */
function connectorBindingsOf(documentXml) {
  if (typeof documentXml !== 'string') return { ok: false, reason: 'document-xml-unreadable' };
  const st = storedTextBoxes(documentXml);
  if (st.nested) return { ok: false, reason: 'nested-drawings-in-stored-document' };
  const shapes = [];
  st.boxes.forEach((b, i) => { if (b.cxn && (b.cxn.st || b.cxn.end)) shapes.push(i); });
  return { ok: true, count: shapes.length, shapes };
}

/**
 * pre / post = connectorBindingsOf() results (post = null when the saved package was not read). Returns null when there is nothing to name (a readable before-document with no bound connector),
 * a NAMED connector-bindings-unknown when the before-document is unreadable, else the loss entry. `observed` is the AFTER read, never derived: true = fewer bound connectors are stored now,
 * false = none were lost, null = the saved package could not be read (named in `reason`).
 */
function engineSaveLossOf(pre, post, postReason) {
  if (!pre || pre.ok !== true) return { kind: KIND_UNKNOWN, reason: (pre && pre.reason) || 'before-package-unreadable', observed: null };
  if (pre.count === 0) return null;
  const entry = { kind: KIND_DROPPED, count: pre.count, shapes: pre.shapes.slice() };
  if (!post || post.ok !== true) return { ...entry, observed: null, reason: (post && post.reason) || postReason || 'after-package-unreadable' };
  return { ...entry, observed: post.count < pre.count, remaining: post.count };
}

module.exports = { KIND_DROPPED, KIND_UNKNOWN, connectorBindingsOf, engineSaveLossOf };
