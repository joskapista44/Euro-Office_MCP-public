'use strict';

/**
 * R3c: the one gate set_shape_text (families/shape-text.cjs) and replace_shape_text (families/shape-text-replace.cjs)
 * both run before they resolve -- exactly one sheet of the selector's name, a complete drawings observation, exactly
 * one SHAPE of the operation's name with readable text -- or the named refusal reason. The two families carried
 * byte-identical copies ("the SAME gate set_shape_text uses").
 */

const drawings = require('../drawings.cjs');

/** the one shape of the name and its read text, or the named reason */
function gate(p, op) {
  if (!p || p.format !== 'xlsx') return { ok: false, reason: 'xlsx-observation-missing' };
  if (!p.complete) return { ok: false, reason: p.truncated ? 'xlsx-observation-truncated' : 'xlsx-observation-unreadable-getters', unsupported: p.unsupported };
  if (p.sheets.filter(x => x.name === op.selector.sheet).length !== 1) return { ok: false, reason: 'xlsx-sheet-not-found', available: p.sheets.map(x => x.name) };
  if (!p.drawingReads) return { ok: false, reason: 'xlsx-shape-text-unobservable', why: 'not-read' };
  const o = drawings.observe(p.drawingReads, p.sheets.map(x => x.name));
  if (!o.complete) return { ok: false, reason: 'xlsx-shape-text-drawings-unobservable', unobservable: o.gaps.slice(0, 20), count: o.gaps.length };
  const hits = (o.bySheet[op.selector.sheet] || []).filter(r => r.name === op.name);
  if (hits.length !== 1) return { ok: false, reason: 'xlsx-shape-text-no-such-shape', sheet: op.selector.sheet, name: op.name, count: hits.length };
  if (hits[0].kind !== 'shape') return { ok: false, reason: 'xlsx-shape-text-not-a-shape', kind: hits[0].kind };
  if (typeof hits[0].text !== 'string' || hits[0].text.startsWith('UNOBSERVABLE')) return { ok: false, reason: 'xlsx-shape-text-unobservable', why: hits[0].text };
  return { ok: true, shape: hits[0], observed: o };
}

module.exports = { gate };
