'use strict';

/**
 * GH #479 U10.2 (parent #467): the verifyPreservation of set_core_properties, set_page_setup and
 * define_style now ALSO folds in comments.cjs's pendingRevisionsExactlyUnchanged (through the one
 * shared wrapper in doc-level-revision-exemption.cjs) -- the protective check that pairs the gate
 * exemption in docx-gh479-u10.2-doc-level-gate-exemption.test.cjs: these writes are exempt from
 * the document-wide `document-has-pending-revisions` gate because they address document/section
 * state, and this re-proves on every real dispatch that the pending-revision set did not move.
 * Three branches, per family: readable+unchanged (PASS), readable+changed (FAIL, named),
 * unobservable (follows the family's own verdict, evidence attached -- never a silent pass).
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
const core = require('../../src/adapters/docx/families/core-properties.cjs');
const pageSetup = require('../../src/adapters/docx/families/page-setup.cjs');
const style = require('../../src/adapters/docx/families/style-definition.cjs');

const BODY = [{ kind: 'paragraph', text: 'GH479U10.2 body', locator: { fingerprint: 'x' } }];
const SECTION = { pageWidth: 12240, pageHeight: 15840, margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 }, columnsCount: 1, columnsSpaces: 0, startPageNumber: 1, type: 'nextPage' };
// n pending revisions as the driver's own `allChanges` rows (author/date/value signature is what the nonzero comparison reads)
const rows = (n, author = 'A') => Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author, date: 1000 + i, reviewedElement: `e${i}`, value: `v${i}`, authorSeq: i }));
const tcOf = (n, author) => (n === undefined ? {} : { trackChanges: { trackModeOn: false, pendingRevisionCount: n, allChanges: rows(n, author) } });

// each family: a planned op, a BEFORE document state, and the AFTER state its own write would leave.
const FAMILIES = {
  set_core_properties: {
    family: core,
    step: { intent: 'set_core_properties', title: 'new' },
    before: { core: { title: 'old', subject: '', keywords: '', creator: 'c' } },
    after: { core: { title: 'new', subject: '', keywords: '', creator: 'c' } },
  },
  set_page_setup: {
    family: pageSetup,
    step: { intent: 'set_page_setup', section: { index: 0, of: 1 }, size: { width: 11000, height: 14000 } },
    before: { sections: [{ ...SECTION }] },
    after: { sections: [{ ...SECTION, pageWidth: 11000, pageHeight: 14000 }] },
  },
  define_style: {
    family: style,
    step: { intent: 'define_style', name: 'GH479U10.2 Style', text: { bold: true } },
    before: { styles: {} },
    after: { styles: { 'GH479U10.2 Style': { text: { bold: true }, paragraph: {} } } },
  },
  modify_style: {
    family: style,
    step: { intent: 'modify_style', name: 'GH479U10.2 Existing', text: { size: 18 } },
    before: { styles: { 'GH479U10.2 Existing': { text: { bold: true }, paragraph: {} } } },
    after: { styles: { 'GH479U10.2 Existing': { text: { bold: true, size: 18 }, paragraph: {} } } },
  },
};
const state = (doc, n, author) => ({ primary: { blocks: BODY, document: { ...doc, ...tcOf(n, author) } } });

for (const [intent, c] of Object.entries(FAMILIES)) {
  const planned = planOperations({ steps: [c.step] });
  const op = planned.operations && planned.operations[0];

  test(`${intent}: the step plans (fixture sanity)`, () => assert.equal(planned.ok, true, JSON.stringify(planned)));

  test(`GREEN: ${intent} verifyPreservation PASSes when its own checks pass AND the pending-revision count (4) is unchanged`, () => {
    const r = c.family.verifyPreservation(op, state(c.before, 4), state(c.after, 4));
    assert.equal(r.ok, true, JSON.stringify(r.evidence));
  });

  test(`RED: ${intent} verifyPreservation FAILs when the pending-revision count changed (4 -> 5), though its own checks alone pass`, () => {
    const own = c.family.verifyPreservation(op, state(c.before), state(c.after));
    assert.equal(own.ok, true, `precondition: the family's own checks pass without a readable count -- ${JSON.stringify(own.evidence)}`);
    const r = c.family.verifyPreservation(op, state(c.before, 4), state(c.after, 5));
    assert.equal(r.ok, false);
    assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  });

  test(`RED: ${intent} verifyPreservation FAILs when a clean document (0) gained a revision (0 -> 1)`, () => {
    const r = c.family.verifyPreservation(op, state(c.before, 0), state(c.after, 1));
    assert.equal(r.ok, false);
    assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  });

  test(`RED: ${intent} verifyPreservation FAILs when the revision COUNT is unchanged but a revision's content signature changed (author A -> B)`, () => {
    const r = c.family.verifyPreservation(op, state(c.before, 4, 'A'), state(c.after, 4, 'B'));
    assert.equal(r.ok, false);
    assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  });

  test(`UNMEASURED: ${intent} follows its own verdict when the count is unreadable, and attaches unmeasured:true`, () => {
    const r = c.family.verifyPreservation(op, state(c.before), state(c.after));
    assert.equal(r.ok, true, JSON.stringify(r.evidence));
    assert.equal(r.evidence.pendingRevisionPreservation.unmeasured, true);
    assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revision-count-unobservable');
  });

  test(`${intent}: a failing OWN check is never rescued by an unchanged revision count`, () => {
    const broken = { ...c.after, ...(intent === 'set_core_properties' ? { core: { ...c.after.core, creator: 'someone else' } } : {}), ...(intent === 'set_page_setup' ? { sections: [{ ...c.after.sections[0], startPageNumber: 9 }] } : {}), ...((intent === 'define_style' || intent === 'modify_style') ? { styles: { ...c.after.styles, Other: { text: { bold: true } } } } : {}) };
    const r = c.family.verifyPreservation(op, state(c.before, 4), state(broken, 4));
    assert.equal(r.ok, false, 'a changed unrequested field / other style must still fail L3');
  });
}
