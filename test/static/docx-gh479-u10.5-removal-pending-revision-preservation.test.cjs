'use strict';

/**
 * GH #479 U10.5 (parent #467): the verifyPreservation of the seven delete / replace / remove
 * intents folds in the pending-revision re-proof through the one shared wrapper
 * (doc-level-revision-exemption.cjs). Per intent: GREEN / RED / UNMEASURED where the family's own
 * L3 can pass on a fabricated before/after pair (the revision set must then be re-proved), and the
 * WIRING checks for all seven -- a changed count, a clean document that gained a revision and a
 * same-count content change are reported by name even when the family's own checks cannot pass, an
 * unchanged set attaches its measured counts as evidence, an unreadable count is attached as unmeasured. The
 * end-to-end GREEN for the intents without an offline model is the LIVE probe's job.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const { planOperations } = require('../../src/adapters/docx/adapter.cjs');
const { normalizeInventory } = require('../../src/adapters/docx/inventory.cjs');
const image = require('../../src/adapters/docx/families/image.cjs');
const shapeEdit = require('../../src/adapters/docx/families/shape-edit.cjs');
const chartEdit = require('../../src/adapters/docx/families/chart-edit.cjs');
const sectionBreakRemove = require('../../src/adapters/docx/families/section-break-remove.cjs');
const hyperlinkRemove = require('../../src/adapters/docx/families/hyperlink-remove.cjs');
const rich = require('../../src/adapters/docx/families/rich.cjs');

const MM = 36000;
const ANCHOR = 'GH479U10.5 anchor';
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const rows = (n, author = 'A') => Array.from({ length: n }, (_, i) => ({ type: 'TextAdd', author, date: 1000 + i, reviewedElement: `e${i}`, value: `v${i}`, authorSeq: i }));
const tcOf = (n, author) => (n === undefined ? {} : { trackChanges: { trackModeOn: false, pendingRevisionCount: n, allChanges: rows(n, author) } });
const imageRow = (over = {}) => ({ index: 0, descr: null, title: null, cx: 914400, cy: 914400, drawingType: 'inline', wrapType: 'none', paragraph: 'host', ...over });
const shapeRow = { index: 0, text: 't', cx: 60 * MM, cy: 20 * MM, paragraph: '', previous: ANCHOR, preset: 'rect', fill: { type: 'solid', color: { type: 'srgb', color: 'FF0000' } }, stroke: { widthEmu: 19050, color: { type: 'srgb', color: '000000' } } };
const chartRow = { index: 0, type: 'bar', cx: 90 * MM, cy: 60 * MM, paragraph: '', previous: ANCHOR, seriesJson: JSON.stringify([{ name: 'S', values: [1, 2] }]), categoriesJson: JSON.stringify(['A', 'B']), title: null, legend: null };

// wiringOnly: the family's own L3 cannot pass on a cheaply fabricated pair, so only the revision wiring is tested offline
const CASES = {
  delete_image: { fam: image, step: { intent: 'delete_image', selector: { index: 0 } }, html: '<p>host</p>', before: { images: [imageRow()] }, after: { images: [] } },
  replace_image: { fam: image, step: { intent: 'replace_image', selector: { index: 0 }, source: PNG }, html: '<p>host</p>', before: { images: [imageRow()] }, after: { images: [imageRow({ cx: 1, cy: 1 })] }, wiringOnly: true },
  delete_shape: { fam: shapeEdit, step: { intent: 'delete_shape', selector: { afterParagraph: ANCHOR } }, html: `<p>${ANCHOR}</p><p>shape host</p><p>tail</p>`, htmlAfter: `<p>${ANCHOR}</p><p>tail</p>`, before: { shapes: [shapeRow] }, after: { shapes: [] } },
  delete_chart: { fam: chartEdit, step: { intent: 'delete_chart', selector: { afterParagraph: ANCHOR } }, html: `<p>${ANCHOR}</p><p>chart host</p><p>tail</p>`, htmlAfter: `<p>${ANCHOR}</p><p>tail</p>`, before: { charts: [chartRow] }, after: { charts: [] } },
  remove_section_break: { fam: sectionBreakRemove, step: { intent: 'remove_section_break', section: { index: 0, of: 2 } }, html: '<p>s0</p><p>s1</p>', before: { sections: [{ index: 0 }, { index: 1 }] }, after: { sections: [{ index: 0 }] }, wiringOnly: true },
  remove_link: { fam: hyperlinkRemove, step: { intent: 'remove_link', selector: { text: 'host link here' } }, html: '<p>host link here</p>', before: {}, after: {}, wiringOnly: true },
  remove_bookmark: { fam: rich, step: { intent: 'remove_bookmark', name: 'bm1' }, html: '<p>host</p>', before: { bookmarks: [{ name: 'bm1', text: 'host' }] }, after: { bookmarks: [] } },
};
const htmlOf = (c, which) => (c.htmlAfter && which === 'after' ? c.htmlAfter : c.html);
const state = (c, which, n, author) => ({ primary: normalizeInventory({ html: htmlOf(c, which), document: { shapes: [], charts: [], images: [], ...c[which], ...tcOf(n, author) } }) });

for (const [intent, c] of Object.entries(CASES)) {
  const planned = planOperations({ steps: [c.step] });
  const op = planned.operations && planned.operations[0];

  test(`${intent}: the step plans (fixture sanity)`, () => assert.equal(planned.ok, true, JSON.stringify(planned)));

  if (!c.wiringOnly) {
    test(`GREEN: ${intent} verifyPreservation PASSes when its own checks pass AND the pending-revision set (4) is unchanged`, () => {
      const own = c.fam.verifyPreservation(op, state(c, 'before'), state(c, 'after'));
      assert.equal(own.ok, true, `precondition -- the family's own checks pass without a readable count: ${JSON.stringify(own.evidence)}`);
      const r = c.fam.verifyPreservation(op, state(c, 'before', 4), state(c, 'after', 4));
      assert.equal(r.ok, true, JSON.stringify(r.evidence));
    });
    test(`RED: ${intent} FAILs when the revision count changed (4 -> 5), though its own checks alone pass`, () => {
      const r = c.fam.verifyPreservation(op, state(c, 'before', 4), state(c, 'after', 5));
      assert.equal(r.ok, false);
      assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
    });
    test(`UNMEASURED: ${intent} follows its own verdict when the count is unreadable, and attaches unmeasured:true`, () => {
      const r = c.fam.verifyPreservation(op, state(c, 'before'), state(c, 'after'));
      assert.equal(r.ok, true, JSON.stringify(r.evidence));
      assert.equal(r.evidence.pendingRevisionPreservation.unmeasured, true);
    });
  }

  test(`WIRING: ${intent} reports a changed count (4 -> 5), a clean document that gained a revision (0 -> 1) and a same-count content change by name`, () => {
    const verify = (a, b) => c.fam.verifyPreservation(op, a, b);
    const r = verify(state(c, 'before', 4), state(c, 'after', 5));
    assert.equal(r.ok, false);
    assert.equal(r.evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
    assert.equal(verify(state(c, 'before', 0), state(c, 'after', 1)).evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
    assert.equal(verify(state(c, 'before', 4, 'A'), state(c, 'after', 4, 'B')).evidence.pendingRevisionPreservation.reason, 'pending-revisions-changed');
  });
  test(`WIRING: ${intent} attaches the measured counts (unchanged) as evidence, and unmeasured:true when the count is unreadable`, () => {
    const same = c.fam.verifyPreservation(op, state(c, 'before', 4), state(c, 'after', 4));
    assert.equal(same.evidence.pendingRevisionPreservation.reason, 'pending-revisions-unchanged-by-signature', 'unchanged -> the measured counts ride along');
    assert.equal(same.evidence.pendingRevisionPreservation.beforeCount, same.evidence.pendingRevisionPreservation.afterCount);
    const unread = c.fam.verifyPreservation(op, state(c, 'before'), state(c, 'after'));
    assert.equal(unread.evidence.pendingRevisionPreservation.unmeasured, true);
  });
}
