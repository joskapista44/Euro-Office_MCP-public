'use strict';

/**
 * GH #394 U2: offline-only
 * checks on test/live/docx-gh394-accept-reject-boundary-probe.live.cjs -- the file itself needs a
 * real DS session and is NOT run here. This is a RAW-BUILDER PROBE (no docx_execute_task), so
 * the pre-dispatch-validation lesson from GH #385/#393 does not apply the same way -- instead,
 * every generated round body is checked for syntax (vm.Script) and the probe's own pure
 * helper functions (fourWay, diagnose) are covered with synthetic paragraph-track-info objects.
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { needsPrivate } = require('../helpers/private-source.cjs');

const HARNESS = '../live/docx-gh394-accept-reject-boundary-probe.live.cjs';
const skip = needsPrivate('test/live/docx-gh394-accept-reject-boundary-probe.live.cjs');

test('bulkRoundBody / individualRoundBody are syntactically well-formed (vm.Script)', { skip }, () => {
  const h = require(HARNESS);
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.bulkRoundBody('AcceptAllRevisionChanges')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.bulkRoundBody('RejectAllRevisionChanges')}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.individualRoundBody('AcceptRevisionChange', 'ReviewerA', 'TextAdd', null)}})`));
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.individualRoundBody('RejectRevisionChange', 'ReviewerA', 'TextRem', null)}})`));
  // the RED CONTROL shape -- a non-null value filter embedded as a JSON string literal.
  assert.doesNotThrow(() => new vm.Script(`(function(){${h.individualRoundBody('AcceptRevisionChange', 'ReviewerA', 'TextAdd', 'ZZZ-this-value-cannot-exist-ZZZ')}})`));
});

test('individualRoundBody embeds the exact author/type/value literals passed in, nothing substituted', { skip }, () => {
  const h = require(HARNESS);
  const body = h.individualRoundBody('RejectRevisionChange', 'ReviewerB', 'TextRem', 'some value');
  assert.match(body, /doc\.Document\.RejectRevisionChange\(oChange\)/);
  assert.match(body, /"ReviewerB"/);
  assert.match(body, /"TextRem"/);
  assert.match(body, /"some value"/);
  // null filter must embed the bare literal null, not the string "null".
  const nullBody = h.individualRoundBody('AcceptRevisionChange', 'ReviewerA', 'TextAdd', null);
  assert.match(nullBody, /const wantValue = null;/);
  assert.doesNotMatch(nullBody, /const wantValue = "null"/);
});

test('fourWay: reads the four named paragraphs plus the two never-tracked controls by prefix', { skip }, () => {
  const h = require(HARNESS);
  const h393 = require('../live/docx-gh393-track-changes-read-product.live.cjs');
  const paragraphs = [
    h393.storedParagraphTrackInfo(`<w:p><w:r><w:t>${h393.OUTSIDE}</w:t></w:r></w:p>`),
    h393.storedParagraphTrackInfo(`<w:p><w:r><w:t>${h393.P_PLAIN_BASE}</w:t></w:r></w:p>`),
    h393.storedParagraphTrackInfo('<w:p><w:r><w:t>GH393INS base text</w:t></w:r><w:ins w:id="1" w:author="ReviewerA"><w:r><w:t> tracked-added</w:t></w:r></w:ins></w:p>'),
    h393.storedParagraphTrackInfo('<w:p><w:r><w:t>GH393DEL keep </w:t></w:r><w:del w:id="2" w:author="ReviewerA"><w:r><w:delText>DELETEME</w:delText></w:r></w:del><w:r><w:t> end</w:t></w:r></w:p>'),
    h393.storedParagraphTrackInfo('<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="3" w:author="ReviewerA"><w:rPr/></w:rPrChange></w:rPr><w:t>GH393FMT formatted text</w:t></w:r></w:p>'),
    h393.storedParagraphTrackInfo('<w:p><w:r><w:t>GH393WITNESS untouched base</w:t></w:r><w:ins w:id="4" w:author="ReviewerB"><w:r><w:t> extra</w:t></w:r></w:ins></w:p>'),
  ];
  const four = h.fourWay(paragraphs);
  assert.ok(four.ins && four.ins.hasIns);
  assert.ok(four.del && four.del.hasDel);
  assert.ok(four.fmt && four.fmt.hasRPrChange);
  assert.ok(four.witness && four.witness.hasIns);
  assert.ok(four.outside && four.outside.visibleText === h393.OUTSIDE);
  assert.ok(four.plain && four.plain.visibleText === h393.P_PLAIN_BASE);
  assert.equal(h.fourWay([]).ins, undefined);
});

test('diagnose: target_resolved + the OTHER three untouched flags, per target', { skip }, () => {
  const h = require(HARNESS);
  // a round where ONLY ins resolved (hasIns:false), the other three unchanged, text controls intact.
  const afterInsAccepted = {
    AFTER: {
      ins: { hasIns: false }, del: { hasDel: true }, fmt: { hasRPrChange: true }, witness: { hasIns: true },
      outside: { visibleText: 'GH393OUTSIDE marker' }, plain: { visibleText: 'GH393PLAIN control text' },
    },
  };
  const hH393 = require('../live/docx-gh393-track-changes-read-product.live.cjs');
  const d = h.diagnose(afterInsAccepted, { target: 'ins' });
  assert.equal(d.target_resolved, true);
  assert.equal(d.del_untouched, true);
  assert.equal(d.fmt_untouched, true);
  assert.equal(d.witness_untouched, true);
  assert.equal(d.outside_text_unchanged, afterInsAccepted.AFTER.outside.visibleText === hH393.OUTSIDE);
  assert.equal('ins_untouched' in d, false, 'the TARGET itself is never reported as "untouched"');

  // NEG. KONTROLL: if a NON-targeted paragraph's own marker also disappeared, untouched must say so.
  const collateralLoss = {
    AFTER: {
      ins: { hasIns: false }, del: { hasDel: true }, fmt: { hasRPrChange: false }, witness: { hasIns: true },
      outside: { visibleText: 'GH393OUTSIDE marker' }, plain: { visibleText: 'GH393PLAIN control text' },
    },
  };
  const d2 = h.diagnose(collateralLoss, { target: 'ins' });
  assert.equal(d2.fmt_untouched, false);

  // target 'all' (bulk rounds): every one of the four must have resolved.
  const bulkAfter = { AFTER: { ins: { hasIns: false }, del: { hasDel: false }, fmt: { hasRPrChange: false }, witness: { hasIns: false }, outside: { visibleText: 'x' }, plain: { visibleText: 'y' } } };
  assert.equal(h.diagnose(bulkAfter, { target: 'all' }).target_resolved, true);

  // target null (the RED CONTROL): no target_resolved claim, no untouched map -- diagnose() must not throw.
  const redAfter = { AFTER: { ins: { hasIns: true }, del: { hasDel: true }, fmt: { hasRPrChange: true }, witness: { hasIns: true }, outside: { visibleText: 'x' }, plain: { visibleText: 'y' } } };
  const d3 = h.diagnose(redAfter, { target: null });
  assert.equal(d3.target_resolved, null);
  assert.equal('ins_untouched' in d3, false);

  assert.equal(h.diagnose({}, { target: 'ins' }), null, 'no AFTER yet (round still running/errored) -> null, not a throw');
});
