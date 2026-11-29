'use strict';

/**
 * GH #466 U1-G10 (offline): modify_style.paragraph takes the format_text LINE SPACING fields (lineSpacing = a MULTIPLE, or lineSpacingRule exact | atLeast + lineHeight in POINTS). LIVE-measured premise (the U1-G10 technique probe, prod DS,
 * u466g10-probe-live.json): ApiStyle.GetParaPr().SetSpacingLine(value, rule) on an EXISTING style stores w:line / w:lineRule, MERGES with the style's other pPr, REPLACES a previous value cleanly, is idempotent, works on a built-in style;
 * the engine does NOT validate (unknown rule = silent no-op; 0 / negative / a raw multiple are STORED) and the ParaPr getters THROW on a style -- so the request is pre-validated here and the VERDICT is the SAVED styles.xml (stored-only).
 * NOT claimed: the cascade onto the paragraphs that use the style (W10-2 "NOT independently verified").
 */
const test = require('node:test');
const assert = require('node:assert/strict');

const F = require('../../src/adapters/docx/families/style-definition.cjs');
const PP = require('../../src/adapters/docx/families/paragraph-props-stored.cjs');
const SX = require('../../src/adapters/docx/style-stored-xml.cjs');
const D = require('../../src/server/docx-write-tools.cjs');
const R = require('../../src/server/docx-readback.cjs');
const W = require('../../src/server/write-tools.cjs');
const { zipParts } = require('../../src/server/document-create-seeds.cjs');

const mod = (paragraph, extra = {}) => ({ intent: 'modify_style', name: 'ZZZ-g10', paragraph, ...extra });
const planOf = (step, i = 0) => F.plan(step, i);
const refusal = (paragraph, intent = 'modify_style') => { const r = planOf({ ...mod(paragraph), intent }); assert.equal(r.ok, false, JSON.stringify(paragraph)); return r.detail; };

// ---- plan: the fields, the pairing, the named refusals ------------------------------------------------------------------------------------------------------------------------------

test('plan: lineSpacing (a multiple) or lineSpacingRule + lineHeight (points) is accepted on modify_style, beside the other paragraph fields', () => {
  assert.deepEqual(planOf(mod({ lineSpacing: 1.15 })).operation.fields.paragraph, { lineSpacing: 1.15 });
  assert.deepEqual(planOf(mod({ lineSpacingRule: 'exact', lineHeight: 14.5, spacingAfter: 6 })).operation.fields.paragraph, { spacingAfter: 6, lineSpacingRule: 'exact', lineHeight: 14.5 });
  assert.deepEqual(planOf(mod({ lineSpacingRule: 'atLeast', lineHeight: 12 })).operation.fields.paragraph, { lineSpacingRule: 'atLeast', lineHeight: 12 });
  assert.deepEqual(F.PARAGRAPH_FIELDS.slice(-3), ['lineSpacing', 'lineSpacingRule', 'lineHeight']);
});
test('plan: NEGATIVES named BEFORE any write -- unknown rule, a rule without a height (and the reverse), 0 / negative / out-of-range, a non-number, lineSpacing with the pair; define_style takes them too with the same refusals', () => {
  assert.match(refusal({ lineSpacingRule: 'both', lineHeight: 14 }), /lineSpacingRule must be one of exact, atLeast/);
  assert.match(refusal({ lineSpacingRule: 'auto', lineHeight: 14 }), /lineSpacingRule must be one of exact, atLeast/, 'auto is lineSpacing\'s own path');
  assert.match(refusal({ lineSpacingRule: 'exact' }), /must be given together/); assert.match(refusal({ lineHeight: 14 }), /must be given together/);
  for (const v of [0, -240, -1, 0.05, 10.5, '2', null, NaN, Infinity]) assert.match(refusal({ lineSpacing: v }), /lineSpacing must be a multiple between 0.1 and 10/, String(v));
  for (const v of [0, -5, 0.5, 1001, '14', NaN]) assert.match(refusal({ lineSpacingRule: 'exact', lineHeight: v }), /lineHeight must be a number of points between 1 and 1000/, String(v));
  assert.match(refusal({ lineSpacing: 1.5, lineSpacingRule: 'exact', lineHeight: 14 }), /cannot be combined/);
  assert.match(refusal({ lineSpacing: 1.5, lineHeight: 14 }), /cannot be combined/);
  // define_style takes the SAME fields and the SAME pre-validation (the fresh-style write is the GH #292 S2 probe's measured case)
  assert.deepEqual(planOf({ intent: 'define_style', name: 'ZZZ-new', paragraph: { lineSpacing: 1.5, spacingAfter: 6 } }).operation.fields.paragraph, { spacingAfter: 6, lineSpacing: 1.5 });
  assert.deepEqual(planOf({ intent: 'define_style', name: 'ZZZ-new', paragraph: { lineSpacingRule: 'exact', lineHeight: 15 } }).operation.fields.paragraph, { lineSpacingRule: 'exact', lineHeight: 15 });
  for (const p of [{ lineSpacingRule: 'both', lineHeight: 14 }, { lineSpacingRule: 'exact' }, { lineSpacing: 0 }, { lineSpacing: 1.5, lineHeight: 14, lineSpacingRule: 'exact' }]) assert.equal(refusal(p, 'define_style') === refusal(p), true, `define_style refuses ${JSON.stringify(p)} with the SAME named reason`);
  assert.match(refusal({ lineSpacing: 1.5, bogus: 1 }), /field-unsupported: step 0 \(style\)\.paragraph\.bogus/);
});

test('schema: the request validator takes the three fields on modify_style with format_text\'s ranges (a bad rule / range is a schema refusal)', () => {
  const check = s => D.validateDocxWriteRequest({ fileId: '1', task: { id: 't', steps: [s] } });
  assert.equal(check(mod({ lineSpacing: 1.5 })).ok, true); assert.equal(check(mod({ lineSpacingRule: 'atLeast', lineHeight: 18 })).ok, true);
  for (const p of [{ lineSpacing: 0 }, { lineSpacing: 11 }, { lineSpacingRule: 'both', lineHeight: 14 }, { lineSpacingRule: 'exact', lineHeight: 0 }, { lineSpacing: 1.5, nope: 1 }]) assert.equal(check(mod(p)).ok, false, JSON.stringify(p));
});

// ---- lower: the SAME SetSpacingLine call as format_text, units converted ----------------------------------------------------------------------------------------------------------

function run(fields, { style = 'ZZZ-g10', mode = 'modify' } = {}) {
  const calls = []; const pp = new Proxy({}, { get: (_, n) => (...a) => { calls.push([n, ...a]); } });
  const st = { GetName: () => style, GetParaPr: () => pp, GetTextPr: () => null };
  const Api = { GetDocument: () => ({ GetStyle: () => (mode === 'define' ? { GetName: () => 'Normal' } : st), CreateStyle: () => st }) };
  const body = F.commandBody({ family: 'styleDefinition', action: 'styleDefinition', mode, name: style, fields });
  new Function('Api', body)(Api);
  return calls;
}
test('lower: a multiple becomes 240ths with \'auto\' (never the raw multiple), points become twentieths with the rule; nothing else is written', () => {
  assert.deepEqual(run({ paragraph: { lineSpacing: 1.15 } }), [['SetSpacingLine', 276, 'auto']]);
  assert.deepEqual(run({ paragraph: { lineSpacing: 2 } }), [['SetSpacingLine', 480, 'auto']], 'NEG: 2 is NOT stored as 2 (the probe measured the raw-unit trap)');
  assert.deepEqual(run({ paragraph: { lineSpacingRule: 'exact', lineHeight: 15 } }), [['SetSpacingLine', 300, 'exact']]);
  assert.deepEqual(run({ paragraph: { lineSpacingRule: 'atLeast', lineHeight: 20.25 } }), [['SetSpacingLine', 405, 'atLeast']]);
  assert.deepEqual(run({ paragraph: { spacingAfter: 6, lineSpacing: 1.5 } }).map(c => c[0]), ['SetSpacingAfter', 'SetSpacingLine'], 'the existing fields keep their own setters; merge is the engine\'s (M1 / M4)');
  assert.deepEqual(run({ paragraph: { keepNext: true } }).map(c => c[0]), ['SetKeepNext'], 'NEG: a request without a line field never calls SetSpacingLine');
});

// ---- classify / L1 on the live style read (ToJSON pPr.spacing; the getters throw) ----------------------------------------------------------------------------------------------

const live = (over = {}) => ({ identity: { styleType: 'paragraphStyle', name: 'ZZZ-g10' }, text: {}, paragraph: { lineSpacing: 'inherited', lineSpacingRule: 'inherited', lineHeight: 'inherited', ...over } });
const primaryOf = st => ({ primary: { document: { styles: { 'ZZZ-g10': st } } } });
const opOf = p => planOf(mod(p)).operation;
test('classify / L1: a live style that already holds the request is SATISFIED (compared in twips); a different rule, value or an inherited read is APPLY; a retry is idempotent (M3)', () => {
  const m = opOf({ lineSpacing: 1.15 });
  assert.equal(F.classify(primaryOf(live({ lineSpacing: 276 / 240, lineSpacingRule: 'auto' })).primary, m).state, 'SATISFIED');
  assert.equal(F.classify(primaryOf(live()).primary, m).state, 'APPLY', 'inherited is no proof');
  assert.equal(F.classify(primaryOf(live({ lineSpacing: 1.5, lineSpacingRule: 'auto' })).primary, m).state, 'APPLY');
  assert.equal(F.classify(primaryOf(live({ lineSpacingRule: 'exact', lineHeight: 15 })).primary, m).state, 'APPLY', 'an exact style is not an auto 1.15 (the multiple reads inherited then)');
  const x = opOf({ lineSpacingRule: 'exact', lineHeight: 15 });
  assert.equal(F.classify(primaryOf(live({ lineSpacingRule: 'exact', lineHeight: 15 })).primary, x).state, 'SATISFIED');
  assert.equal(F.classify(primaryOf(live({ lineSpacingRule: 'atLeast', lineHeight: 15 })).primary, x).state, 'APPLY', 'the stale rule is replaced (M2), not kept');
  assert.equal(F.classify(primaryOf(live({ lineSpacing: 'UNOBSERVABLE:non-numeric-spacing-line' })).primary, m).state, 'APPLY');
  const third = opOf({ lineSpacing: 1.333 }); assert.equal(F.classify(primaryOf(live({ lineSpacing: 320 / 240, lineSpacingRule: 'auto' })).primary, third).state, 'SATISFIED', 'twips-exact, never a float accident');
  const before = primaryOf(live()); const after = primaryOf(live({ lineSpacing: 276 / 240, lineSpacingRule: 'auto' }));
  assert.equal(F.verifyPrimitive(m, before, after).ok, true); assert.equal(F.verifyPrimitive(m, before, before).ok, false, 'NEG: nothing took live');
});

// ---- the stored reader (styles.xml) ------------------------------------------------------------------------------------------------------------------------------------------------

const sty = (name, ppr, extra = '') => `<w:style w:type="paragraph" w:styleId="${name.replace(/\W/g, '')}"><w:name w:val="${name}"/>${ppr === null ? '' : `<w:pPr>${ppr}</w:pPr>`}${extra}</w:style>`;
const stylesXml = (...s) => `<?xml version="1.0"?><w:styles>${s.join('')}</w:styles>`;
const MERGE = '<w:keepNext/><w:spacing w:before="60" w:after="120"/><w:ind w:left="360"/><w:outlineLvl w:val="0"/>';
test('reader: styles by NAME (entities decoded), pPr facts (spacing, ind start/end, jc, flags, outlineLvl); a tblStylePr / pPrChange never leaks; an absent element is null; duplicates are named', () => {
  const x = stylesXml(sty('A &amp; B', MERGE.replace('w:after="120"', 'w:after="120" w:line="276" w:lineRule="auto"'), '<w:tblStylePr w:type="firstRow"><w:pPr><w:spacing w:line="999" w:lineRule="exact"/></w:pPr></w:tblStylePr>'), sty('Plain', null), sty('Chg', '<w:jc w:val="center"/><w:pPrChange w:id="1"><w:pPr><w:spacing w:line="888" w:lineRule="exact"/></w:pPr></w:pPrChange>'), sty('Plain', '<w:jc w:val="right"/>'));
  const r = SX.storedStyles(x);
  assert.deepEqual(Object.keys(r.styles), ['A & B', 'Plain', 'Chg']); assert.deepEqual(r.duplicates, ['Plain']);
  assert.deepEqual([r.styles['A & B'].pr.line, r.styles['A & B'].pr.lineRule, r.styles['A & B'].pr.before, r.styles['A & B'].pr.left, r.styles['A & B'].pr.keepNext, r.styles['A & B'].pr.outlineLvl], ['276', 'auto', '60', '360', 'true', '0']);
  assert.deepEqual([r.styles.Plain.pr.line, r.styles.Plain.pr.keepNext, r.styles.Plain.pr.jc], [null, null, null], 'a style with no pPr states nothing');
  assert.deepEqual([r.styles.Chg.pr.line, r.styles.Chg.pr.jc], [null, 'center'], 'a tracked pPrChange is cut out');
  assert.deepEqual(SX.storedStyles(''), { styles: null, reason: 'styles-xml-unreadable' }); assert.equal(SX.storedStyles(null).styles, null);
});

// ---- the stored verify (the verdict) --------------------------------------------------------------------------------------------------------------------------------------------------

const S = (...s) => SX.storedStyles(stylesXml(...s));
const LINE = (n, rule) => `<w:spacing w:before="60" w:after="120" w:line="${n}" w:lineRule="${rule}"/>`;
const TAIL = '<w:keepNext/><w:ind w:left="360"/><w:outlineLvl w:val="0"/>';
const OTHERS = () => [sty('Other', '<w:jc w:val="center"/>'), sty('Normal', null)];
const before0 = () => S(sty('ZZZ-g10', '<w:spacing w:before="60" w:after="120"/>' + TAIL), ...OTHERS());
test('verify: M1 merge -- the target holds line / lineRule, before / after / ind / keepNext / outlineLvl STAY; stored = the request read back in the request\'s own units', () => {
  const op = opOf({ lineSpacing: 1.15 });
  const ok = PP.storedStyleParagraphVerify(op, before0(), S(sty('ZZZ-g10', LINE(276, 'auto') + TAIL), ...OTHERS()));
  assert.deepEqual([ok.status, ok.stored], ['VERIFIED', { lineSpacing: 1.15 }]); assert.match(ok.cascade, /NOT independently verified/);
  const x = PP.storedStyleParagraphVerify(opOf({ lineSpacingRule: 'exact', lineHeight: 15 }), before0(), S(sty('ZZZ-g10', LINE(300, 'exact') + TAIL), ...OTHERS()));
  assert.deepEqual([x.status, x.stored], ['VERIFIED', { lineSpacingRule: 'exact', lineHeight: 15 }]);
});
test('verify: NEGATIVES -- nothing stored, the stale rule, a lost merge fact, a moved / appeared / vanished other style are MISMATCH, named', () => {
  const op = opOf({ lineSpacing: 1.15 }); const v = after => PP.storedStyleParagraphVerify(op, before0(), after);
  assert.equal(v(before0()).status, 'MISMATCH', 'nothing stored');
  assert.deepEqual(v(S(sty('ZZZ-g10', LINE(276, 'exact') + TAIL), ...OTHERS())).mismatches.map(m => m.part), ['style:ZZZ-g10.lineRule'], 'the right value under the wrong rule');
  assert.equal(v(S(sty('ZZZ-g10', LINE(360, 'auto') + TAIL), ...OTHERS())).status, 'MISMATCH', 'a different value');
  assert.match(v(S(sty('ZZZ-g10', LINE(276, 'auto') + '<w:ind w:left="360"/>'), ...OTHERS())).mismatches[0].part, /keepNext,outlineLvl must not change/, 'the merge dropped keepNext / outlineLvl');
  assert.match(v(S(sty('ZZZ-g10', '<w:spacing w:line="276" w:lineRule="auto"/>' + TAIL), ...OTHERS())).mismatches[0].part, /before,after must not change/, 'the merge dropped before / after');
  assert.match(v(S(sty('ZZZ-g10', LINE(276, 'auto') + TAIL), sty('Other', '<w:jc w:val="right"/>'), sty('Normal', null))).mismatches[0].part, /style:Other \(must not change\)/);
  assert.match(v(S(sty('ZZZ-g10', LINE(276, 'auto') + TAIL), ...OTHERS(), sty('Brand new', null))).mismatches[0].part, /style:Brand new \(must not appear\)/);
  assert.match(v(S(sty('ZZZ-g10', LINE(276, 'auto') + TAIL), sty('Other', '<w:jc w:val="center"/>'))).mismatches[0].part, /style:Normal \(must not vanish\)/);
});
test('verify: NOT_MEASURED (never a guessed verdict) -- unreadable styles, the style missing before / after, an ambiguous or duplicated name, a request without a line field; the built-in `heading 1` matches `Heading 1`', () => {
  const op = opOf({ lineSpacing: 1.15 }); const ok = S(sty('ZZZ-g10', LINE(276, 'auto') + TAIL), ...OTHERS());
  assert.equal(PP.storedStyleParagraphVerify(op, before0(), { styles: null, reason: 'x' }).failureReason, 'stored-styles-unreadable');
  assert.equal(PP.storedStyleParagraphVerify(op, S(...OTHERS()), ok).failureReason, 'before-stored-style-not-found');
  assert.equal(PP.storedStyleParagraphVerify(op, before0(), S(...OTHERS())).failureReason, 'after-stored-style-not-found');
  assert.equal(PP.storedStyleParagraphVerify(op, before0(), S(sty('ZZZ-g10', LINE(276, 'auto') + TAIL), sty('ZZZ-g10', null))).failureReason, 'stored-style-name-duplicated');
  assert.equal(PP.storedStyleParagraphVerify(opOf({ spacingAfter: 6 }), before0(), ok).failureReason, 'no-stored-style-line-spacing-request');
  const h = n => S(sty('heading 1', '<w:keepNext/>' + (n ? `<w:spacing w:line="${n}" w:lineRule="auto"/>` : '')), sty('Other', null)); const h1 = { ...planOf({ intent: 'modify_style', name: 'Heading 1', paragraph: { lineSpacing: 1.1 } }).operation };
  assert.equal(PP.storedStyleParagraphVerify(h1, h(0), h(264)).status, 'VERIFIED', 'the OOXML built-in name is lower-case');
  const twins = x => S(sty('heading 1', x), sty('HEADING 1', x)); assert.equal(PP.storedStyleParagraphVerify(h1, twins(null), twins(LINE(264, 'auto'))).failureReason, 'before-stored-style-name-ambiguous');
});

// ---- the handler functions, the receipt and the readback --------------------------------------------------------------------------------------------------------------------------

const okReceipt = { ok: true, operations: [], persistence: { state: 'FORCESAVE_CONFIRMED' } };
const finalOf = o => ({ execution: { appliedOperations: [{ operationId: o.id, status: 'APPLIED' }] } });
const source = bytes => ({ readPackage: async () => ({ ok: true, bytes }) });
const pkg = xml => zipParts({ '[Content_Types].xml': 'x', 'word/document.xml': '<w:document/>', 'word/styles.xml': xml });
test('run / apply (modify_style): the stored values are the receipt readback (stored-package), MISMATCH -> PARAGRAPH_PROPS_NOT_STORED, NOT_MEASURED -> PARAGRAPH_PROPS_VERIFY_NOT_MEASURED; a step without a line field, a failed op, an unconfirmed save are untouched', async () => {
  const s = mod({ lineSpacing: 1.15 }); const o = planOf(s).operation; const v = { fileId: '7', task: { steps: [s] } };
  const pre = pkg(stylesXml(sty('ZZZ-g10', '<w:spacing w:before="60"/>' + TAIL), ...OTHERS())); const post = pkg(stylesXml(sty('ZZZ-g10', LINE(276, 'auto').replace(' w:after="120"', '').replace(' w:before="60"', ' w:before="60"') + TAIL), ...OTHERS()));
  const pv = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  assert.deepEqual([pv.status, pv.stored, pv.checked], ['VERIFIED', { lineSpacing: 1.15 }, [o.id]]);
  const done = R.applyStoredReadback(D.applyParagraphPropsStoredVerify({ ...okReceipt, operations: [{ id: o.id, status: 'APPLIED', readback: { lineSpacing: 1.15, bogus: 1 }, readbackSource: 'live-session' }] }, pv));
  assert.equal(done.ok, true); assert.deepEqual([done.operations[0].readback.lineSpacing, done.operations[0].readbackFieldSources.lineSpacing], [1.15, 'stored-package']);
  const bad = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(pre), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre });
  const rb = D.applyParagraphPropsStoredVerify({ ...okReceipt }, bad); assert.deepEqual([bad.status, rb.ok, rb.code], ['MISMATCH', false, W.WRITE_ERRORS.PARAGRAPH_PROPS_NOT_STORED]);
  const nm = await D.runParagraphPropsStoredVerify({ corePropertiesSource: null, v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); const rn = D.applyParagraphPropsStoredVerify({ ...okReceipt }, nm);
  assert.deepEqual([nm.status, rn.ok, rn.code], ['NOT_MEASURED', false, W.WRITE_ERRORS.PARAGRAPH_PROPS_VERIFY_NOT_MEASURED]);
  const noStyles = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(zipParts({ '[Content_Types].xml': 'x' })), v, r: okReceipt, final: finalOf(o), prePackageBytes: pre }); assert.equal(noStyles.status, 'NOT_MEASURED');
  assert.equal(await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: { execution: { appliedOperations: [{ operationId: o.id, status: 'SATISFIED' }] } }, prePackageBytes: pre }), null, 'an idempotent retry writes nothing -> nothing to verify');
  assert.equal(await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: { ...okReceipt, persistence: { state: 'NOT_CONFIRMED' } }, final: finalOf(o), prePackageBytes: pre }), null);
  const other = mod({ spacingAfter: 6 }); const oo = planOf(other).operation;
  assert.equal(await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v: { fileId: '7', task: { steps: [other] } }, r: okReceipt, final: finalOf(oo), prePackageBytes: pre }), null, 'a style step without a line field keeps today\'s behaviour');
  assert.equal((await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(post), v, r: okReceipt, final: finalOf(o), prePackageBytes: null })).failureReason, 'no-before-package');
});

// ---- define_style: the fresh style ---------------------------------------------------------------------------------------------------------------------------------------------------

test('define_style: lower writes the SAME SetSpacingLine; the stored verify accepts a style that did not exist before (the only one allowed to appear) and judges it BY VALUE', async () => {
  assert.deepEqual(run({ type: 'paragraph', paragraph: { lineSpacing: 1.5 } }, { mode: 'define', style: 'ZZZ-new' }), [['SetSpacingLine', 360, 'auto']]);
  const op = planOf({ intent: 'define_style', name: 'ZZZ-new', paragraph: { lineSpacingRule: 'atLeast', lineHeight: 20, spacingAfter: 6 } }).operation;
  const b = S(...OTHERS());
  const ok = PP.storedStyleParagraphVerify(op, b, S(sty('ZZZ-new', '<w:spacing w:after="120" w:line="400" w:lineRule="atLeast"/>'), ...OTHERS()));
  assert.deepEqual([ok.status, ok.stored], ['VERIFIED', { lineSpacingRule: 'atLeast', lineHeight: 20 }]);
  assert.equal(PP.storedStyleParagraphVerify(op, b, S(sty('ZZZ-new', '<w:spacing w:after="120"/>'), ...OTHERS())).status, 'MISMATCH', 'NEG: the fresh style lacks the line');
  assert.equal(PP.storedStyleParagraphVerify(op, b, S(...OTHERS())).failureReason, 'after-stored-style-not-found', 'NEG: nothing was created');
  assert.match(PP.storedStyleParagraphVerify(op, b, S(sty('ZZZ-new', LINE(400, 'atLeast')), sty('Stray', null), ...OTHERS())).mismatches[0].part, /style:Stray \(must not appear\)/, 'NEG: a SECOND new style');
  assert.match(PP.storedStyleParagraphVerify(op, b, S(sty('ZZZ-new', LINE(400, 'atLeast')), sty('Other', '<w:jc w:val="right"/>'), sty('Normal', null))).mismatches[0].part, /style:Other \(must not change\)/);
  const mdl = opOf({ lineSpacing: 1.15 }); assert.equal(PP.storedStyleParagraphVerify(mdl, S(...OTHERS()), S(sty('ZZZ-g10', LINE(276, 'auto')), ...OTHERS())).failureReason, 'before-stored-style-not-found', 'a MODIFY of a style absent before stays NOT_MEASURED');
  const s0 = { intent: 'define_style', name: 'ZZZ-new', paragraph: { lineSpacing: 1.5 } }; const o = planOf(s0).operation; const v = { fileId: '7', task: { steps: [s0] } };
  const pv = await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(pkg(stylesXml(sty('ZZZ-new', LINE(360, 'auto')), ...OTHERS()))), v, r: okReceipt, final: finalOf(o), prePackageBytes: pkg(stylesXml(...OTHERS())) });
  assert.deepEqual([pv.status, pv.stored], ['VERIFIED', { lineSpacing: 1.5 }]);
  assert.equal(await D.runParagraphPropsStoredVerify({ corePropertiesSource: source(pkg(stylesXml())), v: { fileId: '7', task: { steps: [{ intent: 'define_style', name: 'ZZZ-new', paragraph: { spacingAfter: 6 } }] } }, r: okReceipt, final: finalOf(planOf({ intent: 'define_style', name: 'ZZZ-new', paragraph: { spacingAfter: 6 } }).operation), prePackageBytes: null }), null, 'a define without a line field keeps today\'s behaviour');
});

test('verify: a beside-field of the SAME step (spacingAfter, spacingBefore, keepLines) is requested and judged -- never a false `must not change`; its stale value is MISMATCH', () => {
  const op = opOf({ spacingAfter: 7, spacingBefore: 3, keepLines: true, lineSpacing: 1.15 });
  const b = S(sty('ZZZ-g10', '<w:spacing w:before="60" w:after="120"/>' + TAIL), ...OTHERS());
  const post = (after, extra = '<w:keepLines/>') => S(sty('ZZZ-g10', `${extra}<w:spacing w:before="60" w:after="${after}" w:line="276" w:lineRule="auto"/>` + TAIL), ...OTHERS());
  const ok = PP.storedStyleParagraphVerify(op, b, post(140)); assert.deepEqual([ok.status, ok.mismatches, ok.stored], ['VERIFIED', [], { lineSpacing: 1.15 }], 'after 120 -> 140 is the REQUEST, not a stray change');
  assert.deepEqual(PP.storedStyleParagraphVerify(op, b, post(120)).mismatches.map(m => m.part), ['style:ZZZ-g10.after'], 'NEG: the beside field did not take');
  assert.equal(PP.storedStyleParagraphVerify(op, b, post(140, '')).status, 'VERIFIED', 'a flag is exempt from must-not-change (its stored form is the engine\'s)');
});
