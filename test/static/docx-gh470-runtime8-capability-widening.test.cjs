'use strict';

/**
 * GH #470 (Track Changes 3/10, card comment #ref, zero LIVE finding on the the production host rev8-candidate):
 * every PRE-EXISTING docx Bridge capability list that includes word /7 must also include word /8
 * -- /8 is /7 plus exactly one new capability (docx.revision.single.write/v1), built by
 * build-rev8.py as three ADDITIVE substitutions against a SHA-pinned /7 input, so every earlier
 * handler is byte-identical by construction (the SAME warrant this card's own
 * DOCX_GH470_BRIDGE_WRITE_RUNTIME_ENTRIES comment names). Before this fix, /7-only lists made
 * every one of those five capabilities look "unproven" on /8 -- the LIVE run actually hit this
 * through DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_ENTRIES (protection-state-unobservable).
 *
 * This test is written GENERICALLY over the module's own exports (not a hand-picked list of the
 * six names known today), specifically so that a FUTURE new /7-capability list that forgets to
 * widen onto /8 is caught HERE, offline -- not discovered the next time someone runs a LIVE
 * harness on /8, which is exactly how this bug was first found.
 */

const test = require('node:test');
const assert = require('node:assert/strict');

const ri = require('../../src/core/runtime-identity.cjs');

const DOCX_RUNTIME_7_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/7';
const DOCX_RUNTIME_8_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/8';

/** every exported docx capability-id list, EXCLUDING the "which document versions exist at all"
 * list (DOCX_RUNTIME_IDS), (GH #422 U7) DOCX_GH422_U7_FIELDSPANS_READ_RUNTIME_IDS (/15-only by the SAME design -- it IS the thing being added on /15, never existed on /7), the GH470 capability's OWN list (which is /8-only by design -- it IS
 * the thing being added, not a pre-existing capability being widened onto /8), (GH #486 U2b)
 * DOCX_GH486_U2B_NOTE_SAFE_REMOVE_RUNTIME_IDS and (GH #486 U2a review fix) DOCX_GH486_U2A_FIELD_
 * REMOVE_RUNTIME_IDS (both /9-only by the SAME design -- each branch IS the thing being added on
 * /9, not a pre-existing capability this /7->/8 invariant covers), and (GH #485 U3 Unit C, plus
 * its own follow-up) DOCX_GH485_U3_GROUP_CHILD_IMAGE_WRITE_RUNTIME_IDS and
 * DOCX_GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIME_IDS (both /10-only by the SAME design -- each
 * IS a thing being added on /10, never existed on /7 either), (GH #479 U11.2c-B / U11.2c-A) DOCX_GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIME_IDS and DOCX_GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIME_IDS (/10-only by the SAME design), (GH #481 U2c, confirmed on the the production host rev10c LIVE round, #ref) DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_IDS and DOCX_GH481_U2B_NOTES_NUMBERING_READ_RUNTIME_IDS (/10-only by the SAME design -- neither ever existed on /7 either), (GH #488 U2) DOCX_GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIME_IDS (starts EMPTY -- the capability's own product-side LIVE round has not run yet; never existed on /7 either), (GH #450 U2 (a)/(b)) DOCX_GH450_TABLE_EXACT_HEIGHT_RUNTIME_IDS and DOCX_GH450_TABLE_GRID_SYNC_RUNTIME_IDS (both /11-only by the SAME design -- neither ever existed on /7 either), (GH #453 U2) DOCX_GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_IDS (/11-only, same design -- never existed on /7 either), (GH #443 U2) DOCX_GH443_U2_LINE_ENDS_WRITE_RUNTIME_IDS (/12-only, same design -- never existed on /7 either), and (GH #453 "B") DOCX_GH453_B_LINE_GROUPMARKER_WRITE_RUNTIME_IDS (/13-only, same design -- never existed on /7 either), (GH #424 WRITE) DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_IDS (/14-only, same design -- never existed on /7 either), and (GH #441 U-AF2) DOCX_GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIME_IDS (/17-only, same design -- never existed on /7 either). */
const DOCX_CAPABILITY_ID_LISTS = Object.keys(ri)
  .filter(k => /^DOCX_.*_RUNTIME_IDS$/.test(k) && k !== 'DOCX_RUNTIME_IDS' && k !== 'DOCX_GH470_BRIDGE_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH422_U7_FIELDSPANS_READ_RUNTIME_IDS' && k !== 'DOCX_GH453_C_AXISSCALE_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH453_D_SERIESDATA_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH453_C_BARGAP_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH486_U2B_NOTE_SAFE_REMOVE_RUNTIME_IDS' && k !== 'DOCX_GH486_U2A_FIELD_REMOVE_RUNTIME_IDS' && k !== 'DOCX_GH485_U3_GROUP_CHILD_IMAGE_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH485_U3_GROUP_CHILD_IMAGE_REPLACE_RUNTIME_IDS' && k !== 'DOCX_GH479_U11_2CB_HYPERLINK_REMOVE_TRACKED_RUNTIME_IDS' && k !== 'DOCX_GH479_U11_2CA_HYPERLINK_ADD_TRACKED_RUNTIME_IDS' && k !== 'DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH481_U2B_NOTES_NUMBERING_READ_RUNTIME_IDS' && k !== 'DOCX_GH488_U2_IMAGE_ALTTITLE_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH450_TABLE_EXACT_HEIGHT_RUNTIME_IDS' && k !== 'DOCX_GH450_TABLE_GRID_SYNC_RUNTIME_IDS' && k !== 'DOCX_GH453_U2_MARKER_SYMBOL_SIZE_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH443_U2_LINE_ENDS_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH453_B_LINE_GROUPMARKER_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH466_TABLE_ROW_CANTSPLIT_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH466_SECTION_COLUMNS_CLEARSTALE_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH424_PAGENUMBERING_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH441_U_AF2_TEXTBOX_AUTOFIT_WRITE_RUNTIME_IDS' && k !== 'DOCX_GH507_U19_CLEAR_RUNTIME_IDS')
  .map(k => ({ name: k, ids: ri[k] }));

test('sanity: the generic export scan actually finds the six known /7-capability lists -- not a vacuous pass', () => {
  const names = DOCX_CAPABILITY_ID_LISTS.map(l => l.name);
  for (const expected of [
    'DOCX_B18_BRIDGE_WRITE_RUNTIME_IDS', 'DOCX_B21_BRIDGE_READ_RUNTIME_IDS',
    'DOCX_GH292S4_BRIDGE_WRITE_RUNTIME_IDS', 'DOCX_GH293L7_BRIDGE_RUNTIME_IDS',
    'DOCX_GH378_BRIDGE_WRITE_RUNTIME_IDS', 'DOCX_GH428_PROTECTION_BRIDGE_READ_RUNTIME_IDS',
  ]) assert.ok(names.includes(expected), `scan missed ${expected}`);
  assert.ok(!names.includes('DOCX_GH470_BRIDGE_WRITE_RUNTIME_IDS'), 'the new capability\'s own list must stay excluded from this invariant');
});

test('every docx capability list that includes word /7 also includes word /8', () => {
  const missing = DOCX_CAPABILITY_ID_LISTS.filter(l => l.ids.includes(DOCX_RUNTIME_7_ID) && !l.ids.includes(DOCX_RUNTIME_8_ID));
  assert.deepEqual(missing.map(l => l.name), [], 'these lists carry /7 but not /8 -- the capability would look unproven on /8');
});

test('RED CONTROL: the scan is not vacuously true -- GH470\'s own excluded list legitimately lacks /7 (proves the filter can still find a real asymmetry)', () => {
  assert.ok(!ri.DOCX_GH470_BRIDGE_WRITE_RUNTIME_IDS.includes(DOCX_RUNTIME_7_ID), 'the new capability never existed on /7, by design');
  assert.ok(ri.DOCX_GH470_BRIDGE_WRITE_RUNTIME_IDS.includes(DOCX_RUNTIME_8_ID), 'and it does exist on /8 -- this is the thing being added');
});

test('GH #481 U2c: both lists are /10 and /11 -- not /7, not /8 (/10 confirmed on the the production host rev10c LIVE round, #ref; /11 forward-widened on the SAME construction warrant as every other pre-/10 capability, build-rev11.py never touches this handler)', () => {
  const DOCX_RUNTIME_10_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/10';
  const DOCX_RUNTIME_11_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/11';
  const DOCX_RUNTIME_12_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/12';
  const DOCX_RUNTIME_13_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/13';
  const DOCX_RUNTIME_14_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/14';
  const DOCX_RUNTIME_15_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/15';
  const DOCX_RUNTIME_16_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/16'; // GH #453 C U2
  const DOCX_RUNTIME_17_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/17'; // GH #441 U-AF2
  const DOCX_RUNTIME_18_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/18'; // GH #453 D U2
  const DOCX_RUNTIME_19_ID = '9.3.5|euro-office-bridge-word-v1/9.3.5.0/19'; // GH #507 U19
  assert.deepEqual([...ri.DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_IDS], [DOCX_RUNTIME_10_ID, DOCX_RUNTIME_11_ID, DOCX_RUNTIME_12_ID, DOCX_RUNTIME_13_ID, DOCX_RUNTIME_14_ID, DOCX_RUNTIME_15_ID, DOCX_RUNTIME_16_ID, DOCX_RUNTIME_17_ID, DOCX_RUNTIME_18_ID, DOCX_RUNTIME_19_ID], 'the write capability is proven on /10, and forward-widened onto /11-/18, same as every other GH #479 U11.2c-pair candidate');
  assert.deepEqual([...ri.DOCX_GH481_U2B_NOTES_NUMBERING_READ_RUNTIME_IDS], [DOCX_RUNTIME_10_ID, DOCX_RUNTIME_11_ID, DOCX_RUNTIME_12_ID, DOCX_RUNTIME_13_ID, DOCX_RUNTIME_14_ID, DOCX_RUNTIME_15_ID, DOCX_RUNTIME_16_ID, DOCX_RUNTIME_17_ID, DOCX_RUNTIME_18_ID, DOCX_RUNTIME_19_ID], 'the companion read capability is proven on /10, and forward-widened onto /11-/18');
  assert.ok(!ri.DOCX_GH481_U2_NOTES_NUMBERING_WRITE_RUNTIME_IDS.includes(DOCX_RUNTIME_7_ID), 'never existed on /7');
  assert.ok(!ri.DOCX_GH481_U2B_NOTES_NUMBERING_READ_RUNTIME_IDS.includes(DOCX_RUNTIME_7_ID), 'never existed on /7');
});

test('RED CONTROL: /7 itself is still present in every one of the six lists -- the widening added /8, it did not drop /7', () => {
  for (const l of DOCX_CAPABILITY_ID_LISTS) {
    if (l.name === 'DOCX_GH470_BRIDGE_WRITE_RUNTIME_IDS') continue;
    assert.ok(l.ids.includes(DOCX_RUNTIME_7_ID), `${l.name} lost /7`);
  }
});
