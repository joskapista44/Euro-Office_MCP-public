'use strict';

/**
 * GH #416 U5: the `docx_execute_task` tool description tells an MCP client what a client-side timeout / disconnect / cancel does to a dispatched write, on the MEASURED facts of GH #416 U4
 * (LIVE, prod, 2000 paragraphs, six variants: the client stops waiting | notifications/cancelled | the client closes stdin): the write RUNS TO COMPLETION on the server in every mode, the late reply
 * is still written, a resend while it runs is BUSY, after it finished an insert_paragraph_after is SATISFIED (once in the file) and an unanchored rewrite_paragraph whose old text is gone is refused.
 * Pinned: the key sentences of the description, that the NAMED reason / code the text quotes really exist in the code that produces them (a rename breaks this test, not the client), that the
 * existing description content is kept, and that NO measured number (the 2000-paragraph timings depend on the document) leaked into the text.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { createDocxWriteTool, DOCX_STEP_SCHEMAS } = require('../../src/server/docx-write-tools.cjs');

const SRC = rel => fs.readFileSync(path.join(__dirname, '../..', rel), 'utf8');
const desc = createDocxWriteTool({ execute: async () => ({ ok: true }) }).description;

test('GH #416 U5: the description says the write cannot be cancelled and RUNS TO COMPLETION after a client timeout, a disconnect or notifications/cancelled; the late reply is still written', () => {
  assert.match(desc, /CANNOT be cancelled/);
  assert.match(desc, /RUNS TO COMPLETION on the server/);
  assert.match(desc, /times out, disconnects or sends notifications\/cancelled/);
  assert.match(desc, /reply is still written to the connection later/);
});

test('GH #416 U5: a client-side timeout is NOT a failed write -- read (docx_read) before resending', () => {
  assert.match(desc, /does NOT mean the write failed/);
  assert.match(desc, /READ the document \(docx_read\)/);
});

test('GH #416 U5: the resend rules: BUSY while it runs (same process, no queue); after it finished insert_paragraph_after is SATISFIED, an UNANCHORED rewrite is REFUSED with its named reason, not SATISFIED', () => {
  assert.match(desc, /resend while the first call is still running in the SAME server process is refused BUSY at once \(no queue\)/);
  assert.match(desc, /insert_paragraph_after step is answered SATISFIED and does not insert twice/);
  assert.match(desc, /selector is only \{ text \} and whose old text is already gone is REFUSED \(rewrite-terminal-identity-insufficient-selector\), NOT answered SATISFIED/);
  assert.match(desc, /structural anchors \(kind \/ before \/ after \/ headingPath\)/);
  assert.match(desc, /LIVE-measured for these two intents only; for any other intent read first/);
});

test('GH #416 U5: every NAMED thing the text quotes exists where it is produced -- the reason in the rewrite family (and its own acceptance test), BUSY in the session admission, the two intents in the allowlist, the anchor fields in the family', () => {
  assert.ok(SRC('src/adapters/docx/families/text.cjs').includes("reason: 'rewrite-terminal-identity-insufficient-selector'"), 'the reason name');
  assert.ok(SRC('test/acceptance/docx-rewrite-slice.test.cjs').includes("'rewrite-terminal-identity-insufficient-selector'"), 'the unanchored-retry acceptance test pins it');
  assert.ok(/code: 'BUSY'/.test(SRC('src/server/docx-write-execution.cjs')), 'BUSY at admission'); // R3b U8: the admission lives in createDocxWriteExecution
  assert.ok(/MAX_ACTIVE_SESSIONS_PER_PROCESS/.test(SRC('src/server/session-gate.cjs')), 'the gate is per process');
  assert.ok(DOCX_STEP_SCHEMAS.rewrite_paragraph && DOCX_STEP_SCHEMAS.insert_paragraph_after, 'both intents are released');
  assert.ok(SRC('src/adapters/docx/families/text.cjs').includes("const ANCHOR_FIELDS = Object.freeze(['kind', 'before', 'after', 'headingPath'])"), 'the anchor fields the text lists');
  assert.ok(SRC('src/server/mcp.cjs').includes("case 'notifications/initialized'") && !/notifications\/cancelled/.test(SRC('src/server/mcp.cjs')), 'the server has NO cancel handling (the premise of the first sentence)');
});

test('GH #416 U5: the existing description content is kept, and no 2000-paragraph measurement leaked into the text (the timings depend on the document)', () => {
  assert.match(desc, /^DOCX WRITE task on a Nextcloud file as the calling requester/);
  assert.match(desc, /Supported intents: /);
  assert.match(desc, /any other intent or shape is refused before dispatch\./);
  assert.ok(!/\b(167|500|2000)\b/.test(desc.replace(/Supported intents: [^;]*;/, '')), 'no measured seconds / sizes');
  assert.ok(!/\bseconds?\b|\bminutes?\b/i.test(desc), 'no durations');
});
