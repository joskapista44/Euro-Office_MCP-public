'use strict';

/**
 * EURO-MCP internal tracker: the GH #479 U11.2c-A/B static bridge tests
 * (docx-gh479-u11.2c-a-hyperlink-add-tracked-bridge.test.cjs,
 * docx-gh479-u11.2c-b-hyperlink-remove-tracked-bridge.test.cjs) occasionally failed under the
 * FULL npm-test suite with `eng.Api.GetEuroOfficeBridge is not a function`, 3/3 green standalone
 * (two different fans, two different times of day, 2026-11-21).
 *
 * REPRODUCTION (MEASURED, not assumed): both test files call build-rev10b.py and then
 * fs.readFileSync the SAME shared output, rev10b-candidate/bridge-block.js. build-rev10b.py wrote
 * it with pathlib's Path.write_bytes(), which is open()+truncate+write, NOT atomic -- a concurrent
 * reader (the SAME file, a different npm-test worker, node:test's own default file-level
 * concurrency) can observe the file mid-truncate: empty or partial JS, which runs through vm but
 * never reaches the `Api.GetEuroOfficeBridge = function () {...}` assignment, so the property
 * stays undefined on the fake Api object -- exactly the reported error.
 *
 * Measured directly (not inferred from the error message alone), BEFORE the fix, 300 concurrent
 * python3 rebuilds racing an 8-second tight Node read+vm.Script loop: 20588 reads, 111 failures
 * (97 of them the exact missing-GetEuroOfficeBridge shape, 14 outright parse/vm throws from
 * mid-write garbage). AFTER the fix (atomic_write_bytes: write to a same-directory temp file, then
 * os.replace() -- POSIX-atomic rename): 0 failures in an equivalent run.
 *
 * FIX: build-rev10b.py's three write_bytes() calls (bridge-block.js, old.txt, new.txt) now go
 * through atomic_write_bytes() (temp file + os.replace). Per a maintainer's own review (#ref, card
 * 6ee99ffa's OWN later finding on a DIFFERENT card -- a probe's unbounded `while` loop in a
 * callCommand body hung the shared DS editor page): the SAME discipline (a bounded loop, named
 * failure, never trust-by-construction) applies here too, even though THIS race's own fix
 * (os.replace) is a single atomic syscall with no loop to bound.
 *
 * EXTENDED (a maintainer's own follow-up, #ref, same card -- no new card needed): build-rev10.py and
 * build-rev10c.py write their OWN bridge-block.js with the SAME unsafe write_bytes() pattern --
 * rev10c's output is both rebuilt AND read by docx-gh481-u2-notes-numbering-write-bridge.test.cjs,
 * the SAME shape of shared-file race. All three scripts now share the identical
 * atomic_write_bytes() helper (defined independently in each file -- these are standalone
 * DocBuilder-candidate scripts, never a shared Python module, per this family's own convention)
 * and this test parametrizes over all three instead of duplicating per-script test files.
 *
 * This test does NOT touch any bridge-block CONTENT (out of scope, per the card) -- only HOW each
 * build script writes its output files. Build output is confirmed byte-identical to before the
 * fix for all three (same pinned shas).
 */

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const { execFileSync, spawn } = require('node:child_process');

const ROOT = path.join(__dirname, '../../documentserver-patches/9.3.5.0/euro-office-bridge-word-v1');
const sha = b => crypto.createHash('sha256').update(b).digest('hex');

/** The three build scripts this card's fix covers, each with its own candidate dir, the ONE
 * dependency file it reads (so an isolated copy has what it needs), and the pinned output sha
 * the fix must not change. */
const SCRIPTS = Object.freeze([
  { name: 'rev10', dir: 'rev10-candidate', script: 'build-rev10.py', depDir: 'rev9-candidate', shaKey: 'v10_block_sha', expectedSha: '8f24c74045d13bfbccb899c36e5a4e35b00cadb9b3f275279dbbb8e682eee279' },
  { name: 'rev10b', dir: 'rev10b-candidate', script: 'build-rev10b.py', depDir: 'rev10-candidate', shaKey: 'v10_block_sha', expectedSha: '8f24c74045d13bfbccb899c36e5a4e35b00cadb9b3f275279dbbb8e682eee279' },
  { name: 'rev10c', dir: 'rev10c-candidate', script: 'build-rev10c.py', depDir: 'rev10b-candidate', shaKey: 'v10c_block_sha', expectedSha: 'f3f4824804d7c3befa3aca732a83551184fb46433481d605905d125c87184754' },
]);

for (const s of SCRIPTS) {
  const DIR = path.join(ROOT, s.dir);
  const BUILD = path.join(DIR, s.script);
  const V = path.join(DIR, 'bridge-block.js');

  test(`${s.name}: the build script uses an atomic write (temp file + os.replace), not Path.write_bytes() directly, for every output file`, () => {
    const src = fs.readFileSync(BUILD, 'utf8');
    assert.match(src, /def atomic_write_bytes\(/, 'an atomic-write helper must exist');
    assert.match(src, /os\.replace\(/, 'the helper must use os.replace (POSIX-atomic rename), not a plain write');
    const mainBody = src.slice(src.indexOf('def main('));
    assert.doesNotMatch(mainBody, /\(HERE \/ "[a-z.]+"\)\.write_bytes\(/, 'main() must not call write_bytes() directly anymore');
    for (const name of ['bridge-block.js', 'old.txt', 'new.txt']) {
      assert.match(mainBody, new RegExp(`atomic_write_bytes\\(HERE \\/ "${name.replace('.', '\\.')}"`), `${name} must go through atomic_write_bytes`);
    }
  });

  test(`${s.name}: build output is unchanged (determinism preserved by the write-mechanism fix): same sha as before, old/new content byte-identical across two consecutive runs`, () => {
    const out1 = execFileSync('python3', ['-I', BUILD], { encoding: 'utf8' });
    const after1 = sha(fs.readFileSync(V));
    const out2 = execFileSync('python3', ['-I', BUILD], { encoding: 'utf8' });
    assert.equal(out1, out2);
    assert.equal(sha(fs.readFileSync(V)), after1);
    const m1 = JSON.parse(out1);
    assert.equal(m1[s.shaKey], s.expectedSha);
    // the file assigns Api.GetEuroOfficeBridge after a clean build -- the SAME check that flaked
    const sandbox = {};
    new vm.Script('(function(Api){' + fs.readFileSync(V, 'utf8') + '})').runInNewContext({})(sandbox);
    assert.equal(typeof sandbox.GetEuroOfficeBridge, 'function');
  });

  test(`${s.name}: no leftover temp file (<name>.tmp-<pid>) remains next to the build output after a run`, () => {
    execFileSync('python3', ['-I', BUILD], { encoding: 'utf8' });
    const leftovers = fs.readdirSync(DIR).filter(f => /\.tmp-\d+$/.test(f));
    assert.deepEqual(leftovers, [], `atomic_write_bytes must not leave temp files behind: ${leftovers.join(', ')}`);
  });
}

// RED CONTROL + the actual race reproduction, both against DISPOSABLE copies of a build script in
// an isolated tmp directory -- never against the real candidate dirs while this test runs, so a
// concurrent real npm-test worker reading a REAL bridge-block.js cannot be disturbed by it. Run
// once (against rev10b -- any of the three exercises the identical write mechanism; running all
// three would only triple the wall-clock cost for zero added coverage of the SHARED helper).
function makeIsolatedCopy(root, s) {
  fs.mkdirSync(root, { recursive: true });
  const depSrc = path.join(ROOT, s.depDir, 'bridge-block.js');
  fs.mkdirSync(path.join(root, s.depDir), { recursive: true });
  fs.copyFileSync(depSrc, path.join(root, s.depDir, 'bridge-block.js'));
  fs.mkdirSync(path.join(root, s.dir), { recursive: true });
  fs.copyFileSync(path.join(ROOT, s.dir, s.script), path.join(root, s.dir, s.script));
  return path.join(root, s.dir);
}

/**
 * DETERMINISTIC window check, not a scheduler race: a writer python process opens `target`
 * ('unsafe' mode: in place, truncating) or a same-directory temp file ('safe' mode), writes the
 * first half of `content`, SLEEPS for `delayMs` (an enormous window next to any scheduling
 * jitter), then writes the second half (+ os.replace for 'safe'). While the writer sleeps, this
 * reads `target` once and vm-evaluates it. This replaces an EARLIER version of this test that
 * raced 40 real build-rev10b.py processes against a tight read loop for a few seconds: it
 * reproduced the bug reliably in isolation, but under the FULL suite's own CPU contention the
 * race window could close before the read loop happened to land in it, making the CONTROL itself
 * flaky -- the exact class of problem this card exists to remove, now moved into this test
 * instead of out of it. The mechanism under test (does a reader ever observe a half-written
 * target file) is unchanged; only how reliably the window is produced is.
 */
async function windowCheck({ dir, mode, content, delayMs = 200 }) {
  const target = path.join(dir, 'bridge-block.js');
  const contentPath = path.join(dir, 'content.bin');
  fs.writeFileSync(contentPath, content);
  const writer = path.join(dir, `writer-${mode}.py`);
  fs.writeFileSync(writer, [
    'import sys, time, os',
    'target, content_path, delay_ms = sys.argv[1], sys.argv[2], float(sys.argv[3])',
    "data = open(content_path, 'rb').read()",
    'half = len(data) // 2',
    "mode = " + JSON.stringify(mode),
    "if mode == 'unsafe':",
    "    f = open(target, 'wb')",
    '    f.write(data[:half]); f.flush()',
    '    time.sleep(delay_ms / 1000.0)',
    '    f.write(data[half:]); f.close()',
    'else:',
    "    tmp = target + '.tmp-%d' % os.getpid()",
    "    f = open(tmp, 'wb')",
    '    f.write(data[:half]); f.flush()',
    '    time.sleep(delay_ms / 1000.0)',
    '    f.write(data[half:]); f.close()',
    '    os.replace(tmp, target)',
  ].join('\n'));
  const proc = spawn('python3', ['-I', writer, target, contentPath, String(delayMs)], { stdio: 'ignore' });
  const exited = new Promise(resolve => { proc.on('exit', resolve); proc.on('error', resolve); });
  await new Promise(r => setTimeout(r, delayMs / 2)); // land the read inside the guaranteed sleep window
  let duringWindow;
  try {
    const src = fs.readFileSync(target, 'utf8');
    const sandbox = {};
    try { new vm.Script('(function(Api){' + src + '})').runInNewContext({})(sandbox); duringWindow = typeof sandbox.GetEuroOfficeBridge === 'function' ? 'complete' : 'truncated'; }
    catch { duringWindow = 'parse-error'; }
  } catch { duringWindow = 'enoent'; } // 'safe' mode: the target does not exist yet at all during the window -- also a pass, never a truncated/garbage READ
  await exited;
  const finalSrc = fs.readFileSync(target, 'utf8');
  const sandboxFinal = {};
  new vm.Script('(function(Api){' + finalSrc + '})').runInNewContext({})(sandboxFinal);
  return { duringWindow, finalOk: typeof sandboxFinal.GetEuroOfficeBridge === 'function' };
}

const RACE_SCRIPT = SCRIPTS[1]; // rev10b -- arbitrary pick, the mechanism under test is shared

test('RED CONTROL: the UNFIXED write (open+truncate+write in place) lets a reader observe a truncated/garbage file DURING the write window -- reproducing the reported class of failure, deterministically, on a disposable copy', { timeout: 10000 }, async () => {
  const root = fs.mkdtempSync(path.join(require('node:os').tmpdir(), 'gh479-race-red-'));
  try {
    const dir = makeIsolatedCopy(root, RACE_SCRIPT);
    execFileSync('python3', ['-I', path.join(dir, RACE_SCRIPT.script)]); // seed a real, complete bridge-block.js first
    const content = fs.readFileSync(path.join(dir, 'bridge-block.js'));
    const r = await windowCheck({ dir, mode: 'unsafe', content });
    // 'truncated': parsed but Api.GetEuroOfficeBridge never got assigned (the exact reported error).
    // 'parse-error': the cut landed mid-token, so vm.Script itself throws -- the SAME underlying
    // defect (a reader observing a half-written file), a different concrete symptom.
    assert.ok(r.duringWindow === 'truncated' || r.duringWindow === 'parse-error', `expected a broken read mid-write; got ${JSON.stringify(r)}`);
    assert.equal(r.finalOk, true, 'after the writer finishes, the file must be the complete, valid content');
  } finally { fs.rmSync(root, { recursive: true, force: true }); }
});

test('GREEN: the FIXED write shape (temp file + os.replace) never exposes a partial file to a reader, even with the SAME artificial mid-write delay', { timeout: 10000 }, async () => {
  const root = fs.mkdtempSync(path.join(require('node:os').tmpdir(), 'gh479-race-green-'));
  try {
    const dir = makeIsolatedCopy(root, RACE_SCRIPT);
    execFileSync('python3', ['-I', path.join(dir, RACE_SCRIPT.script)]);
    const content = fs.readFileSync(path.join(dir, 'bridge-block.js'));
    const r = await windowCheck({ dir, mode: 'safe', content });
    assert.ok(r.duringWindow === 'complete' || r.duringWindow === 'enoent', `expected the reader to see either the OLD complete file or nothing yet, never a truncated one; got ${JSON.stringify(r)}`);
    assert.equal(r.finalOk, true);
  } finally { fs.rmSync(root, { recursive: true, force: true }); }
});
