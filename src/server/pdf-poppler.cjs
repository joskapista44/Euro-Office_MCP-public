'use strict';

/**
 * GH #461 + #435 U1 (design: docs/GH461-435-U0-READ-CONTRACT-DESIGN-20261123.md section 3): the ONE place a poppler binary is
 * run for the read-only PDF tools (pdf_render_pages / pdf_page_geometry). `execFile` with an ARGUMENT ARRAY (never a shell),
 * a hard timeout that KILLS the child, an output cap, and every failure a NAMED refusal -- a missing binary is POPPLER_UNAVAILABLE,
 * never a silent fallback or an empty success.
 *
 * NOT this module's job: parsing poppler's output (U2/U3), deciding limits (U0c measured, the tool handlers set them), and the
 * existing src/server/pdf-word-bbox.cjs (GH #442 U3, a synchronous word-only helper used by read_shapes) -- that file is left
 * UNTOUCHED on purpose (zero behaviour change for its caller).
 *
 * The PDF is untrusted input to a native parser: it is written to a private (0700) temp dir that is ALWAYS removed, and the
 * tools never get a path outside it except an output dir the CALLER (a handler) validated.
 */

const { execFile: execFileDefault } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const TOOLS = Object.freeze(['pdftoppm', 'pdftotext', 'pdfinfo', 'pdffonts', 'pdftohtml', 'pdftocairo', 'pdfimages']);
const DEFAULT_TIMEOUT_MS = 120000;
const MAX_BUFFER = 64 * 1024 * 1024;

const refuse = (code, reason, extra = {}) => ({ ok: false, stage: 'POPPLER', code, reason: String(reason).slice(0, 300), ...extra });

/** the binary path of a tool: env EURO_<TOOL> (the render-check names), else /usr/bin/<tool> */
const binaryOf = (tool, env) => env[`EURO_${tool.toUpperCase()}`] || path.join('/usr/bin', tool);

/**
 * createPoppler({ env, execFile, timeoutMs, tmpRoot }) -> { run, withTempPdf }
 *   run(tool, args, { timeoutMs }) -> { ok:true, stdout, stderr } | { ok:false, code, reason, status?, stderr? }
 *      codes: BAD_REQUEST (tool not in TOOLS / args not a string array) | POPPLER_UNAVAILABLE (ENOENT/EACCES) |
 *             RENDER_TIMEOUT (killed by the timeout) | POPPLER_FAILED (non-zero exit; the CALLER maps it, e.g. to PDF_MALFORMED)
 *   withTempPdf(bytes, fn) -> fn(filePath), the file lives in a private temp dir that is removed in a finally
 * `execFile` / `env` / `tmpRoot`: test seams.
 */
function createPoppler({ env = process.env, execFile = execFileDefault, timeoutMs = DEFAULT_TIMEOUT_MS, tmpRoot = os.tmpdir() } = {}) {
  function run(tool, args, opts = {}) {
    if (!TOOLS.includes(tool)) return Promise.resolve(refuse('BAD_REQUEST', `unknown poppler tool: ${String(tool)}`));
    if (!Array.isArray(args) || !args.every(a => typeof a === 'string')) return Promise.resolve(refuse('BAD_REQUEST', 'args must be an array of strings'));
    const limit = Number.isInteger(opts.timeoutMs) && opts.timeoutMs > 0 ? opts.timeoutMs : timeoutMs;
    return new Promise(resolve => {
      execFile(binaryOf(tool, env), args, { timeout: limit, killSignal: 'SIGKILL', maxBuffer: MAX_BUFFER, windowsHide: true, encoding: 'utf8' }, (err, stdout, stderr) => {
        const errText = String(stderr || '').slice(0, 400);
        if (!err) return resolve({ ok: true, stdout: String(stdout || ''), stderr: errText });
        if (err.code === 'ENOENT' || err.code === 'EACCES') return resolve(refuse('POPPLER_UNAVAILABLE', `${tool} is not runnable on this host (${err.code})`));
        if (err.code === 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER') return resolve(refuse('POPPLER_FAILED', `${tool} output exceeded the cap`, { stderr: errText }));
        if (err.killed === true || err.signal === 'SIGKILL' || err.signal === 'SIGTERM') return resolve(refuse('RENDER_TIMEOUT', `${tool} did not finish within ${limit} ms and was killed`));
        return resolve(refuse('POPPLER_FAILED', `${tool} exited with ${typeof err.code === 'number' ? err.code : String(err.code)}`, { status: typeof err.code === 'number' ? err.code : null, stderr: errText }));
      });
    });
  }

  async function withTempPdf(bytes, fn) {
    const dir = fs.mkdtempSync(path.join(tmpRoot, 'eo-pdf-read-'));
    try {
      fs.chmodSync(dir, 0o700);
      const file = path.join(dir, 'input.pdf');
      fs.writeFileSync(file, bytes, { mode: 0o600 });
      return await fn(file);
    } finally {
      try { fs.rmSync(dir, { recursive: true, force: true }); } catch { /* a private temp dir; a leftover is not this call's failure */ }
    }
  }

  return { run, withTempPdf };
}

module.exports = { createPoppler, TOOLS, binaryOf };
