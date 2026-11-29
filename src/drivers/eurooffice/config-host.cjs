'use strict';

/**
 * The loopback editor-config host of ONE editor session, shared by the DOCX and XLSX drivers (M11.3b.1, owner decision
 * LOOPBACK_HARDENING=REQUIRED, owner channel 2026-10-09).
 *
 * The page embeds the full editor config -- including the Document Server JWT -- so it must not be readable by anyone
 * but the session's own browser. Before M11.3b.1 the host answered EVERY request on 127.0.0.1:<port> with that page, so
 * any local process (any UID on the host) could read the config while the session lived.
 *
 * Now:
 *   - a fresh 256-bit random token per session (crypto.randomBytes); the page is served ONLY at /s/<token>/;
 *   - no token / a wrong token / a previous session's token / any other path -> 404 (one uniform answer, no oracle);
 *   - only GET/HEAD; the Host header must be exactly 127.0.0.1:<port> (no DNS-rebinding path); a foreign Origin is
 *     refused; no CORS header is ever sent;
 *   - Cache-Control: no-store; Referrer-Policy: no-referrer (+ the meta tag), so the token never reaches the Document
 *     Server through a Referer header when the page loads api.js;
 *   - close() invalidates the token at once (every later request -> 404) and then stops listening;
 *   - the token is never logged; redact() strips it from any text that could carry the URL (e.g. a navigation error).
 */

const http = require('node:http');
const crypto = require('node:crypto');

const TOKEN_BYTES = 32; // 256 bits
const DENY = Object.freeze({ 'content-type': 'text/plain; charset=utf-8', 'cache-control': 'no-store' });
const PAGE = Object.freeze({ 'content-type': 'text/html; charset=utf-8', 'cache-control': 'no-store', 'referrer-policy': 'no-referrer',
  'x-content-type-options': 'nosniff', 'x-frame-options': 'DENY' });

// GH #431 U2: a safety cap on the page-side event log (2.1 of the plan) -- the wait window already bounds this in
// practice (60-90s), but a pathological onWarning flood must not grow the evaluate() payload without limit.
const MAX_DS_EVENTS = 200;

/**
 * The editor page (unchanged contract: window.__ready / __error / __config / __docEditor).
 *
 * GitHub #77: before this, only onDocumentReady was wired -- the open() wait (`window.__ready === true ||
 * window.__error`) was blind to onError/onWarning/onInfo for 90s if the constructor itself never threw. Now:
 *   onError   -> window.__error = { kind:'onError', code, description } (the constructor's own catch still sets
 *               __error to a plain string on a THROWN error; the wait predicate does not care which shape)
 *   onWarning -> pushed to window.__warnings[] -- does NOT set __ready/__error, the wait is unaffected on purpose
 *               (a warning is not a terminal state; config-host.cjs's own driver-side reader is what surfaces it)
 *   onInfo    -> window.__info = { mode } -- same: does not affect the wait
 *
 * GH #431 U2: EVERY event above ALSO pushes a timestamped row into window.__events[] (via __pushEvt),
 * capped at MAX_DS_EVENTS (window.__eventsTruncated:true past the cap, never silently dropped) --
 * the EXISTING __ready/__error/__warnings/__info fields and the wait predicate are UNCHANGED; __events is
 * a purely additive log that readDsOpenState now also reads back, giving a diagnostic reader the
 * ORDER and TIMING a single end-state snapshot could never carry (the U1 review decision: "the
 * missing timestamp and sequence").
 */
function editorPage(config) {
  const api = `${config.documentServerUrl}web-apps/apps/api/documents/api.js?shardKey=${encodeURIComponent(config.document.key)}`;
  const safe = JSON.stringify(config).replace(/</g, '\\u003c');
  // `data` goes FIRST in the merge, {tMs,kind} LAST: window.__error already carries its OWN `kind:'onError'`
  // field, and a data-last merge would let that clobber this log's own `kind:'error'` label (measured: a
  // naive data-after-base Object.assign did exactly this).
  const pushEvt = `window.__pushEvt=function(kind,data){if(window.__events.length>=${MAX_DS_EVENTS}){window.__eventsTruncated=true;return}window.__events.push(Object.assign({},data||{},{tMs:Date.now()-window.__t0,kind:kind}))};`;
  const events = "{onDocumentReady:function(){window.__ready=true;window.__pushEvt('ready',{})},"
    + "onError:function(e){window.__error={kind:'onError',code:e&&e.data&&e.data.errorCode,description:e&&e.data&&e.data.errorDescription};window.__pushEvt('error',window.__error)},"
    + "onWarning:function(e){var w={code:e&&e.data&&e.data.errorCode,description:e&&e.data&&e.data.errorDescription};window.__warnings.push(w);window.__pushEvt('warning',w)},"
    + "onInfo:function(e){window.__info={mode:e&&e.data&&e.data.mode};window.__pushEvt('info',window.__info)}}";
  return `<!doctype html><html><head><meta charset="utf-8"><meta name="referrer" content="no-referrer"><script src="${api}"></script></head><body><div id="editor" style="width:1200px;height:800px"></div><script>window.__ready=false;window.__error=null;window.__warnings=[];window.__info=null;window.__t0=Date.now();window.__events=[];window.__eventsTruncated=false;${pushEvt}window.__config=${safe};window.__config.events=${events};try{window.__docEditor=new DocsAPI.DocEditor('editor',window.__config)}catch(e){window.__error=String(e&&e.stack||e)}</script></body></html>`;
}

/**
 * GitHub #77: the page-side read of what DS reported, for a driver's open() to call back after its ready/error
 * wait times out (one evaluate() call; null if the page cannot be read at all, e.g. it already closed/crashed --
 * kept DISTINCT from "nothing happened", which is a different fact).
 *
 * GH #431 U2: + `events`/`eventsTruncated` (the timestamped log editorPage now keeps) -- additive, the three
 * original fields are read exactly as before.
 */
async function readDsOpenState(page) {
  return page.evaluate(() => ({
    error: window.__error || null, warnings: window.__warnings || [], info: window.__info || null,
    events: window.__events || [], eventsTruncated: !!window.__eventsTruncated,
  })).catch(() => null);
}

/**
 * GitHub #77: the OPEN_FAILED detail for a timed-out onReady/onError wait -- names the DS's own error code /
 * description when onError actually fired, what onWarning/onInfo recorded even though neither stops the wait, or
 * that literally no DS event arrived in the whole window ('no-ds-event', distinct from 'ds-state-unreadable').
 */
function openWaitFailureDetail(dsState) {
  if (dsState === null) return 'ds-state-unreadable: window.__error/__warnings/__info could not be read after the timeout';
  const { error, warnings, info } = dsState;
  if (error) {
    if (error && typeof error === 'object' && error.kind === 'onError') return `DS onError: code ${error.code}, ${error.description}`;
    return `the editor constructor threw: ${error}`;
  }
  if ((warnings && warnings.length) || info) return `no-ds-ready-or-error: DS reported onWarning/onInfo only: ${JSON.stringify({ warnings, info })}`;
  return 'no-ds-event: no onDocumentReady/onError/onWarning/onInfo observed in the wait window';
}

// GH #431 (xlsx-driver.cjs's own original fix, 700c4dc1): the driver's literal detail string for a wait that saw
// NEITHER __ready NOR __error NOR any onWarning/onInfo (openWaitFailureDetail above) -- anchored at the START so
// it matches only that unwrapped detail, never a mention of the phrase inside a DIFFERENT wrapped message (e.g.
// the model-ready loop's own "live spreadsheet/editor model not ready (no-ds-event: ...)").
const NO_DS_EVENT_PATTERN = /^no-ds-event:/;

/**
 * runOpenWithShortRetry(attemptOpen, { shortOpenMs, timeoutMs }) -> the short-window-then-retry wrapper BOTH
 * drivers' open() calls (GH #431, xlsx-driver.cjs's original fix 700c4dc1, ported to docx-driver.cjs by the
 * review decision #3): a close -> product-OPEN race's OPEN_FAILED 'no-ds-event' is,
 * by the measured close-transition timing (lock release + etag change 6.6-8.1s after a prior session's close,
 * a normal open otherwise ~3-3.5s), most likely a still-settling previous session -- retry ONCE, with a fresh
 * `attemptOpen()` call, at the FULL `timeoutMs`. ONLY this exact failure shape is retried (dispatched=false:
 * nothing was sent to the DS yet, so a repeated open is structurally safe) -- every other outcome (`ok`, a
 * `code`-bearing refusal, or any other failure `detail`) returns after the FIRST attempt, unretried.
 * `attemptOpen(effectiveTimeoutMs) -> { ok, code?, detail?, diagnostics?, ... }` is the CALLER's own,
 * type-specific open attempt (the xlsx and docx attempts differ in their live-model check and success
 * fields) -- this function owns none of that, only the retry DECISION, so the two drivers can share it
 * byte-identically.
 */
async function runOpenWithShortRetry(attemptOpen, { shortOpenMs, timeoutMs }) {
  const first = await attemptOpen(Math.min(shortOpenMs, timeoutMs));
  if (first.ok || first.code || !NO_DS_EVENT_PATTERN.test(first.detail || '')) return first;
  const second = await attemptOpen(timeoutMs);
  if (second.ok || second.code || !NO_DS_EVENT_PATTERN.test(second.detail || '')) return second;
  return { ok: false, detail: `${second.detail} (after the second attempt)`, diagnostics: second.diagnostics || null };
}

// GH #431 U2 (the review decision #3): console/page-error text and network request URLs may carry a
// JWT, an access token or a signed-URL signature -- MANDATORY redaction before either ever enters an
// OPEN_FAILED `diagnostics` object. `maxLen` bounds a single message AFTER redaction (never before: a
// truncate-then-redact order could cut a secret in half and leave the visible half unredacted).
const SECRET_PATTERNS = Object.freeze([
  /eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]*/g, // a JWT (header.payload[.signature])
]);
const SECRET_KV_RE = /\b(token|access_token|signature)=([^&\s"'<>]+)/gi;
// the value may carry an auth SCHEME prefix ("Bearer ") before the actual secret -- the scheme word is kept
// (it is not secret and helps a reader), only the token AFTER it is redacted; without a scheme, the whole value is.
const AUTH_HEADER_RE = /\bAuthorization(["']?\s*[:=]\s*)(["']?)(Bearer\s+)?([^\s"'<>&]+)/gi;

/** redactSecrets(text, {maxLen}) -> a secret-free string, length-capped. Order: JWT pattern first (it can appear
 * as a bare token, not only after a key name), then key=value / header forms, then the length cap LAST. */
function redactSecrets(text, { maxLen = 500 } = {}) {
  let s = String(text == null ? '' : text);
  for (const re of SECRET_PATTERNS) s = s.replace(re, '[redacted-jwt]');
  s = s.replace(SECRET_KV_RE, (_, key) => `${key}=[redacted]`);
  s = s.replace(AUTH_HEADER_RE, (_, sep, quote, scheme) => `Authorization${sep}${quote}${scheme || ''}[redacted]`);
  return s.length > maxLen ? `${s.slice(0, maxLen)}...[truncated]` : s;
}

/** pathOnly(url) -> "<hostname><pathname>", NEVER the query string or fragment (the review decision #3: host
 * + path only, query/fragment excluded -- that is exactly where a signed URL's token/signature lives).
 * An unparseable URL returns null, never a guess. */
function pathOnly(url) {
  try { const u = new URL(String(url)); return `${u.hostname}${u.pathname}`; } catch { return null; }
}

// GH #431 U2: a safety cap on EACH of the three new page-level diagnostic arrays (console/page errors, failed
// requests), the SAME discipline as MAX_DS_EVENTS above -- never a silent drop past the cap.
const MAX_DIAG_ITEMS = 50;

/**
 * attachOpenDiagnostics(page, t0) -> { consoleErrors, pageErrors, failedRequests, *Truncated, detach() }.
 * Wires THREE standard Playwright page events this codebase never used before (GH #431 U2, the review
 * decision #1): `console` (type()==='error' only -- a log/info/warn message is not a failure signal), `pageerror`
 * (an uncaught JS exception in the page), `requestfailed` (a network request Playwright itself gave up on).
 * Every collected item is redacted (`redactSecrets`) and path-only (`pathOnly`, requests only) AT COLLECTION
 * TIME -- the raw secret-bearing string is never held, not even transiently, matching the config-host token's
 * own redact() discipline. Call `detach()` once the caller is done reading (on close/teardown); a page that
 * is already closed when a listener fires is tolerated (every handler is wrapped, never throws).
 */
function attachOpenDiagnostics(page, t0) {
  const consoleErrors = []; const pageErrors = []; const failedRequests = [];
  const flags = { consoleErrorsTruncated: false, pageErrorsTruncated: false, failedRequestsTruncated: false };
  const noop = { consoleErrors, pageErrors, failedRequests,
    get consoleErrorsTruncated() { return flags.consoleErrorsTruncated; },
    get pageErrorsTruncated() { return flags.pageErrorsTruncated; },
    get failedRequestsTruncated() { return flags.failedRequestsTruncated; },
    detach() {} };
  // defensive: a page double that does not implement .on() (a test stub, or a future Playwright shape
  // change) must never make open() itself fail -- diagnostics degrade to empty, open() proceeds unaffected.
  if (!page || typeof page.on !== 'function') return noop;
  const onConsole = msg => {
    try {
      if (msg.type() !== 'error') return;
      if (consoleErrors.length >= MAX_DIAG_ITEMS) { flags.consoleErrorsTruncated = true; return; }
      consoleErrors.push({ tMs: Date.now() - t0, text: redactSecrets(msg.text()) });
    } catch (_) { /* a listener must never throw into Playwright's own event loop */ }
  };
  const onPageError = err => {
    try {
      if (pageErrors.length >= MAX_DIAG_ITEMS) { flags.pageErrorsTruncated = true; return; }
      pageErrors.push({ tMs: Date.now() - t0, message: redactSecrets(String((err && err.message) || err)) });
    } catch (_) {}
  };
  const onRequestFailed = req => {
    try {
      if (failedRequests.length >= MAX_DIAG_ITEMS) { flags.failedRequestsTruncated = true; return; }
      const failure = typeof req.failure === 'function' ? req.failure() : null;
      failedRequests.push({ tMs: Date.now() - t0, path: pathOnly(req.url()), errorText: failure ? redactSecrets(failure.errorText) : null });
    } catch (_) {}
  };
  page.on('console', onConsole);
  page.on('pageerror', onPageError);
  page.on('requestfailed', onRequestFailed);
  return {
    consoleErrors, pageErrors, failedRequests,
    get consoleErrorsTruncated() { return flags.consoleErrorsTruncated; },
    get pageErrorsTruncated() { return flags.pageErrorsTruncated; },
    get failedRequestsTruncated() { return flags.failedRequestsTruncated; },
    detach() {
      try { page.off('console', onConsole); page.off('pageerror', onPageError); page.off('requestfailed', onRequestFailed); } catch (_) {}
    },
  };
}

/**
 * buildOpenDiagnostics({ dsState, phases, diag, wsEvidence }) -> the `diagnostics` object attached to an
 * OPEN_FAILED detail (the review decision #1: ONLY on the failure path, the success receipt shape
 * is unchanged). Pure data shaping -- `dsState` is `readDsOpenState`'s own result (may be null), `diag` is
 * `attachOpenDiagnostics`'s return (may be null when diagnostics were disabled for the open() call), `phases`
 * a plain `{navigateMs, waitReadyMs, waitLiveModelMs}` object the driver times around its own three await
 * steps, `wsEvidence` the save-ack observer's own `evidence()` (save-ack.cjs) or null.
 */
function buildOpenDiagnostics({ dsState, phases, diag, wsEvidence } = {}) {
  return {
    dsEvents: (dsState && Array.isArray(dsState.events)) ? dsState.events : [],
    dsEventsTruncated: !!(dsState && dsState.eventsTruncated),
    pageErrors: diag ? diag.pageErrors : [],
    pageErrorsTruncated: diag ? diag.pageErrorsTruncated : false,
    consoleErrors: diag ? diag.consoleErrors : [],
    consoleErrorsTruncated: diag ? diag.consoleErrorsTruncated : false,
    failedRequests: diag ? diag.failedRequests : [],
    failedRequestsTruncated: diag ? diag.failedRequestsTruncated : false,
    phases: phases || {},
    wsEvidence: wsEvidence || null,
  };
}

const sameText = (a, b) => {
  const x = Buffer.from(String(a));
  const y = Buffer.from(String(b));
  return x.length === y.length && crypto.timingSafeEqual(x, y);
};

/** The refusal status of a request, or 0 when it may have the page: method, then Host, then Origin, then the token path. */
function refusalOf(req, { origin, path, active }) {
  if (req.method !== 'GET' && req.method !== 'HEAD') return 405;
  if (req.headers.host !== origin.slice('http://'.length)) return 403;
  if (req.headers.origin !== undefined && req.headers.origin !== origin) return 403;
  return active && sameText(req.url, path) ? 0 : 404;
}

/** startConfigHost(config) -> Promise<{ url, close(), redact(text) }>. Listens on 127.0.0.1 only, ephemeral port. */
function startConfigHost(config) {
  const html = editorPage(config);
  const token = crypto.randomBytes(TOKEN_BYTES).toString('hex');
  const path = `/s/${token}/`;
  let active = true;
  let origin = null;
  const deny = (res, code) => { res.writeHead(code, DENY); res.end(code === 404 ? 'not found' : 'refused'); };
  const server = http.createServer((req, res) => {
    const code = refusalOf(req, { origin, path, active });
    if (code) { deny(res, code); return; }
    res.writeHead(200, PAGE);
    res.end(req.method === 'HEAD' ? undefined : html);
  });
  const redact = text => String(text).split(token).join('[redacted]');
  return new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => {
      origin = `http://127.0.0.1:${server.address().port}`;
      resolve({
        url: `${origin}${path}`,
        redact,
        close: () => {
          active = false; // the token is dead before the socket closes
          if (typeof server.closeAllConnections === 'function') server.closeAllConnections();
          return new Promise(r => server.close(() => r()));
        },
      });
    });
  });
}

module.exports = { startConfigHost, editorPage, TOKEN_BYTES, readDsOpenState, openWaitFailureDetail, redactSecrets, pathOnly, MAX_DS_EVENTS,
  attachOpenDiagnostics, buildOpenDiagnostics, MAX_DIAG_ITEMS, NO_DS_EVENT_PATTERN, runOpenWithShortRetry };
